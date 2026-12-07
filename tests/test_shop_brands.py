from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path
from unittest import TestCase

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from baselinker_api.input_data import ProductRecord
from baselinker_api.sync import apply_shop_brands
from shop_brands import ShopBrands, normalize, product_brand
from woo_api.knowledge import write_brands


# Wycinek odpowiedzi /knowledge wtyczki bridge 2.3 (lista marek z alkan.pl).
KNOWLEDGE = {
    "site_url": "https://alkan.pl/",
    "brands": [
        {"name": "Hager", "slug": "hager", "parent": "", "count": 2165, "featured": True, "baselinker_id": 1890430,
         "producer_company": "HAGER", "producer_address": "Fabryczna 10 43-100 Tychy", "producer_contact": "office@hager.pl", "aliases": ["berker"]},
        {"name": "Ledvance", "slug": "ledvance", "count": 146, "baselinker_id": 1890381, "aliases": ["osram"]},
        {"name": "Philips", "slug": "philips", "count": 0, "baselinker_id": 0, "aliases": []},
        {"name": "Signify Lighting", "slug": "signify-lighting", "parent": "Philips", "count": 80, "baselinker_id": 1890391,
         "producer_company": "SIGNIFY", "aliases": ["philips", "pila"]},
        {"name": "Kontakt-Simon", "slug": "kontakt-simon", "count": 900, "baselinker_id": 1890502, "aliases": []},
        {"name": "Lange Łukaszuk", "slug": "lange-lukaszuk", "count": 300, "baselinker_id": 1890421, "aliases": ["steinel"]},
        {"name": "TME", "slug": "tme", "count": 3, "featured": False, "baselinker_id": 2000000, "producer_company": "TME SP. Z O.O.", "aliases": []},
    ],
    "brand_rules": {"by_data": ["polski-producent"], "no_brand": ["ge", "ans", "gp", "sunco"]},
}


class ShopBrandsTests(TestCase):
    def setUp(self) -> None:
        self.brands = ShopBrands.from_knowledge(KNOWLEDGE)

    def test_normalize_ignores_case_accents_legal_form_and_punctuation(self) -> None:
        self.assertEqual(normalize("KONTAKT-SIMON"), normalize("kontakt simon"))
        self.assertEqual(normalize("Lange Łukaszuk"), "langelukaszuk")
        self.assertEqual(normalize("TME Sp. z o.o."), "tme")

    def test_merged_trade_brands_resolve_to_the_baselinker_producer(self) -> None:
        self.assertEqual(self.brands.resolve("Berker").name, "Hager")
        self.assertEqual(self.brands.resolve("OSRAM").rule, "alias")
        self.assertEqual(self.brands.manufacturer_name("Osram"), "Ledvance")
        self.assertEqual(self.brands.manufacturer_name("Steinel"), "Lange Łukaszuk")

    def test_parent_brand_name_means_the_producer_on_the_list(self) -> None:
        # Philips jest w sklepie tylko marka nadrzedna (bez ID w BaseLinkerze); producent to Signify Lighting.
        self.assertEqual(self.brands.manufacturer_name("Philips"), "Signify Lighting")

    def test_listed_names_keep_the_shop_spelling(self) -> None:
        self.assertEqual(self.brands.manufacturer_name("HAGER"), "Hager")
        self.assertEqual(self.brands.manufacturer_name("Kontakt Simon"), "Kontakt-Simon")
        self.assertEqual(self.brands.resolve("SIGNIFY").rule, "company")

    def test_special_producers(self) -> None:
        self.assertEqual(self.brands.resolve("Polski Producent").rule, "by_data")
        self.assertEqual(self.brands.resolve("GE").rule, "no_brand")
        self.assertEqual(self.brands.manufacturer_name("GE"), "GE")
        self.assertEqual(self.brands.resolve("Nieznany").rule, "unknown")
        self.assertEqual(self.brands.manufacturer_name(" Nieznany "), "Nieznany")

    def test_names_lists_only_baselinker_producers(self) -> None:
        self.assertNotIn("Philips", self.brands.names())
        self.assertIn("Signify Lighting", self.brands.names())

    def test_missing_snapshot_changes_nothing(self) -> None:
        empty = ShopBrands.load(Path(tempfile.gettempdir()) / "brak_marek.json")
        self.assertFalse(empty)
        self.assertEqual(empty.manufacturer_name("Berker"), "Berker")

    def test_product_brand_prefers_the_brand_column(self) -> None:
        self.assertEqual(product_brand({"Marki": "Hager", "Atrybut Produktu: Producent": "Berker"}), "Hager")
        self.assertEqual(product_brand({"Atrybut Produktu: Producent": "Berker"}), "Berker")


class BrandsSnapshotTests(TestCase):
    def test_knowledge_writes_the_snapshot_read_by_shop_brands(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = write_brands(KNOWLEDGE, Path(temp_dir))
            self.assertEqual(path.name, "woo_brands_snapshot.json")
            data = json.loads(path.read_text(encoding="utf-8"))
            self.assertEqual(data["brands"][0]["name"], "Hager")
            self.assertEqual(ShopBrands.load(path).manufacturer_name("Berker"), "Hager")
            # Wtyczka przed 2.3 nie podaje marek - pliku nie nadpisujemy.
            self.assertIsNone(write_brands({"site_url": "https://alkan.pl/"}, Path(temp_dir)))


class BaseLinkerManufacturerTests(TestCase):
    def test_sync_sends_the_brand_from_the_baselinker_list(self) -> None:
        records = [
            ProductRecord(row_number=2, manufacturer_name="Berker"),
            ProductRecord(row_number=3, manufacturer_name="Hager"),
            ProductRecord(row_number=4, manufacturer_name="GE"),
            ProductRecord(row_number=5, manufacturer_name="Nowa Firma"),
        ]
        log: list[str] = []
        apply_shop_brands(records, ShopBrands.from_knowledge(KNOWLEDGE), log.append)
        self.assertEqual([record.manufacturer_name for record in records], ["Hager", "Hager", "GE", "Nowa Firma"])
        self.assertEqual(log, ["Producent Berker -> Hager (marka z listy BaseLinkera): 1 prod."])
        self.assertTrue(records[2].warnings)
        self.assertFalse(records[3].warnings)
