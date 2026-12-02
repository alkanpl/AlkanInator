"""Marki sklepu = producenci z BaseLinkera (od 2026-11 na produkcji, mu-plugin alkan-marka w sklepie).

Producent produktu to marka WooCommerce (`product_brand`, kolumna "Marki" w pliku z API),
a lista marek jest identyczna z lista producentow w BaseLinkerze. Marki handlowe sa scalone
z firma: Berker -> Hager, Osram -> Ledvance, Edo -> Elhurt, Philips -> Signify Lighting...
"Polski Producent" dostaje marke wg "Dane producenta" (fabryka kabli), GE/ANS/GP/Sunco sa bez marki.

Lista pochodzi z `py src/woo_api_cli.py knowledge` (wtyczka alkan-inator-bridge 2.3+) i lezy w
dictionaries/woo_brands_snapshot.json. Bez pliku resolve() zwraca "unknown", a manufacturer_name()
oddaje nazwe bez zmian.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from utils import strip_accents


ROOT = Path(__file__).resolve().parents[1]
BRANDS_FILE = ROOT / "dictionaries" / "woo_brands_snapshot.json"

# Forma prawna na koncu nazwy firmy (jak alkan_marka_normalize w sklepie): "TME SP. Z O.O." = "TME".
_LEGAL_FORM = re.compile(
    r"\s+(sp\.?\s*z\.?\s*o\.?\s*o\.?.*|s\.\s*a\.?|sp[oó][lł]ka\s+(akcyjna|jawna|komandytowa|z\s+ograniczon.*).*"
    r"|sp[oó][lł]ka|sp\.?\s*[jk]\.?|o\.o\.\s*z\s*o\.o\.)$",
    re.IGNORECASE,
)


def normalize(value: Any) -> str:
    """Klucz porownan: male litery bez polskich znakow, formy prawnej i znakow innych niz litery/cyfry.

    "KONTAKT-SIMON" = "Kontakt Simon" = slug "kontakt-simon".
    """
    text = str(value or "").replace("\xa0", " ").strip()
    text = _LEGAL_FORM.sub("", text)
    return re.sub(r"[^a-z0-9]", "", strip_accents(text.lower()).replace("ł", "l"))


@dataclass(frozen=True)
class Brand:
    name: str
    slug: str
    parent: str = ""
    count: int = 0
    featured: bool = True
    baselinker_id: int = 0
    producer_company: str = ""
    producer_address: str = ""
    producer_contact: str = ""
    aliases: tuple[str, ...] = ()

    @property
    def on_baselinker_list(self) -> bool:
        """Marka z listy producentow BaseLinkera (marka nadrzedna, np. Philips, nie ma ID)."""
        return self.baselinker_id > 0

    @property
    def producer_data(self) -> str:
        """Dane producenta (GPSR) w ukladzie atrybutu "Dane producenta": firma, adres, kontakt."""
        return ", ".join(part for part in (self.producer_company, self.producer_address, self.producer_contact) if part)


@dataclass(frozen=True)
class BrandMatch:
    """Wynik rozpoznania producenta.

    rule: "brand" (nazwa marki), "alias" (dawna nazwa scalona do marki, np. Berker -> Hager),
    "company" (nazwa firmy z danych producenta), "by_data" (Polski Producent - marka wg
    "Dane producenta"), "no_brand" (producent bez marki: GE, ANS, GP, Sunco), "unknown".
    """

    query: str
    rule: str
    brand: Brand | None = None

    @property
    def name(self) -> str:
        return self.brand.name if self.brand else ""


@dataclass
class ShopBrands:
    brands: list[Brand] = field(default_factory=list)
    by_data: list[str] = field(default_factory=list)
    no_brand: list[str] = field(default_factory=list)
    source: str = ""

    def __post_init__(self) -> None:
        self._by_name: dict[str, Brand] = {}
        self._by_alias: dict[str, Brand] = {}
        self._by_company: dict[str, Brand] = {}
        # Marki z listy BaseLinkera wygrywaja z markami nadrzednymi o tej samej nazwie.
        for brand in sorted(self.brands, key=lambda item: not item.on_baselinker_list):
            for key in (normalize(brand.name), normalize(brand.slug)):
                if key:
                    self._by_name.setdefault(key, brand)
            for alias in brand.aliases:
                if normalize(alias):
                    self._by_alias.setdefault(normalize(alias), brand)
            if normalize(brand.producer_company):
                self._by_company.setdefault(normalize(brand.producer_company), brand)
        self._by_data = {normalize(value) for value in self.by_data}
        self._no_brand = {normalize(value) for value in self.no_brand}

    @classmethod
    def from_knowledge(cls, knowledge: dict[str, Any]) -> "ShopBrands":
        rules = knowledge.get("brand_rules") or {}
        brands = [
            Brand(
                name=str(item.get("name", "")),
                slug=str(item.get("slug", "")),
                parent=str(item.get("parent", "") or ""),
                count=int(item.get("count") or 0),
                featured=bool(item.get("featured", True)),
                baselinker_id=int(item.get("baselinker_id") or 0),
                producer_company=str(item.get("producer_company", "") or ""),
                producer_address=str(item.get("producer_address", "") or ""),
                producer_contact=str(item.get("producer_contact", "") or ""),
                aliases=tuple(str(alias) for alias in item.get("aliases") or []),
            )
            for item in knowledge.get("brands") or []
            if item.get("name")
        ]
        return cls(
            brands=brands,
            by_data=[str(value) for value in rules.get("by_data") or []],
            no_brand=[str(value) for value in rules.get("no_brand") or []],
            source=str(knowledge.get("site_url", "") or knowledge.get("source", "")),
        )

    @classmethod
    def load(cls, path: str | Path | None = None) -> "ShopBrands":
        """Lista marek z dictionaries/woo_brands_snapshot.json; brak pliku = pusta lista."""
        path = Path(path) if path else BRANDS_FILE
        if not path.exists():
            return cls()
        return cls.from_knowledge(json.loads(path.read_text(encoding="utf-8")))

    def __bool__(self) -> bool:
        return bool(self.brands)

    def resolve(self, value: Any) -> BrandMatch:
        """Marka dla nazwy producenta albo marki z pliku dostawcy, atrybutu "Producent" lub kolumny "Marki"."""
        query = str(value or "").strip()
        key = normalize(query)
        if not key:
            return BrandMatch(query, "unknown")
        brand = self._by_name.get(key)
        if brand and brand.on_baselinker_list:
            return BrandMatch(query, "brand", brand)
        # Dawna nazwa przed marka nadrzedna: "Philips" to producent Signify Lighting, a nie marka nadrzedna bez ID.
        if key in self._by_alias:
            return BrandMatch(query, "alias", self._by_alias[key])
        if key in self._no_brand:
            return BrandMatch(query, "no_brand")
        if key in self._by_data:
            return BrandMatch(query, "by_data")
        if brand:
            return BrandMatch(query, "brand", brand)
        if key in self._by_company:
            return BrandMatch(query, "company", self._by_company[key])
        return BrandMatch(query, "unknown")

    def manufacturer_name(self, value: Any) -> str:
        """Nazwa producenta do BaseLinkera i kolumny "Marki": marka z listy albo nazwa bez zmian."""
        match = self.resolve(value)
        return match.name if match.brand else str(value or "").strip()

    def brand_for_producer_data(self, producer_data: Any) -> Brand | None:
        """Marka firmy z atrybutu "Dane producenta" ("ELEKTROKABEL, Turek, ..." -> Elektrokabel)."""
        company = str(producer_data or "").split(",", 1)[0]
        match = self.resolve(company)
        return match.brand if match.brand and match.brand.on_baselinker_list else None

    def names(self) -> list[str]:
        """Producenci z listy BaseLinkera (bez marek nadrzednych), alfabetycznie."""
        return sorted((brand.name for brand in self.brands if brand.on_baselinker_list), key=str.casefold)


def product_brand(row: dict[str, Any], attribute_prefix: str = "Atrybut Produktu: ") -> str:
    """Producent wiersza pliku ze sklepu: kolumna "Marki" (od wtyczki bridge 2.3), inaczej atrybut "Producent"."""
    brand = str(row.get("Marki") or "").strip()
    if brand:
        return brand
    return str(row.get(attribute_prefix + "Producent") or "").strip()
