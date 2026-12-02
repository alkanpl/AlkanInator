import importlib.util
import json
import tempfile
import unittest
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("mirror_prod_to_alkanlocal", ROOT / "scripts" / "mirror_prod_to_alkanlocal.py")
mirror = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mirror)

HEADER = [
    "id", "Title", "Content", "Short Description", "SKU", "Status", "Kategorie produktów", "Product Tags",
    "Shipping Class", "Wysyłka w ciągu", "Backorders", "Weight", "Up-Sells", "Cross-Sells",
    "_alkan_compatible_product_skus", "Image URL", "Regular Price", "Sale Price", "Stock", "Stock Status", "EAN",
    "Permalink", "Product Attributes", "Atrybut Produktu: Kolor", "Atrybut Produktu: Kompatybilny Z",
]


class BuildDataTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        tmp = Path(self.tmp.name)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Worksheet"
        ws.append(HEADER)
        ws.append([
            200, "Gniazdo podwójne", "<p>Opis</p><script type=\"application/ld+json\">{}</script>", "", "GHE-2d/KRL",
            "publish", "Gniazdka i Łączniki>Gniazdka natynkowe|Karlik", "Gniazdo hermetyczne Karlik JUNIOR",
            "Standard", "Niedostępne|Termin realizacji do potwierdzenia (około 7 dni)", "notify", 0.16,
            "A/KRL|B/KRL", "", "C/KRL",
            "https://alkan.pl/wp-content/uploads/2019/09/GNIAZDO-PODW%C3%93JNE.jpg|https://alkan.pl/wp-content/uploads/2017/04/x.png",
            21.0, None, "0", "onbackorder", "5903292631196",
            "https://alkan.pl/sklep/gniazdo-podwojne-ghe-2d/", "a:0:{}", "Biały|Szary", "Simon 54",
        ])
        ws.append([100, "Ramka", "", "", "R1", "draft", "", "", "", "", "no", None, "", "", "", "",
                   "9.5", "8", "", "instock", "", "", "", "", ""])
        self.input = tmp / "pull.xlsx"
        wb.save(self.input)
        self.knowledge = tmp / "knowledge.json"
        self.knowledge.write_text(json.dumps({
            "attributes": [{"label": "Kolor", "taxonomy": "pa_kolor", "column": "Atrybut Produktu: Kolor",
                            "terms": [{"name": "Biały", "slug": "bialy"}]}],
            "tags": [{"name": "Gniazdo hermetyczne Karlik JUNIOR", "slug": "gniazdo-hermetyczne-karlik-junior"}],
            "categories": [], "shipping_classes": [], "shipping_within": [],
        }, ensure_ascii=False), encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def test_record_fields(self):
        data = mirror.build_data(self.input, self.knowledge)
        first, second = data["products"]
        self.assertEqual([first["id"], second["id"]], [100, 200], "posortowane po ID")
        p = second
        self.assertEqual(p["slug"], "gniazdo-podwojne-ghe-2d")
        self.assertEqual(p["images"], ["2019/09/GNIAZDO-PODWÓJNE.jpg", "2017/04/x.png"])
        self.assertEqual(p["categories"], ["Gniazdka i Łączniki>Gniazdka natynkowe", "Karlik"])
        self.assertEqual(p["tags"], [["Gniazdo hermetyczne Karlik JUNIOR", "gniazdo-hermetyczne-karlik-junior"]])
        self.assertEqual(p["shipping_within"], ["Niedostępne", "Termin realizacji do potwierdzenia (około 7 dni)"])
        self.assertEqual(p["attributes"], {"pa_kolor": [["Biały", "bialy"], ["Szary", ""]]})
        self.assertEqual((p["regular_price"], p["sale_price"], p["weight"]), ("21", "", "0.16"))
        self.assertEqual((p["upsells"], p["compatible"]), (["A/KRL", "B/KRL"], ["C/KRL"]))
        self.assertIn("<script", p["content"])
        self.assertEqual(data["unknown_columns"], ["Atrybut Produktu: Kompatybilny Z"], "atrybut lokalny")
        self.assertEqual(second["status"], "publish")
        self.assertEqual((first["slug"], first["images"], first["stock"]), ("", [], ""))

    def test_image_outside_uploads_is_reported(self):
        self.assertIsNone(mirror.image_rel("https://example.com/a.jpg"))
        self.assertEqual(mirror.image_rel("https://www.alkan.pl/wp-content/uploads/a%20b.jpg"), "a b.jpg")


if __name__ == "__main__":
    unittest.main()
