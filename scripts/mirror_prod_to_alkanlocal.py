"""Lustro produktow produkcji (alkan.pl) w AlkanLocal.

Zrodlo to plik z `py src/woo_api_cli.py --profile prod pull --all` (uklad WP All Export,
np. `cache/woo_api/prod/katalog_prod_<data>.xlsx`) i `cache/woo_api/knowledge.json` z produkcji
(slugi kategorii, atrybutow i terminow). Zapis robi `scripts/alkanlocal_mirror.php` przez
WooCommerce w lokalnym WordPressie - sklep produkcyjny nie jest dotykany, a lokalne API mostu
(i jego limit produktow) nie jest uzywane.

Kroki (wszystkie domyslnie, `--only` wybiera czesc):
  prepare   - brakujace atrybuty globalne, kategorie, klasy wysylkowe, "Wysylka w ciagu"
  trash     - produkty, ktorych nie ma w pliku z produkcji, ida do kosza
  download  - brakujace zdjecia z alkan.pl/wp-content/uploads do tej samej sciezki w AlkanLocal
  create    - puste produkty z ID z produkcji PRZED zdjeciami (nowy zalacznik zajalby ID produktu;
              zalacznik juz stojacy na takim ID jest przenoszony na nowe ID)
  images    - zalaczniki mediow dla tych plikow (bez miniatur; `--thumbnails` je generuje)
  products  - tworzy produkty z ID z produkcji i nadpisuje pola wszystkich produktow
  relations - Up-Sells, Cross-Sells i Produkty kompatybilne po SKU
  finish    - liczniki terminow, cache

Przed uruchomieniem zrob kopie bazy AlkanLocal (mysqldump) - to jedyne cofniecie.
Raport problemow: reports/alkanlocal_mirror/lustro_prod_<data>.xlsx.

    py scripts/mirror_prod_to_alkanlocal.py --input cache/woo_api/prod/katalog_prod_2026-11-18.xlsx
"""

from __future__ import annotations

import argparse
import concurrent.futures
import datetime as dt
import json
import re
import subprocess
import sys
import time
import urllib.parse
from pathlib import Path

import openpyxl
import requests

ROOT = Path(__file__).resolve().parents[1]
PHP_DEFAULT = r"C:\laragon\bin\php\php-8.3.16-Win32-vs16-x64\php.exe"
SITE_DEFAULT = r"C:\laragon\www\AlkanLocal"
WORK_DIR = ROOT / "cache" / "alkanlocal_mirror"
REPORT_DIR = ROOT / "reports" / "alkanlocal_mirror"
UPLOADS_RE = re.compile(r"^https?://(?:www\.)?alkan\.pl/wp-content/uploads/(.+)$")
STEPS = ["prepare", "trash", "download", "create", "images", "products", "relations", "finish"]


def split_pipe(value) -> list[str]:
    return [part.strip() for part in str(value or "").split("|") if part.strip()]


def text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(value)
    return str(value)


def image_rel(url: str) -> str | None:
    match = UPLOADS_RE.match(url.strip())
    return urllib.parse.unquote(match.group(1)) if match else None


def build_data(input_path: Path, knowledge_path: Path) -> dict:
    knowledge = json.loads(knowledge_path.read_text(encoding="utf-8"))
    attr_by_column = {a["column"]: a for a in knowledge["attributes"]}
    term_slug = {
        a["taxonomy"]: {t["name"]: t["slug"] for t in a.get("terms", [])} for a in knowledge["attributes"]
    }
    tag_slug = {t["name"]: t["slug"] for t in knowledge["tags"]}

    wb = openpyxl.load_workbook(input_path, read_only=True)
    rows = wb["Worksheet"].iter_rows(values_only=True)
    header = [str(h) if h is not None else "" for h in next(rows)]
    ix = {h: i for i, h in enumerate(header)}
    attr_columns = [(h, attr_by_column[h]["taxonomy"]) for h in header if h in attr_by_column]
    unknown_columns = [h for h in header if h.startswith("Atrybut Produktu:") and h not in attr_by_column]

    products, images, other_images = [], set(), []
    for row in rows:
        get = lambda col: row[ix[col]] if col in ix else None  # noqa: E731
        rels = []
        for url in split_pipe(get("Image URL")):
            rel = image_rel(url)
            if rel:
                rels.append(rel)
                images.add((rel, url))
            else:
                other_images.append(url)
        permalink = text(get("Permalink")).rstrip("/")
        attributes = {}
        for column, taxonomy in attr_columns:
            names = split_pipe(row[ix[column]])
            if names:
                attributes[taxonomy] = [[n, term_slug[taxonomy].get(n, "")] for n in names]
        products.append(
            {
                "id": int(get("id")),
                "title": text(get("Title")),
                "content": text(get("Content")),
                "excerpt": text(get("Short Description")),
                "sku": text(get("SKU")),
                "status": text(get("Status")) or "draft",
                "slug": urllib.parse.unquote(permalink.rsplit("/", 1)[-1]) if "/sklep/" in permalink else "",
                "categories": split_pipe(get("Kategorie produktów")),
                "tags": [[t, tag_slug.get(t, "")] for t in split_pipe(get("Product Tags"))],
                "shipping_class": text(get("Shipping Class")),
                "shipping_within": split_pipe(get("Wysyłka w ciągu")),
                "backorders": text(get("Backorders")),
                "weight": text(get("Weight")),
                "length": text(get("Length")),
                "width": text(get("Width")),
                "height": text(get("Height")),
                "regular_price": text(get("Regular Price")),
                "sale_price": text(get("Sale Price")),
                "stock": text(get("Stock")),
                "stock_status": text(get("Stock Status")),
                "ean": text(get("EAN")),
                "images": rels,
                "product_attributes": text(get("Product Attributes")),
                "attributes": attributes,
                "upsells": split_pipe(get("Up-Sells")),
                "crosssells": split_pipe(get("Cross-Sells")),
                "compatible": split_pipe(get("_alkan_compatible_product_skus")),
            }
        )
    wb.close()
    products.sort(key=lambda p: p["id"])
    return {
        "products": products,
        "images": sorted(images),
        "other_images": other_images,
        "unknown_columns": unknown_columns,
        "taxonomies": {
            "attributes": [{"label": a["label"], "taxonomy": a["taxonomy"]} for a in knowledge["attributes"]],
            "categories": knowledge["categories"],
            "shipping_classes": knowledge["shipping_classes"],
            "shipping_within": knowledge["shipping_within"],
        },
    }


def download_images(images: list[tuple[str, str]], uploads: Path, workers: int, log) -> list[dict]:
    missing = [(rel, url) for rel, url in images if not (uploads / rel).exists()]
    log(f"download: {len(images)} zdjec w pliku, {len(missing)} brak w AlkanLocal")
    session = requests.Session()
    session.headers["User-Agent"] = "Mozilla/5.0 (AlkanInator mirror)"
    problems = []

    def fetch(item):
        rel, url = item
        try:
            response = session.get(url, timeout=60)
        except requests.RequestException as exc:
            return {"tryb": "download", "id": 0, "problem": "blad pobierania", "plik": rel, "blad": str(exc)}
        if response.status_code != 200 or not response.headers.get("Content-Type", "").startswith("image/"):
            return {"tryb": "download", "id": 0, "problem": f"HTTP {response.status_code}", "plik": rel}
        target = uploads / rel
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(response.content)
        except OSError as exc:
            # Np. sciezka dluzsza niz 260 znakow - Windows (i PHP) jej nie zapisze.
            return {"tryb": "download", "id": 0, "problem": "nie mozna zapisac pliku", "plik": rel, "blad": str(exc)}
        return None

    done = 0
    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
        for result in pool.map(fetch, missing):
            done += 1
            if result:
                problems.append(result)
            if done % 250 == 0:
                log(f"download: {done}/{len(missing)}")
    log(f"download: gotowe, problemow {len(problems)}")
    return problems


def run_php(args, mode: str, data_file: Path, log, offset: int = 0, limit: int = 0, env=None) -> tuple[list[dict], dict]:
    cmd = [args.php, "-d", "memory_limit=-1", "-d", "max_execution_time=0", str(ROOT / "scripts" / "alkanlocal_mirror.php"),
           args.site_root, mode, str(data_file), str(offset), str(limit)]
    proc = subprocess.run(cmd, capture_output=True, env=env, cwd=args.site_root)
    problems, summary, seen_summary = [], {}, False
    for line in proc.stdout.decode("utf-8", errors="replace").splitlines():
        line = line.strip()
        if not line.startswith("{"):
            continue
        try:
            obj = json.loads(line)
        except json.JSONDecodeError:
            continue
        if "podsumowanie" in obj:
            summary = obj["podsumowanie"] or {}
            seen_summary = True
        else:
            problems.append(obj)
    if proc.returncode != 0 or not seen_summary:
        stderr = proc.stderr.decode("utf-8", errors="replace")[-2000:]
        tail = proc.stdout.decode("utf-8", errors="replace")[-2000:]
        problems.append({"tryb": mode, "id": 0, "problem": f"PHP zakonczyl sie kodem {proc.returncode}",
                         "blad": (stderr or tail).strip(), "offset": offset})
    return problems, summary


def merge(total: dict, part: dict) -> None:
    for key, value in part.items():
        total[key] = total.get(key, 0) + value


def write_report(path: Path, summary: dict, problems: list[dict], meta: dict) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Podsumowanie"
    ws.append(["Pozycja", "Wartosc"])
    for key, value in meta.items():
        ws.append([key, value])
    for key, value in sorted(summary.items()):
        ws.append([key, value])
    ws2 = wb.create_sheet("Problemy")
    columns = ["tryb", "id", "problem"]
    for p in problems:
        for key in p:
            if key not in columns:
                columns.append(key)
    ws2.append(columns)
    for p in problems:
        ws2.append([text(p.get(c)) for c in columns])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", required=True, type=Path, help="plik z pull --all z produkcji")
    parser.add_argument("--knowledge", type=Path, default=ROOT / "cache" / "woo_api" / "knowledge.json")
    parser.add_argument("--site-root", default=SITE_DEFAULT)
    parser.add_argument("--php", default=PHP_DEFAULT)
    parser.add_argument("--only", help="kroki po przecinku: " + ",".join(STEPS))
    parser.add_argument("--batch", type=int, default=250, help="produktow na jedno uruchomienie PHP")
    parser.add_argument("--workers", type=int, default=6, help="watki pobierania zdjec")
    parser.add_argument("--thumbnails", action="store_true", help="generuj miniatury nowych zdjec (wolniej)")
    parser.add_argument("--limit-products", type=int, default=0, help="tylko N pierwszych produktow (proba)")
    args = parser.parse_args()

    steps = [s.strip() for s in args.only.split(",")] if args.only else STEPS
    for step in steps:
        if step not in STEPS:
            parser.error(f"nieznany krok: {step}")

    today = dt.date.today().isoformat()
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    log_path = WORK_DIR / f"lustro_{today}.log"
    log_file = log_path.open("a", encoding="utf-8")

    def log(message: str) -> None:
        line = f"{dt.datetime.now():%H:%M:%S} {message}"
        log_file.write(line + "\n")
        log_file.flush()
        print(line.encode("ascii", "replace").decode("ascii"), flush=True)

    started = time.time()
    data = build_data(args.input, args.knowledge)
    products = data["products"][: args.limit_products] if args.limit_products else data["products"]
    log(f"plik: {args.input.name}, produktow {len(products)}, zdjec {len(data['images'])}")
    if data["unknown_columns"]:
        # Atrybuty lokalne (nie pa_*): wartosci biore z kolumny Product Attributes.
        log(f"atrybuty lokalne (z Product Attributes): {len(data['unknown_columns'])} kolumn")

    products_file = WORK_DIR / "products.jsonl"
    with products_file.open("w", encoding="utf-8") as fh:
        for p in products:
            fh.write(json.dumps(p, ensure_ascii=False) + "\n")
    ids_file = WORK_DIR / "prod_ids.txt"
    ids_file.write_text("\n".join(str(p["id"]) for p in data["products"]), encoding="utf-8")
    needed = sorted({rel for p in products for rel in p["images"]})
    images_file = WORK_DIR / "images.json"
    images_file.write_text(json.dumps(needed, ensure_ascii=False), encoding="utf-8")
    tax_file = WORK_DIR / "taxonomies.json"
    tax_file.write_text(json.dumps(data["taxonomies"], ensure_ascii=False), encoding="utf-8")

    summary: dict = {}
    problems: list[dict] = [{"tryb": "plik", "id": 0, "problem": "zdjecie spoza alkan.pl/wp-content/uploads", "plik": u}
                            for u in data["other_images"]]
    uploads = Path(args.site_root) / "wp-content" / "uploads"
    env = None
    if args.thumbnails:
        import os
        env = dict(os.environ, MIRROR_THUMBNAILS="1")

    for step in steps:
        t0 = time.time()
        if step == "download":
            wanted = set(needed)
            problems += download_images([i for i in data["images"] if i[0] in wanted], uploads, args.workers, log)
        elif step in ("prepare", "trash", "create", "finish"):
            if step == "trash" and args.limit_products:
                log("trash: pominiete przy --limit-products")
                continue
            data_file = {"prepare": tax_file, "trash": ids_file, "create": products_file, "finish": tax_file}[step]
            part_problems, part = run_php(args, step, data_file, log)
            problems += part_problems
            merge(summary, part)
        else:
            total = len(needed) if step == "images" else len(products)
            batch = args.batch * (4 if step in ("images", "relations") else 1)
            data_file = images_file if step == "images" else products_file
            for offset in range(0, total, batch):
                part_problems, part = run_php(args, step, data_file, log, offset, batch, env)
                problems += part_problems
                merge(summary, part)
                log(f"{step}: {min(offset + batch, total)}/{total}, problemow {len(problems)}")
        log(f"{step}: gotowe w {time.time() - started - (t0 - started):.0f} s, podsumowanie {json.dumps(summary, ensure_ascii=False)}")

    report = REPORT_DIR / f"lustro_prod_{today}.xlsx"
    write_report(report, summary, problems, {
        "plik z produkcji": str(args.input),
        "kroki": ",".join(steps),
        "produktow w pliku": len(products),
        "czas [min]": round((time.time() - started) / 60, 1),
    })
    log(f"raport: {report.relative_to(ROOT)}, problemow {len(problems)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
