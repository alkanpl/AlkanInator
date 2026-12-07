"""Add missing shop categories to a fresh production pull without removing any."""

from __future__ import annotations

import argparse
import re
from collections import Counter
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from prepare_socket_category_upload import key, shop_paths


ROOT = "Gniazdka i Łączniki"
SERIES = f"{ROOT}>Serie i producenci"
HERMETIC = f"{ROOT}>Gniazda elektryczne>Hermetyczne"
OUTDOOR = f"{ROOT}>Gniazda elektryczne>Zewnętrzne i ogrodowe"
DIMMER_PARENT = f"{ROOT}>Ściemniacze i sterowniki"
DIMMER_LED = f"{DIMMER_PARENT}>Ściemniacze LED"
LED = re.compile(r"(?<!\w)LED(?!\w)", re.IGNORECASE)


def split_paths(value: object) -> list[str]:
    return [path.strip() for path in str(value or "").split("|") if path.strip()]


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--dimmer-review", type=Path, required=True)
    parser.add_argument("--snapshot", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()
    if args.source.resolve() == args.output.resolve():
        raise ValueError("Nie wolno nadpisac eksportu produkcyjnego")
    catalog = shop_paths(args.snapshot)
    for path in (SERIES, HERMETIC, OUTDOOR, DIMMER_PARENT, DIMMER_LED):
        if key(path) not in catalog:
            raise ValueError(f"Nie ma kategorii w sklepie: {path}")
    dimmer_sheet = load_workbook(args.dimmer_review, read_only=True, data_only=True)["Brak podkategorii w sklepie"]
    dimmer_ids = {int(row[0]) for row in dimmer_sheet.iter_rows(min_row=2, values_only=True)}

    workbook = load_workbook(args.source)
    if "_alkan" not in workbook or workbook["_alkan"].sheet_state != "hidden":
        raise ValueError("Brakuje ukrytego arkusza _alkan")
    sheet = workbook["Worksheet"]
    headers = {cell.value: cell.column for cell in sheet[1]}
    counts = Counter()
    changes = []
    uncertain = []
    seen_ids = set()
    for row_idx in range(2, sheet.max_row + 1):
        product_id = int(sheet.cell(row_idx, headers["id"]).value)
        if product_id in seen_ids:
            raise ValueError(f"Powtorzony ID: {product_id}")
        seen_ids.add(product_id)
        sku = sheet.cell(row_idx, headers["SKU"]).value
        title = str(sheet.cell(row_idx, headers["Title"]).value or "")
        content = str(sheet.cell(row_idx, headers["Content"]).value or "")
        short = str(sheet.cell(row_idx, headers["Short Description"]).value or "")
        cell = sheet.cell(row_idx, headers["Kategorie produktów"])
        before = str(cell.value or "")
        current = split_paths(before)
        current_keys = {key(path) for path in current}
        added = []
        sources = []

        def append(path: str, reason: str) -> None:
            canonical = catalog[key(path)]
            if key(canonical) not in current_keys:
                current.append(canonical)
                current_keys.add(key(canonical))
                added.append(canonical)
                sources.append(reason)

        append(SERIES, "decyzja użytkowniczki: wszystkie produkty")
        if key(HERMETIC) in current_keys:
            append(OUTDOOR, "istniejąca kategoria Hermetyczne + decyzja użytkowniczki")
        if product_id in dimmer_ids:
            if LED.search(title + " " + content + " " + short):
                append(DIMMER_LED, "LED potwierdzone w nazwie lub opisie")
            else:
                uncertain.append((product_id, sku, title, "Brak potwierdzenia LED w nazwie i opisach", "DO_SPRAWDZENIA"))
        if added:
            cell.value = "|".join(current)
            counts["products_changed"] += 1
            counts["category_additions"] += len(added)
            for path in added:
                counts[path] += 1
            changes.append((product_id, sku, title, before, "|".join(added), cell.value, "; ".join(sources), "wysoka", "OK"))
    if len(seen_ids) != len(dimmer_ids | seen_ids):
        raise ValueError(f"Brakuje {len(dimmer_ids - seen_ids)} produktow z listy sciemniaczy")
    args.output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(args.output)

    report = Workbook()
    summary = report.active
    summary.title = "Podsumowanie"
    for item in (
        ("Eksport produkcyjny", args.source.name),
        ("Produkty w pliku", len(seen_ids)),
        ("Produkty ze zmianą kategorii", counts["products_changed"]),
        ("Dodane przypisania", counts["category_additions"]),
        ("Dodane do Serie i producenci", counts[catalog[key(SERIES)]]),
        ("Dodane do Zewnętrzne i ogrodowe", counts[catalog[key(OUTDOOR)]]),
        ("Dodane do Ściemniacze LED", counts[catalog[key(DIMMER_LED)]]),
        ("Ściemniacze bez potwierdzenia LED", len(uncertain)),
        ("Zasada", "Nie usunięto żadnej dotychczasowej kategorii; zmieniono tylko kolumnę Kategorie produktów."),
    ):
        summary.append(item)
    summary.column_dimensions["A"].width = 45
    summary.column_dimensions["B"].width = 110
    changed = report.create_sheet("Dodane kategorie")
    changed.append(("ID", "SKU", "Tytuł", "Dotychczasowe kategorie", "Dodane kategorie", "Kategorie po zmianie", "source", "confidence", "status"))
    for item in changes:
        changed.append(item)
    review = report.create_sheet("Ściemniacze do sprawdzenia")
    review.append(("ID", "SKU", "Tytuł", "Powód", "status"))
    for item in uncertain:
        review.append(item)
    for tab in (changed, review):
        tab.freeze_panes = "A2"
        tab.auto_filter.ref = tab.dimensions
        for cell in tab[1]:
            cell.font = Font(name="Arial", bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17365D")
        for col, width in {"A": 12, "B": 26, "C": 75, "D": 100, "E": 75, "F": 120, "G": 70, "H": 16, "I": 20}.items():
            tab.column_dimensions[col].width = width
    args.report.parent.mkdir(parents=True, exist_ok=True)
    report.save(args.report)
    print(f"Produkty: {len(seen_ids)}; dodane serie: {counts[catalog[key(SERIES)]]}; outdoor: {counts[catalog[key(OUTDOOR)]]}; dimmer LED: {counts[catalog[key(DIMMER_LED)]]}; dimmery do sprawdzenia: {len(uncertain)}")
    print(f"Wynik: {args.output}; raport: {args.report}")


if __name__ == "__main__":
    main()
