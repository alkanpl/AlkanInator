"""Extend colour navigation to all families in an audited category workbook."""

from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill


COLOR_LEAVES = {
    "biały": "Gniazdka i łączniki białe",
    "czarny": "Gniazdka i łączniki czarne",
    "kaszmir": "Gniazdka i łączniki kaszmirowe",
}
ROOT = "Gniazdka i łączniki"
PARENT = f"{ROOT} > Kolekcje kolorystyczne"


def update_paths(value: object, color: object) -> tuple[str, list[str]]:
    paths = [path.strip() for path in str(value or "").split("|") if path.strip()]
    leaves = [COLOR_LEAVES[part.strip().casefold()] for part in str(color or "").split("|") if part.strip().casefold() in COLOR_LEAVES]
    added: list[str] = []
    if leaves and PARENT not in paths:
        paths.append(PARENT)
        added.append(PARENT)
    for leaf in dict.fromkeys(leaves):
        path = f"{PARENT} > {leaf}"
        if path not in paths:
            paths.append(path)
            added.append(path)
    return "|".join(paths), added


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--review-input", type=Path)
    parser.add_argument("--review-output", type=Path)
    args = parser.parse_args()
    if args.input.resolve() == args.output.resolve():
        raise ValueError("Nie wolno nadpisac pliku wejsciowego")
    if bool(args.review_input) != bool(args.review_output):
        raise ValueError("Podaj oba pliki kontrolne albo zadnego")
    if args.review_input and args.review_input.resolve() == args.review_output.resolve():
        raise ValueError("Nie wolno nadpisac pliku kontrolnego")
    workbook = load_workbook(args.input)
    mapping = workbook["Przyporządkowanie"]
    headers = {cell.value: cell.column for cell in mapping[1]}
    id_col, sku_col = headers["ID"], headers["SKU"]
    path_col, color_col = headers["Wszystkie nowe ścieżki"], headers["Kolor"]
    source_col = headers["source"]
    corrections: dict[int, tuple[str, list[str]]] = {}
    details = workbook.create_sheet("Korekta kolorów", 4)
    details.append(["ID", "SKU", "Podkategoria 1", "Kolor", "Dodane ścieżki kolorystyczne"])
    counts = Counter()
    by_group = Counter()
    for row in mapping.iter_rows(min_row=2):
        product_id = int(row[id_col - 1].value)
        updated, added = update_paths(row[path_col - 1].value, row[color_col - 1].value)
        if added:
            row[path_col - 1].value = updated
            previous = str(row[source_col - 1].value or "")
            row[source_col - 1].value = previous + ("; " if previous else "") + "Kolor"
            corrections[product_id] = (updated, added)
            group = row[headers["Nowa podkategoria 1"] - 1].value
            by_group[str(group)] += 1
            details.append([product_id, row[sku_col - 1].value, group, row[color_col - 1].value, "|".join(added)])
        for path in str(row[path_col - 1].value or "").split("|"):
            if path:
                counts[path] += 1

    review = workbook["Do sprawdzenia"]
    review_headers = {cell.value: cell.column for cell in review[1]}
    for row in review.iter_rows(min_row=2):
        product_id = int(row[review_headers["ID"] - 1].value)
        if product_id in corrections:
            row[review_headers["Wszystkie nowe ścieżki"] - 1].value = corrections[product_id][0]
            source_cell = row[review_headers["source"] - 1]
            previous = str(source_cell.value or "")
            source_cell.value = previous + ("; " if previous else "") + "Kolor"

    summary = workbook["Podsumowanie"]
    if summary.cell(12, 1).value != "Ścieżka kategorii":
        raise ValueError("Nieoczekiwany uklad podsumowania")
    summary.delete_rows(13, summary.max_row - 12)
    for path, number in counts.most_common():
        summary.append([path, number])
    audit = workbook["Podsumowanie audytu"]
    audit.append(["Korekta kolekcji kolorystycznych", len(corrections)])
    for group, number in by_group.most_common():
        audit.append([f"Dodane kolory: {group}", number])
    details.freeze_panes = "A2"
    details.auto_filter.ref = details.dimensions
    for cell in details[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
    for col, width in {"A": 12, "B": 26, "C": 32, "D": 25, "E": 110}.items():
        details.column_dimensions[col].width = width
    args.output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(args.output)
    if args.review_input:
        review_book = load_workbook(args.review_input)
        reviewed = 0
        for sheet_name in ("Do decyzji", "Ostrzeżenia"):
            sheet = review_book[sheet_name]
            review_cols = {cell.value: cell.column for cell in sheet[1]}
            for row in sheet.iter_rows(min_row=2):
                product_id = int(row[review_cols["ID produktu"] - 1].value)
                if product_id not in corrections:
                    continue
                extra_cell = row[review_cols["Pozostałe proponowane ścieżki"] - 1]
                extra = [path.strip() for path in str(extra_cell.value or "").split("|") if path.strip()]
                for path in corrections[product_id][1]:
                    if path.startswith(PARENT + " > ") and path not in extra:
                        extra.append(path)
                extra_cell.value = "|".join(extra)
                reviewed += 1
        args.review_output.parent.mkdir(parents=True, exist_ok=True)
        review_book.save(args.review_output)
        print(f"Pozycje w pliku kontrolnym z nowymi kolorami: {reviewed}; wynik: {args.review_output}")
    print(f"Produkty z dodana kolekcja koloru: {len(corrections)}; grupy: {dict(by_group)}")
    print(f"Wynik: {args.output}")


if __name__ == "__main__":
    main()
