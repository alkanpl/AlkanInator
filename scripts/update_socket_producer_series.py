"""Preserve existing producer and series assignments under the new parent."""

from __future__ import annotations

import argparse
import csv
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill


ROOT = "Gniazdka i łączniki"
PARENT = f"{ROOT} > Serie i producenci"
PRODUCERS = {
    "Gniazdka Kontakt Simon": "Kontakt Simon",
    "Gniazdka Ospel": "Ospel",
    "Hager / Berker": "Hager / Berker",
    "Gniazdka Karlik": "Karlik",
    "Gniazdka Kos": "Kos",
    "Elektro-Plast Nasielsk": "Elektro-Plast Nasielsk",
}


def split_paths(value: object) -> list[str]:
    return [path.strip() for path in str(value or "").split("|") if path.strip()]


def append_unique(paths: list[str], path: str) -> None:
    if path not in paths:
        paths.append(path)


def producer_paths(source_value: object, previous_value: object) -> tuple[list[str], list[str]]:
    original = split_paths(source_value)
    previous = split_paths(previous_value)
    result: list[str] = []
    legacy: list[str] = []
    for path in original:
        parts = [part.strip() for part in path.split(">")]
        if len(parts) < 2 or parts[0].casefold() != ROOT.casefold():
            continue
        if parts[1] in PRODUCERS:
            target = f"{PARENT} > {PRODUCERS[parts[1]]}"
            append_unique(result, target)
            if len(parts) > 2:
                append_unique(result, target + " > " + " > ".join(parts[2:]))
        elif parts[1] != "Gniazdka natynkowe":
            # Schneider Electric is present in the old shop, but absent from
            # the supplied new tree. Keep its exact existing assignment.
            target = ROOT + " > " + " > ".join(parts[1:])
            append_unique(legacy, target)
    if not result:
        # A few products have no original producer branch. Retain the
        # producer inferred earlier from their product attribute.
        for path in previous:
            if path.startswith(PARENT + " > "):
                append_unique(result, path)
    return result, legacy


def replace_paths(value: object, source_value: object) -> tuple[str, list[str], list[str]]:
    previous = split_paths(value)
    result = [path for path in previous if path != PARENT and not path.startswith(PARENT + " > ")]
    producer, legacy = producer_paths(source_value, value)
    if producer:
        append_unique(result, PARENT)
        for path in producer:
            parts = path.split(" > ")
            for length in range(3, len(parts) + 1):
                append_unique(result, " > ".join(parts[:length]))
    for path in legacy:
        parts = path.split(" > ")
        for length in range(2, len(parts) + 1):
            append_unique(result, " > ".join(parts[:length]))
    return "|".join(result), producer, legacy


def category_ids(snapshot: Path) -> dict[str, int]:
    with snapshot.open(encoding="utf-8-sig", newline="") as handle:
        rows = csv.DictReader((line for line in handle if not line.startswith("#")), delimiter="\t")
        return {row["name"]: int(row["term_id"]) for row in rows if int(row["parent_id"]) == 323}


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--snapshot", type=Path, required=True)
    parser.add_argument("--review-input", type=Path, required=True)
    parser.add_argument("--review-output", type=Path, required=True)
    args = parser.parse_args()
    if args.input.resolve() == args.output.resolve() or args.review_input.resolve() == args.review_output.resolve():
        raise ValueError("Nie wolno nadpisac pliku wejsciowego")

    workbook = load_workbook(args.input)
    mapping = workbook["Przyporządkowanie"]
    columns = {cell.value: cell.column for cell in mapping[1]}
    id_col, sku_col = columns["ID"], columns["SKU"]
    path_col, old_col = columns["Wszystkie nowe ścieżki"], columns["Obecne kategorie"]
    source_col = columns["source"]
    corrections: dict[int, tuple[str, list[str], list[str]]] = {}
    group_counts = Counter()
    legacy_count = 0
    path_counts = Counter()
    for row in mapping.iter_rows(min_row=2):
        product_id = int(row[id_col - 1].value)
        updated, producer, legacy = replace_paths(row[path_col - 1].value, row[old_col - 1].value)
        if updated != row[path_col - 1].value:
            row[path_col - 1].value = updated
            source_cell = row[source_col - 1]
            current = str(source_cell.value or "")
            source_cell.value = current + ("; " if current else "") + "Obecne kategorie (producent i seria)"
        corrections[product_id] = (updated, producer, legacy)
        for path in producer:
            if path.count(" > ") == 2:
                group_counts[path.rsplit(" > ", 1)[-1]] += 1
        if legacy:
            legacy_count += 1
        path_counts.update(split_paths(updated))

    review = workbook["Do sprawdzenia"]
    review_cols = {cell.value: cell.column for cell in review[1]}
    for row in review.iter_rows(min_row=2):
        product_id = int(row[review_cols["ID"] - 1].value)
        updated = corrections[product_id][0]
        row[review_cols["Wszystkie nowe ścieżki"] - 1].value = updated

    summary = workbook["Podsumowanie"]
    if summary.cell(12, 1).value != "Ścieżka kategorii":
        raise ValueError("Nieoczekiwany uklad podsumowania")
    summary.delete_rows(13, summary.max_row - 12)
    for path, number in path_counts.most_common():
        summary.append([path, number])
    audit = workbook["Podsumowanie audytu"]
    audit.append(["Zachowane ścieżki producentów i serii", sum(group_counts.values()) + legacy_count])
    audit.append(["Istniejąca ścieżka Schneider Electric poza nowym drzewem", legacy_count])

    plan = workbook.create_sheet("Plan kategorii producentów", 5)
    plan.append(["ID kategorii", "Obecna nazwa", "Nowa nazwa", "Nowy rodzic", "Produkty w eksporcie", "Działanie w sklepie"])
    ids = category_ids(args.snapshot)
    parent_id = ids.get("Serie i producenci")
    if parent_id is None:
        raise ValueError("Nie rozpoznano kategorii nadrzędnej Serie i producenci")
    for old_name, new_name in PRODUCERS.items():
        if old_name not in ids:
            raise ValueError(f"Nie ma kategorii producenta: {old_name}")
        plan.append([ids[old_name], old_name, new_name, f"Serie i producenci (ID {parent_id})", group_counts[new_name], "Przenieść istniejącą kategorię; zachować jej serie podrzędne"])
    plan.append([ids.get("Schneider Electric"), "Schneider Electric", "bez zmiany", "Gniazdka i Łączniki", legacy_count, "Poza drzewem użytkowniczki; zachowano obecną ścieżkę"])
    plan.freeze_panes = "A2"
    plan.auto_filter.ref = plan.dimensions
    for cell in plan[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
    for col, width in {"A": 16, "B": 30, "C": 28, "D": 34, "E": 22, "F": 75}.items():
        plan.column_dimensions[col].width = width
    args.output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(args.output)

    review_book = load_workbook(args.review_input)
    for sheet_name in ("Do decyzji", "Ostrzeżenia"):
        sheet = review_book[sheet_name]
        review_columns = {cell.value: cell.column for cell in sheet[1]}
        for row in sheet.iter_rows(min_row=2):
            product_id = int(row[review_columns["ID produktu"] - 1].value)
            producer, legacy = corrections[product_id][1:]
            extra_cell = row[review_columns["Pozostałe proponowane ścieżki"] - 1]
            extra = [path for path in split_paths(extra_cell.value) if not path.startswith(PARENT + " > ")]
            for path in producer + legacy:
                if path not in extra:
                    extra.append(path)
            extra_cell.value = "|".join(extra)
    args.review_output.parent.mkdir(parents=True, exist_ok=True)
    review_book.save(args.review_output)
    print(f"Produkty z zachowanym producentem: {sum(group_counts.values())}; poza nowym drzewem: {legacy_count}")
    print(f"Wynik: {args.output}; kontrola: {args.review_output}")


if __name__ == "__main__":
    main()
