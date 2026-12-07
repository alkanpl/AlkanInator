"""Keep every current Woo category and add available new socket categories."""

from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill


ROOT = "Gniazdka i łączniki"
PRODUCER_BRANCH = f"{ROOT} > Serie i producenci"
DIMMER_LEAF = f"{ROOT} > Ściemniacze i sterowniki > Ściemniacze"
DIMMER_PARENT = f"{ROOT} > Ściemniacze i sterowniki"


def paths(value: object) -> list[str]:
    return [part.strip() for part in str(value or "").split("|") if part.strip()]


def add(result: list[str], path: str) -> None:
    if path not in result:
        result.append(path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--review-input", type=Path, required=True)
    parser.add_argument("--review-output", type=Path, required=True)
    args = parser.parse_args()
    if args.input.resolve() == args.output.resolve() or args.review_input.resolve() == args.review_output.resolve():
        raise ValueError("Nie wolno nadpisac pliku wejsciowego")

    book = load_workbook(args.input)
    sheet = book["Przyporządkowanie"]
    cols = {cell.value: cell.column for cell in sheet[1]}
    corrected = {}
    existing_counts = Counter()
    missing_dimmers = []
    path_counts = Counter()
    for row in sheet.iter_rows(min_row=2):
        product_id = int(row[cols["ID"] - 1].value)
        sku = row[cols["SKU"] - 1].value
        old = paths(row[cols["Obecne kategorie"] - 1].value)
        proposed = paths(row[cols["Wszystkie nowe ścieżki"] - 1].value)
        final = [path for path in proposed if path != PRODUCER_BRANCH and not path.startswith(PRODUCER_BRANCH + " > ") and path != DIMMER_LEAF]
        for path in old:
            parts = [part.strip() for part in path.split(">")]
            for length in range(1, len(parts) + 1):
                add(final, " > ".join(parts[:length]))
            existing_counts[path] += 1
        if DIMMER_LEAF in proposed:
            missing_dimmers.append((product_id, sku, row[cols["Tytuł"] - 1].value))
            note = str(row[cols["Uwagi"] - 1].value or "")
            row[cols["Uwagi"] - 1].value = note + ("; " if note else "") + "W sklepie brak podkategorii Ściemniacze; przypisano do kategorii nadrzędnej"
            if row[cols["Podstawowa ścieżka"] - 1].value == DIMMER_LEAF:
                row[cols["Podstawowa ścieżka"] - 1].value = DIMMER_PARENT
                row[cols["Nowa podkategoria 2"] - 1].value = None
            functional = [path for path in paths(row[cols["Wszystkie ścieżki funkcjonalne"] - 1].value) if path != DIMMER_LEAF]
            row[cols["Wszystkie ścieżki funkcjonalne"] - 1].value = "|".join(functional)
        row[cols["Wszystkie nowe ścieżki"] - 1].value = "|".join(final)
        corrected[product_id] = ("|".join(final), row[cols["Podstawowa ścieżka"] - 1].value, row[cols["Nowa podkategoria 2"] - 1].value, row[cols["Wszystkie ścieżki funkcjonalne"] - 1].value, row[cols["Uwagi"] - 1].value)
        path_counts.update(final)

    for sheet_name in ("Do sprawdzenia",):
        review_sheet = book[sheet_name]
        rc = {cell.value: cell.column for cell in review_sheet[1]}
        for row in review_sheet.iter_rows(min_row=2):
            product_id = int(row[rc["ID"] - 1].value)
            new_paths, primary, leaf, functional, note = corrected[product_id]
            for name, value in (("Wszystkie nowe ścieżki", new_paths), ("Podstawowa ścieżka", primary), ("Nowa podkategoria 2", leaf), ("Wszystkie ścieżki funkcjonalne", functional), ("Uwagi", note)):
                row[rc[name] - 1].value = value

    summary = book["Podsumowanie"]
    if summary.cell(12, 1).value != "Ścieżka kategorii":
        raise ValueError("Nieoczekiwany uklad podsumowania")
    summary.cell(10, 2).value = "Istniejące kategorie producentów i serii zostają bez zmian; dodawane są kategorie funkcjonalne i kolorystyczne."
    summary.delete_rows(13, summary.max_row - 12)
    for path, number in path_counts.most_common():
        summary.append([path, number])
    audit = book["Podsumowanie audytu"]
    audit.append(["Zachowane dotychczasowe ścieżki kategorii", sum(existing_counts.values())])
    audit.append(["Produkty bez niedostępnego liścia Ściemniacze", len(missing_dimmers)])
    if "Plan kategorii producentów" in book:
        del book["Plan kategorii producentów"]
    kept = book.create_sheet("Zachowane kategorie")
    kept.append(["Dotychczasowa ścieżka", "Produkty", "Zasada"])
    for path, number in existing_counts.most_common():
        kept.append([path, number, "Zachowana bez zmiany"])
    unavailable = book.create_sheet("Brak podkategorii w sklepie")
    unavailable.append(["ID", "SKU", "Tytuł", "W drzewie", "W pliku do wgrania"])
    for product_id, sku, title in missing_dimmers:
        unavailable.append([product_id, sku, title, DIMMER_LEAF, DIMMER_PARENT])
    for extra in (kept, unavailable):
        extra.freeze_panes = "A2"
        extra.auto_filter.ref = extra.dimensions
        for cell in extra[1]:
            cell.font = Font(name="Arial", bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17365D")
        extra.column_dimensions["A"].width = 80 if extra == kept else 14
        extra.column_dimensions["B"].width = 25
        extra.column_dimensions["C"].width = 72
        extra.column_dimensions["D"].width = 75
        extra.column_dimensions["E"].width = 75
    args.output.parent.mkdir(parents=True, exist_ok=True)
    book.save(args.output)

    review_book = load_workbook(args.review_input)
    for name in ("Do decyzji", "Ostrzeżenia"):
        review_sheet = review_book[name]
        rc = {cell.value: cell.column for cell in review_sheet[1]}
        for row in review_sheet.iter_rows(min_row=2):
            product_id = int(row[rc["ID produktu"] - 1].value)
            extras = [path for path in paths(row[rc["Pozostałe proponowane ścieżki"] - 1].value) if path != PRODUCER_BRANCH and not path.startswith(PRODUCER_BRANCH + " > ")]
            row[rc["Pozostałe proponowane ścieżki"] - 1].value = "|".join(extras)
            if product_id in {item[0] for item in missing_dimmers}:
                row[rc["Proponowana podkategoria 2"] - 1].value = None
                row[rc["Proponowana ścieżka"] - 1].value = DIMMER_PARENT
    args.review_output.parent.mkdir(parents=True, exist_ok=True)
    review_book.save(args.review_output)
    print(f"Zachowane oryginalne przypisania: {sum(existing_counts.values())}; sciezki: {len(existing_counts)}")
    print(f"Niedostepny lisc Sciemniacze: {len(missing_dimmers)} produktow przypisano do rodzica")
    print(f"Wynik: {args.output}; kontrola: {args.review_output}")


if __name__ == "__main__":
    main()
