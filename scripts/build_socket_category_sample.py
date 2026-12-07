"""Build a small test workbook from a fresh Woo pull and full patch."""

from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from prepare_socket_category_upload import key


def rows_by_id(path: Path) -> dict[int, tuple]:
    sheet = load_workbook(path, read_only=True, data_only=True)["Worksheet"]
    headers = {cell.value: i for i, cell in enumerate(sheet[1])}
    return {int(row[headers["id"]]): row for row in sheet.iter_rows(min_row=2, values_only=True)}


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--fresh-sample", type=Path, required=True)
    parser.add_argument("--full-before", type=Path, required=True)
    parser.add_argument("--full-after", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument("--expected-count", type=int, required=True)
    args = parser.parse_args()
    if args.output.resolve() == args.fresh_sample.resolve():
        raise ValueError("Nie wolno nadpisac eksportu probki")
    before = rows_by_id(args.full_before)
    after = rows_by_id(args.full_after)
    full_sheet = load_workbook(args.full_before, read_only=True, data_only=True)["Worksheet"]
    full_headers = {cell.value: i for i, cell in enumerate(full_sheet[1])}
    category_idx = full_headers["Kategorie produktów"]
    workbook = load_workbook(args.fresh_sample)
    if workbook["_alkan"].sheet_state != "hidden":
        raise ValueError("Brakuje ukrytych odciskow eksportu")
    sheet = workbook["Worksheet"]
    headers = {cell.value: cell.column for cell in sheet[1]}
    report_rows = []
    for row_idx in range(2, sheet.max_row + 1):
        product_id = int(sheet.cell(row_idx, headers["id"]).value)
        if product_id not in before or product_id not in after:
            raise ValueError(f"Nie ma produktu w pelnej poprawce: {product_id}")
        prior = [p.strip() for p in str(before[product_id][category_idx] or "").split("|") if p.strip()]
        desired = [p.strip() for p in str(after[product_id][category_idx] or "").split("|") if p.strip()]
        prior_keys = {key(p) for p in prior}
        additions = [p for p in desired if key(p) not in prior_keys]
        cell = sheet.cell(row_idx, headers["Kategorie produktów"])
        fresh = [p.strip() for p in str(cell.value or "").split("|") if p.strip()]
        fresh_keys = {key(p) for p in fresh}
        to_add = [p for p in additions if key(p) not in fresh_keys]
        if not to_add:
            raise ValueError(f"Produkt nie ma nowych kategorii do probki: {product_id}")
        cell.value = "|".join(fresh + to_add)
        report_rows.append((product_id, sheet.cell(row_idx, headers["SKU"]).value, sheet.cell(row_idx, headers["Title"]).value, "|".join(fresh), "|".join(to_add), cell.value))
    if len(report_rows) != args.expected_count:
        raise ValueError(f"Probka ma {len(report_rows)} produktow zamiast {args.expected_count}")
    args.output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(args.output)
    report = Workbook()
    tab = report.active
    tab.title = f"Próbka {args.expected_count} produktów"
    tab.append(("ID", "SKU", "Tytuł", "Kategorie przed", "Dodane kategorie", "Kategorie po"))
    for row in report_rows:
        tab.append(row)
    tab.freeze_panes = "A2"
    tab.auto_filter.ref = tab.dimensions
    for cell in tab[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
    for col, width in {"A": 12, "B": 25, "C": 78, "D": 105, "E": 90, "F": 125}.items():
        tab.column_dimensions[col].width = width
    args.report.parent.mkdir(parents=True, exist_ok=True)
    report.save(args.report)
    print(f"Probka: {len(report_rows)} produktow; wynik: {args.output}; raport: {args.report}")


if __name__ == "__main__":
    main()
