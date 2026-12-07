"""Copy a Woo pull workbook and replace only its product categories."""

from __future__ import annotations

import argparse
import csv
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook


def key(path: str) -> str:
    return ">".join(part.strip().casefold() for part in path.split(">"))


def shop_paths(snapshot: Path) -> dict[str, str]:
    with snapshot.open(encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader((line for line in handle if not line.startswith("#")), delimiter="\t"))
    by_id = {int(row["term_id"]): row for row in rows}
    result: dict[str, str] = {}
    for row in rows:
        names = [row["name"]]
        parent = int(row["parent_id"])
        seen = {int(row["term_id"])}
        while parent:
            if parent in seen or parent not in by_id:
                raise ValueError(f"Nieprawidlowa hierarchia kategorii: {row['term_id']}")
            seen.add(parent)
            ancestor = by_id[parent]
            names.append(ancestor["name"])
            parent = int(ancestor["parent_id"])
        path = ">".join(reversed(names))
        result[key(path)] = path
    return result


def deepest(paths: list[str]) -> list[str]:
    result: list[str] = []
    for path in paths:
        if not any(other != path and other.startswith(path + ">") for other in paths):
            if path not in result:
                result.append(path)
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--mapping", type=Path, required=True)
    parser.add_argument("--snapshot", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--fallback-missing-leaves", action="store_true", help="Use an existing parent if a new leaf category has not been created")
    parser.add_argument("--planned-producer-tree", action="store_true", help="Validate producer paths against the planned move of existing categories")
    args = parser.parse_args()
    if args.output.resolve() in {args.source.resolve(), args.mapping.resolve()}:
        raise ValueError("Nie wolno nadpisac pliku wejsciowego")

    catalog = shop_paths(args.snapshot)
    mapping_book = load_workbook(args.mapping, read_only=True, data_only=True)
    if args.planned_producer_tree:
        plan = mapping_book["Plan kategorii producentów"]
        current_paths = list(catalog.values())
        for row in plan.iter_rows(min_row=2, values_only=True):
            old_name, new_name = row[1], row[2]
            if new_name == "bez zmiany":
                continue
            old_prefix = f"Gniazdka i Łączniki>{old_name}"
            new_prefix = f"Gniazdka i Łączniki>Serie i producenci>{new_name}"
            found = False
            for path in current_paths:
                if path == old_prefix or path.startswith(old_prefix + ">"):
                    target = new_prefix + path[len(old_prefix):]
                    catalog[key(target)] = target
                    found = True
            if not found:
                raise ValueError(f"Nie ma istniejacej kategorii producenta: {old_name}")
        # The supplied tree calls this category "Ściemniacze". The shop
        # currently calls the same child "Ściemniacze LED", although the
        # proposed assignments also include non-LED dimmers.
        current_dimmer = "Gniazdka i Łączniki>Ściemniacze i sterowniki>Ściemniacze LED"
        intended_dimmer = "Gniazdka i Łączniki>Ściemniacze i sterowniki>Ściemniacze"
        if key(current_dimmer) in catalog and key(intended_dimmer) not in catalog:
            catalog[key(intended_dimmer)] = intended_dimmer
    mapping_sheet = mapping_book["Przyporządkowanie"]
    mapping_headers = {cell.value: i for i, cell in enumerate(mapping_sheet[1])}
    mapped: dict[int, str] = {}
    missing = Counter()
    for row in mapping_sheet.iter_rows(min_row=2, values_only=True):
        product_id = int(row[mapping_headers["ID"]])
        raw_paths = [path.strip() for path in str(row[mapping_headers["Wszystkie nowe ścieżki"]] or "").split("|") if path.strip()]
        canonical = []
        for path in raw_paths:
            match = catalog.get(key(path))
            if match is None and args.fallback_missing_leaves:
                parent_path = path.rsplit(">", 1)[0].strip() if ">" in path else ""
                if key(parent_path) == key("Gniazdka i Łączniki>Serie i producenci"):
                    match = catalog.get(key(parent_path))
            if match is None:
                missing[path] += 1
            else:
                canonical.append(match)
        if product_id in mapped:
            raise ValueError(f"Powtorzony ID w przypisaniach: {product_id}")
        mapped[product_id] = "|".join(deepest(canonical))
    if missing:
        raise ValueError(f"Sciezek nie ma w strukturze sklepu: {missing.most_common(30)}")

    workbook = load_workbook(args.source)
    if "_alkan" not in workbook or workbook["_alkan"].sheet_state != "hidden":
        raise ValueError("Brakuje ukrytego arkusza odciskow _alkan")
    sheet = workbook["Worksheet"]
    headers = {cell.value: cell.column for cell in sheet[1]}
    id_col = headers["id"]
    category_col = headers["Kategorie produktów"]
    source_ids: set[int] = set()
    changed = 0
    category_counts = Counter()
    for row_idx in range(2, sheet.max_row + 1):
        product_id = int(sheet.cell(row_idx, id_col).value)
        if product_id in source_ids or product_id not in mapped:
            raise ValueError(f"Nieznany albo powtorzony ID eksportu: {product_id}")
        source_ids.add(product_id)
        original = str(sheet.cell(row_idx, category_col).value or "")
        outside = []
        for path in original.split("|"):
            path = path.strip()
            if path and key(path).split(">", 1)[0] != key("Gniazdka i Łączniki"):
                canonical = catalog.get(key(path))
                if canonical is None:
                    raise ValueError(f"Kategorii poza przebudowa nie ma w sklepie: {path}")
                outside.append(canonical)
        proposal = [path for path in mapped[product_id].split("|") if path]
        final_paths = deepest(proposal + outside)
        if not final_paths:
            raise ValueError(f"Produkt bez kategorii: {product_id}")
        value = "|".join(final_paths)
        if value != original:
            changed += 1
            sheet.cell(row_idx, category_col).value = value
        category_counts.update(final_paths)
    if source_ids != set(mapped):
        raise ValueError(f"Brakuje {len(set(mapped) - source_ids)} produktow z przypisan")
    args.output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(args.output)
    print(f"Produkty: {len(source_ids)}; zmienione komorki kategorii: {changed}; sciezki: {len(category_counts)}")
    if args.fallback_missing_leaves:
        print("Brakujace liscie producentow zastapiono istniejaca kategoria Serie i producenci")
    if args.planned_producer_tree:
        print("Sciezki producentow wymagaja uprzedniego przeniesienia istniejacych kategorii w sklepie")
        if key("Gniazdka i Łączniki>Ściemniacze i sterowniki>Ściemniacze") not in shop_paths(args.snapshot):
            print("Sciezka Sciemniacze wymaga tez uzgodnienia z obecna kategoria Sciemniacze LED")
    print(f"Wynik: {args.output}")


if __name__ == "__main__":
    main()
