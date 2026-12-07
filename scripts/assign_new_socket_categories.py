"""Prepare a review workbook for the proposed Gniazdka i laczniki tree.

The production export and the supplied tree are read only. The output is a
mapping proposal, not a Woo import file.
"""

from __future__ import annotations

import argparse
import re
import unicodedata
from collections import Counter
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def norm(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value or "").casefold())
    text = "".join(c for c in text if not unicodedata.combining(c))
    return text.translate(str.maketrans({"ł": "l", "đ": "d", "ß": "ss"})).strip()


def words(value: object) -> set[str]:
    return set(re.findall(r"[a-z0-9]+", norm(value)))


def parts(value: object) -> list[str]:
    return [norm(part) for part in str(value or "").split("|") if part.strip()]


def read_tree(path: Path) -> tuple[str, dict[str, set[str]]]:
    sheet = load_workbook(path, read_only=False, data_only=True).worksheets[0]
    root = ""
    branch = ""
    tree: dict[str, set[str]] = {}
    for row in sheet.iter_rows(min_row=2, max_col=3, values_only=True):
        if row[0]:
            root = str(row[0]).strip()
        if row[1]:
            branch = str(row[1]).strip()
            tree.setdefault(branch, set())
        if row[2]:
            tree[branch].add(str(row[2]).strip())
    if not root or "Przyciski" not in tree or "Łączniki i wyłączniki" not in tree:
        raise ValueError("Nie rozpoznano drzewa kategorii z pierwszego arkusza")
    return root, tree


def classify(row: dict[str, object], root: str, tree: dict[str, set[str]]) -> dict[str, object]:
    title = str(row.get("Title") or "")
    title_n = norm(title)
    typ_raw = str(row.get("Atrybut Produktu: Typ Produktu") or "")
    pod_raw = str(row.get("Atrybut Produktu: Podtyp Produktu") or "")
    typ = parts(typ_raw)
    pod = parts(pod_raw)
    producer = str(row.get("Atrybut Produktu: Producent") or "")
    color = str(row.get("Atrybut Produktu: Kolor") or "")
    mount = norm(row.get("Atrybut Produktu: Sposób Montażu"))
    ip = norm(row.get("Atrybut Produktu: Stopień Ochrony") or row.get("Atrybut Produktu: Stopień Ochrony [IP]"))
    socket_kind = norm(row.get("Atrybut Produktu: Rodzaj Gniazda"))
    switch_kind = norm(row.get("Atrybut Produktu: Rodzaj łącznika"))
    material = norm(row.get("Atrybut Produktu: Materiał"))
    count = norm(row.get("Atrybut Produktu: Krotność"))
    flap = norm(row.get("Atrybut Produktu: Klapka"))
    evidence: list[str] = []
    flags: list[str] = []
    groups: list[str] = []

    def group(name: str, evidence_text: str) -> None:
        if name not in groups:
            groups.append(name)
            evidence.append(evidence_text)

    joined_type = "|".join(typ)
    joined_pod = "|".join(pod)
    if "gniazda" in typ or "gniazdo" in joined_type:
        group("Gniazda elektryczne", "Typ Produktu")
    if "ramki" in typ or joined_type.startswith("ramka"):
        group("Ramki", "Typ Produktu")
    if "klawisze i pokrywy" in typ:
        group("Akcesoria do osprzętu", "Typ Produktu")
    if "puszki podlogowe" in typ:
        group("Puszki podłogowe i kasety", "Typ Produktu")
    if "sterowniki i automatyka" in typ or joined_type == "sciemniacz":
        group("Ściemniacze i sterowniki", "Typ Produktu")
    if "przyciski" in typ or "przycisk" in joined_type or any(x in joined_type for x in ("dzwonek", "swiatlo", "zwierny")):
        group("Przyciski", "Typ Produktu")
    if "laczniki" in typ or ("lacznik" in joined_type and not any(x in joined_type for x in ("dzwonek", "swiatlo", "zwierny"))):
        group("Łączniki i wyłączniki", "Typ Produktu")
    if "laczniki" in typ and "przyciski" in typ and typ.index("laczniki") < typ.index("przyciski"):
        groups.remove("Łączniki i wyłączniki")
        groups.insert(groups.index("Przyciski"), "Łączniki i wyłączniki")
    if "Łączniki i wyłączniki" in groups and "laczniki" not in typ and title_n.startswith("przycisk"):
        groups.remove("Łączniki i wyłączniki")
        group("Przyciski", "tytuł + starszy Typ Produktu")
        flags.append("Starszy Typ Produktu nazywa przycisk łącznikiem")

    if not groups or groups == ["Akcesoria do osprzętu"] and "inne" in typ:
        if any(x in joined_pod for x in ("puszki natynkowe", "pokrywy do gniazd", "zaslepki")):
            group("Akcesoria do osprzętu", "Podtyp Produktu")
        elif re.match(r"^(inteligentne )?gniazdko\b", title_n):
            group("Gniazda elektryczne", "tytuł")
        elif re.match(r"^(klawisz|klawisze|pokrywa|obudowa|plytka|zaslepka|puszka natynkowa|puszka [1-5][- ]?krotna|przylacz|przylacze|wyjscie kablowe|adapter|zestaw|pierscien|przeslon|modul|zespol podswietlenia|uszczelka|wkladka|szyld|wieszak|podstawka|glosnik|dzwonek elektroniczny|odbiornik bluetooth|zloze|zlacze|uklad|rozszerzenie)\b", title_n):
            group("Akcesoria do osprzętu", "tytuł")
        elif "gniazdo" in title_n and not any(x in title_n for x in ("pokrywa", "obudowa", "plytka", "ramka")):
            group("Gniazda elektryczne", "tytuł")
        elif re.search(r"\blacznik\b|\bwylacznik\b", title_n):
            if any(x in title_n for x in ("zwierny", "dzwonek", "przycisk")):
                group("Przyciski", "tytuł")
            else:
                group("Łączniki i wyłączniki", "tytuł")
        elif "przycisk" in title_n:
            group("Przyciski", "tytuł")
        elif title_n.startswith("ramka"):
            group("Ramki", "tytuł")
        elif any(x in title_n for x in ("sciemniacz", "sterownik", "termostat", "regulator temperatury", "czujnik ruchu")):
            group("Ściemniacze i sterowniki", "tytuł")
        elif any(x in title_n for x in ("puszka podlogowa", "kaseta do wylewki")):
            group("Puszki podłogowe i kasety", "tytuł")
        else:
            group("Akcesoria do osprzętu", "Podtyp Produktu / tytuł")
            flags.append("Brak jednoznacznego typu funkcjonalnego")

    if groups == ["Puszki podłogowe i kasety"] and title_n.startswith("gniazdo wtyczkowe"):
        group("Gniazda elektryczne", "tytuł + Podtyp Produktu: Wyposażenie")
    if len(groups) > 1:
        flags.append("Produkt pasuje do więcej niż jednej gałęzi funkcjonalnej")

    if "inne" in typ and "Sygnalizatory i oprawy LED" in pod_raw:
        flags.append("Sygnalizatory i oprawy LED nie mają własnej gałęzi w drzewie")

    paths: list[str] = []
    main_paths: list[str] = []
    primary_path = ""

    def add(branch: str, leaf: str | None = None, *, main: bool = True) -> None:
        nonlocal primary_path
        if branch not in tree or (leaf and leaf not in tree[branch]):
            raise ValueError(f"Ścieżka nie występuje w drzewie: {branch} > {leaf}")
        path_parts = [root, branch] + ([leaf] if leaf else [])
        path = " > ".join(path_parts)
        if main and not primary_path:
            primary_path = path
        for depth in range(1, len(path_parts) + 1):
            ancestor = " > ".join(path_parts[:depth])
            if ancestor not in paths:
                paths.append(ancestor)
            if main and ancestor not in main_paths:
                main_paths.append(ancestor)

    def leaves(branch: str, candidates: list[tuple[str, bool]]) -> None:
        found = [leaf for leaf, condition in candidates if condition]
        if found:
            # A classified subtype decides the primary leaf. Other attributes
            # and the title can add useful secondary paths, never replace it.
            aliases = {
                "Antenowe RTV-SAT": ("antenowe",), "Komputerowe RJ45": ("komputerowe",),
                "Telefoniczne": ("telefoniczne",), "Głośnikowe": ("glosnikowe",),
                "HDMI": ("hdmi",), "Ekwipotencjalne": ("ekwipotencjalne",),
                "Z ładowarką USB": ("usb",), "Schodowe": ("schodowe",),
                "Krzyżowe": ("krzyzowe",), "Świecznikowe": ("swiecznikowe",),
                "Pojedyncze": ("pojedyncze",), "Podwójne": ("podwojne",),
                "Potrójne": ("potrojne",), "Żaluzjowe i roletowe": ("zaluzjowe", "przycisk zaluzjowy"),
                "Zwierne": ("zwierne",), "Dzwonkowe": ("dzwonek",),
                "Do światła": ("swiatlo",), "Ściemniacze": ("sciemniacze",),
                "Sterowniki roletowe": ("sterowniki zaluzjowe",),
                "Sterowniki oświetlenia": ("sterowniki oswietleniowe",),
                "Termostaty": ("regulatory temperatury i termostaty",),
            }
            def subtype_order(leaf: str) -> int:
                return min((i for i, p in enumerate(pod) if p in aliases.get(leaf, ())), default=999)

            preferred = {leaf for leaf in found if subtype_order(leaf) != 999}
            found.sort(key=subtype_order)
            if preferred and "Podtyp Produktu" not in evidence:
                evidence.append("Podtyp Produktu")
            for leaf in found:
                add(branch, leaf)
        else:
            add(branch)
            if tree[branch]:
                flags.append(f"Bez pewnej podkategorii: {branch}")

    for g in groups:
        title_hint = title_n if len(groups) == 1 or (g == "Gniazda elektryczne" and "Puszki podłogowe i kasety" in groups) else ""
        if g == "Gniazda elektryczne":
            type_hint = joined_type if len(groups) == 1 else "|".join(t for t in typ if "gniazdo" in t)
            text = " ".join([type_hint, joined_pod, socket_kind, title_hint])
            count_words = [("Pojedyncze", "pojedyncz"), ("Podwójne", "podwojn"),
                           ("Potrójne", "potrojn"), ("Poczwórne", "poczworn")]
            sources = [joined_pod, socket_kind, title_hint, type_hint]
            count_hints = [next((label for label, stem in count_words if stem in value), None) for value in sources]
            socket_count = next((hint for hint in count_hints if hint), None)
            if not socket_count and title_hint.startswith("gniazdo"):
                counted = re.search(r"\b([1-4])[- ]?krotn", title_hint)
                if counted:
                    socket_count = dict(zip("1234", (label for label, _ in count_words)))[counted.group(1)]
            if len({hint for hint in count_hints if hint}) > 1:
                flags.append("Sprzeczna krotność gniazda w atrybutach lub tytule")
            variants = [
                ("Komputerowe RJ45", "komputerowe" in joined_pod or "rj45" in title_hint),
                ("Antenowe RTV-SAT", "antenowe" in joined_pod or "rtv" in title_hint or "sat" in title_hint or bool(re.search(r"\btv[- /]", title_hint))),
                ("Telefoniczne", "telefoniczne" in joined_pod or "rj11" in title_hint or "rj12" in title_hint),
                ("Głośnikowe", "glosnikowe" in joined_pod or "glosnik" in title_hint),
                ("HDMI", "hdmi" in joined_pod or "hdmi" in title_hint),
                ("Ekwipotencjalne", "ekwipotencjalne" in joined_pod or "ekwipotencjal" in title_hint),
                ("Z ładowarką USB", ("usb" in joined_pod or "usb" in title_hint) and ("ladow" in title_hint or bool(row.get("Atrybut Produktu: Moc ładowania")))),
                ("Pojedyncze", socket_count == "Pojedyncze"),
                ("Podwójne", socket_count == "Podwójne"),
                ("Potrójne", socket_count == "Potrójne"),
                ("Poczwórne", socket_count == "Poczwórne"),
                ("Hermetyczne", "hermetycz" in title_hint or bool(re.search(r"\bip\s?([4-9][4-9])\b", ip + " " + title_hint))),
                ("Z klapką", flap not in ("", "brak", "nie", "0") or (not flap and "klapk" in title_hint)),
                ("Zewnętrzne i ogrodowe", "ogrodow" in title_hint or "zewnetrzn" in title_hint),
                ("Meblowe i blatowe", "meblow" in title_hint or "blatow" in title_hint),
                ("Podtynkowe", mount == "podtynkowy"),
                ("Natynkowe", mount == "natynkowy" or "natynkow" in title_hint),
            ]
            leaves(g, variants)
            if "swiatlowodowe" in joined_pod:
                flags.append("Gniazdo światłowodowe nie ma własnej podkategorii")
        elif g == "Łączniki i wyłączniki":
            type_hint = joined_type if len(groups) == 1 else "|".join(t for t in typ if "lacznik" in t or "wylacznik" in t)
            text = " ".join([type_hint, joined_pod, switch_kind, title_hint])
            subtype_count = next((label for label in ("Pojedyncze", "Podwójne", "Potrójne") if norm(label) in pod), None)
            title_count = next((label for label in ("Pojedyncze", "Podwójne", "Potrójne") if norm(label)[:-1] in title_hint), None)
            if subtype_count and title_count and subtype_count != title_count:
                flags.append("Podtyp łącznika i tytuł podają różną krotność")
            leaves(g, [
                ("Schodowe", "schodow" in text), ("Krzyżowe", "krzyzow" in text),
                ("Świecznikowe", "swiecznik" in text), ("Pojedyncze", "pojedyncz" in text and subtype_count in (None, "Pojedyncze")),
                ("Podwójne", "podwojn" in text and subtype_count in (None, "Podwójne")), ("Potrójne", "potrojn" in text and subtype_count in (None, "Potrójne")),
                ("Żaluzjowe i roletowe", "zaluzj" in text or "roletow" in text),
                ("Hermetyczne", "hermetycz" in text or bool(re.search(r"\bip\s?([4-9][4-9])\b", ip))),
                ("Dwubiegunowe", "dwubiegun" in text), ("Hotelowe", "hotelow" in text),
                ("Podtynkowe", mount == "podtynkowy"), ("Natynkowe", mount == "natynkowy" or "natynkow" in title_hint),
            ])
        elif g == "Przyciski":
            type_hint = joined_type if len(groups) == 1 else "|".join(t for t in typ if "przycisk" in t or "zwierny" in t)
            text = " ".join([type_hint, joined_pod, switch_kind, title_hint])
            leaves(g, [
                ("Dzwonkowe", "dzwonek" in text or "dzwonkow" in text),
                ("Do światła", "swiatlo" in text or "swiatla" in text),
                ("Żaluzjowe i roletowe", "zaluzj" in text or "roletow" in text),
                ("Zwierne", "zwiern" in text),
            ])
        elif g == "Ramki":
            text = " ".join([count, joined_type, title_n.split(" do ")[0]])
            leaves(g, [
                ("Pojedyncze", "1x" in text or "1- krotna" in text or "pojedyncz" in text),
                ("Podwójne", "2x" in text or "2- krotna" in text or "podwojn" in text),
                ("Potrójne", "3x" in text or "3- krotna" in text or "potrojn" in text),
                ("Poczwórne", "4x" in text or "4- krotna" in text or "poczworn" in text),
                ("Pięciokrotne", "5x" in text or "5- krotna" in text or "pieciokrotn" in text),
                ("Szklane", "szklo" in material or "szklan" in title_n),
                ("Drewniane", "drewno" in material or "drewnian" in title_n),
                ("Metalowe", "metal" in material or "metalow" in title_n),
            ])
        elif g == "Ściemniacze i sterowniki":
            text = " ".join([joined_type, joined_pod, title_n])
            leaves(g, [
                ("Ściemniacze", "sciemniacz" in text),
                ("Sterowniki roletowe", "zaluzj" in text or "roletow" in text),
                ("Sterowniki oświetlenia", "oswietlen" in text or "czujnik ruchu" in text),
                ("Termostaty", "termostat" in text or "regulator temperatury" in text),
            ])
        elif g == "Akcesoria do osprzętu":
            if "zaslepk" in joined_pod or title_n.startswith("zaslepka"):
                add(g, "Zaśplepki")  # Exact spelling in the supplied tree.
            elif "puszki natynkowe" in joined_pod or title_n.startswith("puszka natynkow") or re.match(r"^puszka\s+[1-5][ -]?krotn", title_n):
                add(g, "Puszki natynkowe do osprzętu")
            elif any(x in joined_pod for x in ("klawisz", "pokryw")) or title_n.startswith(("klawisz", "pokrywa", "obudowa gniazda", "plytka czolowa")):
                add(g, "Klawisze i pokrywy")
            else:
                add(g, "Pozostałe")
        else:
            add(g)

    # The tree also has navigation branches. They supplement the functional path.
    maker = norm(producer)
    maker_leaf = {
        "kontakt simon": "Kontakt Simon", "ospel": "Ospel", "hager": "Hager / Berker",
        "berker": "Hager / Berker", "karlik": "Karlik", "kos": "Kos",
        "elektro-plast nasielsk": "Elektro-Plast Nasielsk",
    }.get(maker)
    if maker_leaf:
        add("Serie i producenci", maker_leaf, main=False)
    # Colour collections cover every product family, including frames, controls
    # and accessories. A product can have more than one shop colour term.
    for col in parts(color):
        col_leaf = {
            "bialy": "Gniazdka i łączniki białe", "biala": "Gniazdka i łączniki białe",
            "biale": "Gniazdka i łączniki białe", "czarny": "Gniazdka i łączniki czarne",
            "czarna": "Gniazdka i łączniki czarne", "czarne": "Gniazdka i łączniki czarne",
            "kaszmir": "Gniazdka i łączniki kaszmirowe", "kaszmirowy": "Gniazdka i łączniki kaszmirowe",
        }.get(col)
        if col_leaf:
            add("Kolekcje kolorystyczne", col_leaf, main=False)

    status = "DO_SPRAWDZENIA" if any("Brak jednoznacznego" in x for x in flags) else "WARNING" if flags or "tytuł" in " ".join(evidence) else "OK"
    confidence = "niska" if status == "DO_SPRAWDZENIA" else "średnia" if status == "WARNING" else "wysoka"
    return {
        "primary": primary_path or root,
        "paths": "|".join(paths),
        "functional": "|".join(main_paths),
        "status": status,
        "confidence": confidence,
        "source": "; ".join(dict.fromkeys(evidence)),
        "notes": "; ".join(dict.fromkeys(flags)),
    }


def format_sheet(sheet, widths: dict[int, int]) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.row_dimensions[1].height = 30
    for col, width in widths.items():
        sheet.column_dimensions[get_column_letter(col)].width = width


def build(source: Path, tree_path: Path, output: Path) -> None:
    root, tree = read_tree(tree_path)
    source_book = load_workbook(source, read_only=True, data_only=True)
    source_sheet = source_book["Worksheet"]
    rows = source_sheet.iter_rows(values_only=True)
    headers = list(next(rows))
    result = Workbook()
    mapping = result.active
    mapping.title = "Przyporządkowanie"
    columns = [
        "ID", "SKU", "Tytuł", "Obecne kategorie", "Typ produktu", "Podtyp produktu",
        "Rodzaj łącznika", "Rodzaj gniazda", "Krotność", "Materiał", "Sposób montażu",
        "Kolor", "Producent", "Nowa kategoria główna", "Nowa podkategoria 1",
        "Nowa podkategoria 2", "Podstawowa ścieżka", "Wszystkie ścieżki funkcjonalne",
        "Wszystkie nowe ścieżki", "status", "confidence", "source", "Uwagi",
    ]
    mapping.append(columns)
    raw = result.create_sheet("Atrybuty źródłowe")
    raw.append(headers)
    review = result.create_sheet("Do sprawdzenia")
    review.append(columns)
    counts = Counter()
    path_counts = Counter()
    for values in rows:
        row = dict(zip(headers, values))
        assigned = classify(row, root, tree)
        primary_parts = assigned["primary"].split(" > ")
        selected = [
            row.get("id"), row.get("SKU"), row.get("Title"), row.get("Kategorie produktów"),
            row.get("Atrybut Produktu: Typ Produktu"), row.get("Atrybut Produktu: Podtyp Produktu"),
            row.get("Atrybut Produktu: Rodzaj łącznika"), row.get("Atrybut Produktu: Rodzaj Gniazda"),
            row.get("Atrybut Produktu: Krotność"), row.get("Atrybut Produktu: Materiał"),
            row.get("Atrybut Produktu: Sposób Montażu"), row.get("Atrybut Produktu: Kolor"),
            row.get("Atrybut Produktu: Producent"), primary_parts[0],
            primary_parts[1] if len(primary_parts) > 1 else "",
            primary_parts[2] if len(primary_parts) > 2 else "", assigned["primary"],
            assigned["functional"], assigned["paths"], assigned["status"],
            assigned["confidence"], assigned["source"], assigned["notes"],
        ]
        mapping.append(selected)
        raw.append(values)
        if assigned["status"] != "OK":
            review.append(selected)
        counts[assigned["status"]] += 1
        for path in assigned["paths"].split("|"):
            path_counts[path] += 1

    summary = result.create_sheet("Podsumowanie", 0)
    for values in [
        ("Źródło produktów", source.name), ("Źródło drzewa", tree_path.name),
        ("Liczba produktów", sum(counts.values())), ("OK", counts["OK"]),
        ("WARNING", counts["WARNING"]), ("DO_SPRAWDZENIA", counts["DO_SPRAWDZENIA"]),
        ("Uwaga", "Propozycja do przeglądu; nie jest plikiem do bezpośredniego importu Woo."),
        ("Uwaga", "W pierwszym arkuszu drzewa jest literówka: Zaśplepki. Zachowano pisownię źródła."),
        ("Zasada", "Typ i podtyp produktu mają pierwszeństwo; tytuł i inne atrybuty doprecyzowują ścieżki."),
        ("Zasada", "Ścieżki producenta i koloru są dodatkowymi kategoriami, gdy atrybut daje jednoznaczną wartość."),
        ("Zasada", "Każda ścieżka zawiera także wszystkie kategorie nadrzędne; liczby poniżej uwzględniają produkty z podkategorii."),
        ("Ścieżka kategorii", "Liczba przypisanych produktów"),
    ]:
        summary.append(values)
    for path, number in path_counts.most_common():
        summary.append((path, number))
    summary.column_dimensions["A"].width = 95
    summary.column_dimensions["B"].width = 95
    summary["A1"].font = Font(name="Arial", bold=True)
    for sheet in (mapping, review):
        format_sheet(sheet, {1: 12, 2: 25, 3: 75, 4: 55, 5: 24, 6: 28, 14: 26, 15: 30, 16: 30, 17: 65, 18: 90, 19: 110, 20: 20, 21: 16, 22: 45, 23: 75})
    format_sheet(raw, {1: 12, 2: 70, 5: 25, 9: 65})
    output.parent.mkdir(parents=True, exist_ok=True)
    result.save(output)
    print(f"Produkty: {sum(counts.values())}; statusy: {dict(counts)}; plik: {output}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--tree", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    build(args.source, args.tree, args.output)
