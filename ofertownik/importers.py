from __future__ import annotations

import csv
import os
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

from .defaults import corrosion_price, display_complexity, rates_for_complexity
from .models import ImportResult, OfferItem, PricingSettings


NUMBER_RE = re.compile(r"[-+]?\d+(?:[\s\u00a0]\d{3})*(?:[,.]\d+)?|[-+]?\d+(?:[,.]\d+)?")


@dataclass
class ColumnMap:
    group: int | None = None
    part: int | None = None
    quantity: int | None = None
    description: int | None = None
    profile: int | None = None
    material: int | None = None
    length: int | None = None
    unit_weight: int | None = None
    total_weight: int | None = None
    comment: int | None = None


def import_file(path: str | os.PathLike[str], settings: PricingSettings | None = None) -> ImportResult:
    settings = settings or PricingSettings()
    path_obj = Path(path)
    ext = path_obj.suffix.lower()
    if ext in {".xlsx", ".xlsm", ".xltx"}:
        return _import_xlsx(path_obj, settings)
    if ext in {".csv", ".txt", ".tsv"}:
        return _import_delimited(path_obj, settings)
    if ext == ".pdf":
        return _import_pdf(path_obj, settings)
    if ext == ".xls":
        return ImportResult(
            [],
            path_obj.name,
            [
                "Plik .xls jest w starym formacie BIFF. Zapisz go w Excelu jako .xlsx albo doinstaluj parser xlrd.",
            ],
        )
    return ImportResult([], path_obj.name, [f"Nieobslugiwany format pliku: {ext}"])


def _import_xlsx(path: Path, settings: PricingSettings) -> ImportResult:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        return ImportResult([], path.name, [f"Brak biblioteki openpyxl: {exc}"])

    warnings: list[str] = []
    workbook = load_workbook(path, read_only=True, data_only=True)
    best: tuple[int, str, int, list[list[Any]]] | None = None

    for worksheet in workbook.worksheets:
        rows = list(
            worksheet.iter_rows(
                min_row=1,
                max_row=min(worksheet.max_row or 1, 90),
                values_only=True,
            )
        )
        for index, row in enumerate(rows):
            score = _score_header_row(row)
            if score >= 4 and (best is None or score > best[0]):
                header_rows = [list(row)]
                if index + 1 < len(rows) and _looks_like_subheader(rows[index + 1]):
                    header_rows.append(list(rows[index + 1]))
                best = (score, worksheet.title, index + 1, header_rows)

    if best is None:
        return ImportResult([], path.name, ["Nie znaleziono w arkuszu wiersza naglowka listy materialowej."])

    _, sheet_name, header_row, header_rows = best
    worksheet = workbook[sheet_name]
    headers = _combined_headers(header_rows)
    columns = _map_columns(headers)
    if columns.quantity is None or columns.total_weight is None and columns.unit_weight is None:
        return ImportResult([], path.name, [f"Znaleziono naglowek w arkuszu '{sheet_name}', ale nie wykryto ilosci lub masy."])

    start_row = header_row + len(header_rows)
    rows = worksheet.iter_rows(min_row=start_row, values_only=True)
    items = _rows_to_items(rows, columns, headers, path.name, sheet_name, settings)
    if not items:
        warnings.append(f"Arkusz '{sheet_name}' nie zawieral rozpoznanych pozycji z masa.")
    return ImportResult(items, path.name, warnings)


def _import_delimited(path: Path, settings: PricingSettings) -> ImportResult:
    text = path.read_text(encoding="utf-8-sig", errors="replace")
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel_tab if path.suffix.lower() == ".tsv" else csv.excel
    rows = list(csv.reader(text.splitlines(), dialect))
    if not rows:
        return ImportResult([], path.name, ["Plik jest pusty."])

    best_index = max(range(min(len(rows), 50)), key=lambda idx: _score_header_row(rows[idx]))
    if _score_header_row(rows[best_index]) < 4:
        return ImportResult([], path.name, ["Nie znaleziono naglowka listy w pliku tekstowym."])
    headers = _combined_headers([rows[best_index]])
    columns = _map_columns(headers)
    items = _rows_to_items(rows[best_index + 1 :], columns, headers, path.name, "CSV", settings)
    return ImportResult(items, path.name, [])


def _import_pdf(path: Path, settings: PricingSettings) -> ImportResult:
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        return ImportResult([], path.name, [f"Brak biblioteki pypdf: {exc}"])

    reader = PdfReader(str(path))
    items: list[OfferItem] = []
    warnings: list[str] = []
    for page_index, page in enumerate(reader.pages, start=1):
        text = page.extract_text() or ""
        totals = [parse_number(match) for match in re.findall(r"RAZEM\s+([0-9\s.,]+)", text, flags=re.IGNORECASE)]
        totals = [value for value in totals if value and value > 0]
        if totals:
            weight = max(totals)
            item = OfferItem(
                group=f"PDF str. {page_index}",
                description=f"Pozycja zbiorcza z PDF - {path.stem}",
                profile_material="wg PDF",
                quantity=1.0,
                unit_weight_kg=weight,
                total_weight_kg=weight,
                source=f"{path.name}, strona {page_index}",
            )
            _apply_import_defaults(item, settings)
            items.append(item)
    if not items:
        warnings.append("PDF zostal odczytany, ale nie znaleziono jednoznacznego pola 'RAZEM' z masa.")
    return ImportResult(items, path.name, warnings)


def _rows_to_items(
    rows: Iterable[Iterable[Any]],
    columns: ColumnMap,
    headers: list[str],
    source_name: str,
    sheet_name: str,
    settings: PricingSettings,
) -> list[OfferItem]:
    raw_items: list[tuple[OfferItem, bool, str]] = []

    for row_number, row_values in enumerate(rows, start=1):
        row = list(row_values)
        if not any(_cell_text(value) for value in row):
            continue

        quantity = parse_number(_get(row, columns.quantity)) or 1.0
        total_weight = parse_number(_get(row, columns.total_weight))
        unit_weight = parse_number(_get(row, columns.unit_weight))
        if total_weight is None and unit_weight is not None:
            total_weight = unit_weight * quantity
        if not total_weight or total_weight <= 0:
            continue

        group = _cell_text(_get(row, columns.group))
        part = _cell_text(_get(row, columns.part))
        description = _cell_text(_get(row, columns.description))
        profile = _cell_text(_get(row, columns.profile))
        material = _cell_text(_get(row, columns.material))
        comment = _cell_text(_get(row, columns.comment))
        length_m = _parse_length_m(_get(row, columns.length), _get_header(headers, columns.length))

        element_code = group or part or description or profile or f"Wiersz {row_number}"
        profile_material = _join_non_empty([profile if profile != description else "", material], " / ")
        if not description:
            description = profile or material or element_code
        if not profile_material:
            profile_material = material or profile or "wg listy"

        item = OfferItem(
            group=element_code,
            description=description,
            profile_material=profile_material,
            quantity=quantity,
            length_m=length_m,
            unit_weight_kg=unit_weight or (total_weight / quantity if quantity else total_weight),
            total_weight_kg=total_weight,
            notes=comment,
            source=f"{source_name} / {sheet_name}",
        )
        _apply_import_defaults(item, settings)

        is_assembly = _is_assembly_row(row, columns, item)
        raw_items.append((item, is_assembly, element_code))

    if not raw_items:
        return []

    assembly_items = [item for item, is_assembly, _ in raw_items if is_assembly]
    if len(assembly_items) >= max(1, len(raw_items) // 8):
        return assembly_items

    collapsed: dict[str, OfferItem] = {}
    for item, _, element_code in raw_items:
        current = collapsed.get(element_code)
        if current is None or item.total_weight_kg > current.total_weight_kg * 1.05:
            collapsed[element_code] = item
    return list(collapsed.values())


def _apply_import_defaults(item: OfferItem, settings: PricingSettings) -> None:
    text = f"{item.description} {item.profile_material}".lower()
    if any(token in text for token in ["plate", "blacha", "bl.", "bl ", "gusset", "checkered", "pomost"]):
        complexity = "Zlozona"
        item.labor_hours_per_tonne = 45.0
        item.labor_hours_per_piece = 0.08
    elif item.total_weight_kg < 15:
        complexity = "Prosta"
    else:
        complexity = "Standard"
    item.complexity = display_complexity(complexity)
    if complexity != "Zlozona":
        item.labor_hours_per_tonne, item.labor_hours_per_piece = rates_for_complexity(complexity, settings)
    item.steel_price = settings.material_price
    item.corrosion = settings.default_corrosion
    item.corrosion_price = corrosion_price(item.corrosion, settings)
    item.normalize_defaults(settings)


def _score_header_row(row: Iterable[Any]) -> int:
    normalized = " | ".join(normalize(_cell_text(value)) for value in row)
    score = 0
    score += 2 if _contains_any(normalized, ["qty", "quantity", "ilosc", "liczba", "stck"]) else 0
    score += 2 if _contains_any(normalized, ["weight", "waga", "ciezar", "gewicht", "masa"]) else 0
    score += 1 if _contains_any(normalized, ["material", "material", "werkstoff", "gatunek"]) else 0
    score += 1 if _contains_any(normalized, ["profile", "profil", "component", "description", "nazwa", "rodzaj"]) else 0
    score += 1 if _contains_any(normalized, ["position", "pozycja", "poz", "pos", "zespol", "assembly"]) else 0
    score += 1 if _contains_any(normalized, ["length", "dlugosc", "dl 1szt", "wymiary"]) else 0
    return score


def _looks_like_subheader(row: Iterable[Any]) -> bool:
    text = " | ".join(normalize(_cell_text(value)) for value in row)
    hits = sum(1 for term in ["unit", "total", "einzel", "gesamt", "kg", "mm", "szt"] if term in text)
    return hits >= 2 and not _contains_any(text, ["s235", "s355", "ipe", "hea", "plate", "blacha"])


def _combined_headers(header_rows: list[list[Any]]) -> list[str]:
    width = max((len(row) for row in header_rows), default=0)
    filled_rows: list[list[str]] = []
    for row in header_rows:
        filled: list[str] = []
        last = ""
        for index in range(width):
            value = _cell_text(row[index] if index < len(row) else "")
            if value:
                last = value
            filled.append(value or last)
        filled_rows.append(filled)

    headers: list[str] = []
    for col_index in range(width):
        parts: list[str] = []
        for row in filled_rows:
            part = row[col_index].strip()
            if part and part not in parts:
                parts.append(part)
        headers.append(" ".join(parts).strip())
    return headers


def _map_columns(headers: list[str]) -> ColumnMap:
    normalized = [normalize(header) for header in headers]
    columns = ColumnMap()

    columns.quantity = _first(normalized, ["qty", "quantity", "ilosc", "liczba", "stck"])
    columns.material = _first(normalized, ["material", "werkstoff", "gatunek"])
    columns.length = _first(normalized, ["length", "dlugosc", "dl 1szt", "wymiary"])
    columns.comment = _first(normalized, ["comment", "uwaga", "remarks"])
    columns.group = _first(normalized, ["assembly position", "zespol", "grupa", "group"])
    columns.part = _first(normalized, ["part position"])
    if columns.part is None:
        columns.part = _first_excluding(normalized, ["pozycja", "position", "poz", "pos"], {columns.group})
    if columns.group is None:
        columns.group = columns.part

    description = _first(normalized, ["part description", "description", "component", "nazwa", "rodzaj materialu", "kind of material"])
    profile = _first(normalized, ["profile", "profil"])
    columns.description = description if description is not None else profile
    columns.profile = profile if profile is not None else description

    total_candidates: list[int] = []
    unit_candidates: list[int] = []
    for index, header in enumerate(normalized):
        if _contains_any(header, ["surface", "pow", "mal"]):
            continue
        has_weight = _contains_any(header, ["weight", "waga", "ciezar", "gewicht", "masa"])
        has_total = _contains_any(header, ["total", "tot", "calk", "suma", "gesamt"])
        if has_weight and has_total:
            total_candidates.append(index)
        elif has_weight:
            unit_candidates.append(index)
        elif header.strip() in {"total", "suma"}:
            total_candidates.append(index)

    if total_candidates:
        columns.total_weight = total_candidates[-1]
    elif len(unit_candidates) > 1:
        columns.total_weight = unit_candidates[-1]
        columns.unit_weight = unit_candidates[0]
    elif unit_candidates:
        columns.unit_weight = unit_candidates[-1]

    if unit_candidates and columns.unit_weight is None:
        columns.unit_weight = unit_candidates[0]
    if columns.total_weight == columns.unit_weight and len(unit_candidates) > 1:
        columns.unit_weight = unit_candidates[0]
    return columns


def _is_assembly_row(row: list[Any], columns: ColumnMap, item: OfferItem) -> bool:
    if columns.group is not None and columns.part is not None and columns.group != columns.part:
        if _cell_text(_get(row, columns.group)):
            return True
    material = _cell_text(_get(row, columns.material))
    total = parse_number(_get(row, columns.total_weight))
    unit = parse_number(_get(row, columns.unit_weight))
    if total and not material:
        return True
    return False


def _parse_length_m(value: Any, header: str) -> float:
    parsed = parse_number(value)
    if not parsed:
        return 0.0
    normalized_header = normalize(header)
    if "mm" in normalized_header or parsed > 100:
        return parsed / 1000.0
    return parsed


def parse_number(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    match = NUMBER_RE.search(text)
    if not match:
        return None
    number = match.group(0).replace("\u00a0", " ").replace(" ", "")
    if "," in number and "." in number:
        if number.rfind(",") > number.rfind("."):
            number = number.replace(".", "").replace(",", ".")
        else:
            number = number.replace(",", "")
    else:
        number = number.replace(",", ".")
    try:
        return float(number)
    except ValueError:
        return None


def normalize(value: str) -> str:
    text = (value or "").translate(
        str.maketrans(
            {
                "ł": "l",
                "Ł": "L",
                "đ": "d",
                "Đ": "D",
                "ø": "o",
                "Ø": "O",
            }
        )
    )
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _contains_any(text: str, terms: list[str]) -> bool:
    return any(term in text for term in terms)


def _first(headers: list[str], terms: list[str]) -> int | None:
    for index, header in enumerate(headers):
        if _contains_any(header, terms):
            return index
    return None


def _first_excluding(headers: list[str], terms: list[str], excluded: set[int | None]) -> int | None:
    for index, header in enumerate(headers):
        if index in excluded:
            continue
        if _contains_any(header, terms):
            return index
    return None


def _cell_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    return re.sub(r"\s+", " ", text)


def _get(row: list[Any], index: int | None) -> Any:
    if index is None or index >= len(row):
        return None
    return row[index]


def _get_header(headers: list[str], index: int | None) -> str:
    if index is None or index >= len(headers):
        return ""
    return headers[index]


def _join_non_empty(parts: list[str], sep: str) -> str:
    return sep.join(part for part in parts if part)
