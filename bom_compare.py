from __future__ import annotations

import csv
from html.parser import HTMLParser
import io
import json
import re
from zipfile import BadZipFile
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import BinaryIO, Iterable

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


DEFAULT_LEFT = Path(r"C:\Users\XPENG_USER\Desktop\BOM核对\左前门\8325101DS1-00-03.xlsx")
DEFAULT_RIGHT = Path(r"C:\Users\XPENG_USER\Desktop\XP BOM\左前门线束\左前门线束总成\8325101DS1-00-03.xlsx")

CATEGORY_META = {
    "wire": {"label": "线材", "order": 1},
    "terminal": {"label": "端子", "order": 2},
    "connector": {"label": "插件", "order": 3},
}

WIRE_MATERIAL_ALIASES = {
    "FLALRY-B": "FLALY-B",
    "FLALR2G-B": "FLALY-B",
}


class ExcelHtmlTableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[str]]] = []
        self._table_stack = 0
        self._current_table: list[list[str]] | None = None
        self._current_row: list[str] | None = None
        self._current_cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag = tag.lower()
        if tag == "table":
            self._table_stack += 1
            if self._table_stack == 1:
                self._current_table = []
        elif tag == "tr" and self._table_stack:
            self._current_row = []
        elif tag in {"td", "th"} and self._current_row is not None:
            self._current_cell = []

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag in {"td", "th"} and self._current_cell is not None and self._current_row is not None:
            self._current_row.append(normalize_space("".join(self._current_cell)))
            self._current_cell = None
        elif tag == "tr" and self._current_row is not None and self._current_table is not None:
            if any(as_text(value) for value in self._current_row):
                self._current_table.append(self._current_row)
            self._current_row = None
        elif tag == "table" and self._table_stack:
            if self._table_stack == 1 and self._current_table:
                self.tables.append(self._current_table)
            self._table_stack -= 1
            if self._table_stack == 0:
                self._current_table = None

    def handle_data(self, data: str) -> None:
        if self._current_cell is not None:
            self._current_cell.append(data)


def as_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).replace("\xa0", " ").strip()


def as_float(value: object) -> float:
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = as_text(value).replace(",", "")
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def clean_header(value: object) -> str:
    return re.sub(r"\s+", "", as_text(value))


def normalize_space(value: str) -> str:
    return re.sub(r"\s+", " ", value.replace("（", "(").replace("）", ")")).strip()


def is_excel_html_bytes(data: bytes) -> bool:
    head = data[:4096].lstrip().lower()
    return (
        head.startswith(b"<html")
        or head.startswith(b"<table")
        or b"schemas-microsoft-com:office:excel" in head
        or b'progid" content="excel.sheet' in head
    )


def read_source_bytes(source: str | Path | BinaryIO) -> bytes:
    if isinstance(source, (str, Path)):
        return Path(source).read_bytes()

    position = None
    try:
        position = source.tell()
    except (AttributeError, OSError):
        position = None

    data = source.read()
    if position is not None:
        try:
            source.seek(position)
        except (AttributeError, OSError):
            pass
    return data


def decode_excel_html(data: bytes) -> str:
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def normalize_diameter(value: str) -> str:
    raw = value.strip()
    try:
        number = Decimal(raw)
    except InvalidOperation:
        return raw
    normalized = format(number.normalize(), "f")
    normalized = normalized.rstrip("0").rstrip(".") if "." in normalized else normalized
    if "." not in normalized and "." in raw and number >= Decimal("1"):
        normalized += ".0"
    return normalized


def normalize_unit(unit: str, *, wire_as_mm: bool = False) -> str:
    text = as_text(unit).upper()
    if text in {"EA", "EACH"}:
        return "EA"
    if text in {"MT", "M", "METER", "METRE"}:
        return "mm" if wire_as_mm else "m"
    if "PER LENGTH" in text:
        return "mm" if wire_as_mm else "Per Length"
    return as_text(unit) or "-"


def is_meter_unit(unit: str) -> bool:
    return as_text(unit).upper() in {"MT", "M", "METER", "METRE"}


def find_col(headers: list[object], candidates: Iterable[str]) -> int:
    cleaned = [clean_header(header) for header in headers]
    for candidate in candidates:
        target = clean_header(candidate)
        for index, header in enumerate(cleaned):
            if header == target:
                return index
        for index, header in enumerate(cleaned):
            if target in header:
                return index
    return -1


def category_from_internal(type_name: str) -> str | None:
    text = as_text(type_name)
    if any(word in text for word in ("电线", "铝线", "铜线", "屏蔽线", "FAKRA线")):
        return "wire"
    if "端子" in text:
        return "terminal"
    if any(word in text for word in ("护套", "插件", "连接器")):
        return "connector"
    return None


def category_from_xp(type_name: str) -> str | None:
    text = as_text(type_name).upper()
    if text == "WIRE":
        return "wire"
    if text in {"TERF", "TERM", "TERMINAL"}:
        return "terminal"
    if text in {"CNFE", "CNMA", "CONN", "CONNECTOR"}:
        return "connector"
    return None


def is_wire_diameter_token(value: str) -> bool:
    try:
        number = Decimal(value)
    except InvalidOperation:
        return False
    return Decimal("0") < number < Decimal("100")


def format_wire_diameter(value: str) -> str:
    try:
        number = Decimal(value)
    except InvalidOperation:
        return normalize_diameter(value)
    return format(number.quantize(Decimal("0.01")), "f")


def normalize_wire_material(value: str) -> str:
    material = re.sub(r"[^A-Za-z0-9\-/]", "", value).strip("-_/")
    material = material.upper()
    return WIRE_MATERIAL_ALIASES.get(material, material)


def wire_label(material: str, diameter: str) -> str:
    material = normalize_wire_material(material)
    if not material or not is_wire_diameter_token(diameter):
        return ""
    return f"{material}_{format_wire_diameter(diameter)}"


def parse_sheet1_wire_key(value: str) -> str:
    text = normalize_space(value)
    if "FL" not in text.upper():
        return ""

    token_text = text.replace("\uff08", "(").replace("\uff09", ")")
    token_text = token_text.replace("|", " ").replace("_", " ").replace("(", " ").replace(")", " ")
    token_text = re.sub(r"\s+", " ", token_text).strip()

    diameter = ""
    material = ""
    for token in token_text.split(" "):
        token = token.strip(";,/")
        if not token:
            continue
        if not diameter and is_wire_diameter_token(token):
            diameter = token
        if not material and len(token) > 3 and token.upper().startswith("FL"):
            material = token

    if not diameter:
        diameter_match = re.search(
            r"(?:^|[^A-Za-z0-9.])(?:\d+\s*[*xX]\s*)?(?P<diameter>\d+(?:\.\d+)?)(?=[^A-Za-z0-9.]|$)",
            text,
        )
        if diameter_match and is_wire_diameter_token(diameter_match.group("diameter")):
            diameter = diameter_match.group("diameter")

    if not material:
        material_match = re.search(r"(?<![A-Za-z0-9])(?P<material>FL[A-Za-z0-9\-/]+)", text, flags=re.I)
        if material_match:
            material = material_match.group("material")

    return wire_label(material, diameter)


def parse_sheet2_wire_key(value: str) -> str:
    text = normalize_space(value)
    if "FL" not in text.upper():
        return ""

    diameter = ""
    material = ""
    for token in text.split("_"):
        token = token.strip()
        if not token:
            continue
        if not diameter and is_wire_diameter_token(token):
            diameter = token
        if not material and token.upper().startswith("FL"):
            parts = token.split("-")
            last_part = parts[-1].strip() if parts else ""
            if is_wire_diameter_token(last_part):
                diameter = last_part
                material = token[: -len(last_part) - 1]
            else:
                material = token

    return wire_label(material, diameter) or parse_sheet1_wire_key(text)


def xp_wire_key_from_part_no(part_no: str) -> str:
    text = normalize_space(part_no)
    if not text:
        return ""
    if "FL" not in text.upper():
        return text
    return parse_sheet2_wire_key(text)


def parse_wire_key(*values: str, source_format: str = "auto") -> str:
    first_value = next((v for v in values if v), "")
    text = normalize_space(" ".join(dict.fromkeys(v for v in values if v)))
    if not text:
        return ""

    parsers = {
        "internal": (parse_sheet1_wire_key,),
        "xp": (parse_sheet2_wire_key,),
        "auto": (parse_sheet1_wire_key, parse_sheet2_wire_key),
    }.get(source_format, (parse_sheet1_wire_key, parse_sheet2_wire_key))
    for value in values:
        for parser in parsers:
            key = parser(value)
            if key:
                return key

    code_match = re.search(r"\b(?P<material>[A-Za-z0-9-]+)_(?P<diameter>\d+(?:\.\d+)?)(?=_|$|\s)", text)
    if code_match:
        return wire_label(code_match.group("material"), code_match.group("diameter"))

    bracket_match = re.search(
        r"(?P<diameter>\d+(?:\.\d+)?)\s*[\(（]\s*(?P<material>[A-Za-z0-9][A-Za-z0-9\-/]*)\s*[\)）]",
        text,
    )
    if bracket_match:
        return wire_label(bracket_match.group("material"), bracket_match.group("diameter"))

    tokens = [token.strip() for token in text.split("|")]
    for index, token in enumerate(tokens[:-1]):
        if re.fullmatch(r"\d+(?:\.\d+)?", token) and re.search(r"[A-Za-z]", tokens[index + 1]):
            material = re.sub(r"[^A-Za-z0-9\-/]", "", tokens[index + 1])
            if material:
                return wire_label(material, token)

    loose_match = re.search(
        r"(?:^|[^A-Za-z0-9.])(?:\d+\s*[*xX]\s*)?(?P<diameter>\d+\.\d+)\s*(?:[|,/;\s]+)(?P<material>[A-Za-z][A-Za-z0-9\-/]*)\b",
        text,
    )
    if loose_match:
        return wire_label(loose_match.group("material"), loose_match.group("diameter"))

    parenthesized_materials = re.findall(r"\(\s*([A-Za-z][A-Za-z0-9\-/]*)\s*\)", text)
    diameter_match = re.search(r"(?:^|[^A-Za-z0-9.])(?:\d+\s*[*xX]\s*)?(?P<diameter>\d+\.\d+)", text)
    if parenthesized_materials and diameter_match:
        return wire_label(parenthesized_materials[-1], diameter_match.group("diameter"))

    fallback = normalize_part_token(first_value or text)
    return fallback


def normalize_part_token(value: object) -> str:
    text = as_text(value).upper()
    text = text.replace("（", "(").replace("）", ")")
    text = re.sub(r"[\s\u3000]+", "", text)
    text = text.strip("|/;,，")
    return text


def looks_like_part(value: str) -> bool:
    if not value or len(value) < 3:
        return False
    if re.search(r"[\u4e00-\u9fff]", value):
        return False
    return bool(re.search(r"\d", value))


def part_aliases(value: object) -> tuple[str, set[str]]:
    raw = normalize_part_token(value)
    if not raw:
        return "", set()

    aliases: list[str] = []

    def add(token: str) -> None:
        token = normalize_part_token(token)
        if looks_like_part(token) and token not in aliases:
            aliases.append(token)

    first_pipe = raw.split("|", 1)[0]
    first_slash = first_pipe.split("/", 1)[0]
    add(first_slash)

    paren_match = re.match(r"^(?P<outer>[^()]+)\((?P<inner>[^()]+)\)", first_pipe)
    if paren_match:
        add(paren_match.group("outer"))
        add(paren_match.group("inner"))

    for token in re.split(r"[|,，;/]+", raw):
        add(token)
        nested = re.findall(r"\(([^()]+)\)", token)
        for nested_token in nested:
            add(nested_token)

    if not aliases:
        add(raw)

    primary = aliases[0] if aliases else raw
    return primary, set(aliases or [raw])


@dataclass
class MaterialRecord:
    category: str
    key: str
    quantity: float
    unit: str
    part_no: str
    material_no: str
    description: str
    source_row: int
    aliases: set[str] = field(default_factory=set)


@dataclass
class AggregateRecord:
    category: str
    key: str
    quantity: float = 0.0
    unit: str = "-"
    aliases: set[str] = field(default_factory=set)
    records: list[MaterialRecord] = field(default_factory=list)

    def add(self, record: MaterialRecord) -> None:
        self.quantity += record.quantity
        self.unit = record.unit or self.unit
        self.aliases.update(record.aliases or {record.key})
        self.records.append(record)


def get_cell(row: tuple[object, ...], index: int) -> object:
    if index < 0 or index >= len(row):
        return None
    return row[index]


class SimpleCell:
    def __init__(self, value: object) -> None:
        self.value = value


class SimpleWorksheet:
    def __init__(self, headers: list[object], rows: list[list[object]]) -> None:
        self._headers = headers
        self._rows = rows

    def __getitem__(self, index: int) -> list[SimpleCell]:
        if index != 1:
            raise IndexError(index)
        return [SimpleCell(value) for value in self._headers]

    def iter_rows(self, min_row: int = 1, values_only: bool = False):
        start = max(min_row - 2, 0)
        for row in self._rows[start:]:
            yield tuple(row) if values_only else [SimpleCell(value) for value in row]


def parse_excel_html_bytes(data: bytes, *, wire_scale_to_mm: bool = True, label: str = "上传文件") -> list[MaterialRecord]:
    parser = ExcelHtmlTableParser()
    parser.feed(decode_excel_html(data))

    for table in parser.tables:
        for header_index, header in enumerate(table[:20]):
            compact = {clean_header(value) for value in header if clean_header(value)}
            sheet = SimpleWorksheet(header, table[header_index + 1 :])
            if "零件类型" in compact and "单台用量" in compact:
                return parse_internal_bom(sheet, wire_scale_to_mm=wire_scale_to_mm)
            if "类型" in compact and "数量" in compact and "零件号" in compact:
                return parse_xp_bom(sheet, wire_scale_to_mm=wire_scale_to_mm)

    raise ValueError(f"{label} 是 HTML 表格格式，但未识别到可对比的 BOM 表头。请确认首行包含物料类型和数量字段。")


def parse_internal_bom(ws, *, wire_scale_to_mm: bool = True) -> list[MaterialRecord]:
    headers = [cell.value for cell in ws[1]]
    col_material = find_col(headers, ["物料号"])
    col_part = find_col(headers, ["T2零件号"])
    col_type = find_col(headers, ["零件类型"])
    col_qty = find_col(headers, ["单台用量"])
    col_unit = find_col(headers, ["单位"])
    col_desc = find_col(headers, ["零件描述", "描述"])

    required = [col_part, col_type, col_qty]
    if any(index < 0 for index in required):
        raise ValueError("第一类 BOM 表缺少 T2零件号 / 零件类型 / 单台用量 等关键列。")

    records: list[MaterialRecord] = []
    for row_index, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        type_name = as_text(get_cell(row, col_type))
        category = category_from_internal(type_name)
        if category is None:
            continue

        part_no = as_text(get_cell(row, col_part))
        description = as_text(get_cell(row, col_desc))
        material_no = as_text(get_cell(row, col_material))
        quantity = as_float(get_cell(row, col_qty))
        unit_text = as_text(get_cell(row, col_unit))
        if not part_no and not description:
            continue

        if category == "wire":
            key = parse_wire_key(part_no, description, source_format="internal")
            aliases = {key}
            if wire_scale_to_mm and is_meter_unit(unit_text):
                quantity *= 1000
            unit = normalize_unit(unit_text, wire_as_mm=wire_scale_to_mm)
        else:
            key, aliases = part_aliases(part_no)
            unit = normalize_unit(unit_text)

        if not key:
            continue

        records.append(
            MaterialRecord(
                category=category,
                key=key,
                quantity=quantity,
                unit=unit,
                part_no=part_no,
                material_no=material_no,
                description=description,
                source_row=row_index,
                aliases=aliases,
            )
        )
    return records


def parse_xp_bom(ws, *, wire_scale_to_mm: bool) -> list[MaterialRecord]:
    headers = [cell.value for cell in ws[1]]
    col_part = find_col(headers, ["零件号"])
    col_supplier_part = find_col(headers, ["供应商零件号"])
    col_supplier = find_col(headers, ["供应商名称"])
    col_type = find_col(headers, ["类型"])
    col_qty = find_col(headers, ["数量"])
    col_unit = find_col(headers, ["度量单位", "单位"])

    required = [col_part, col_type, col_qty]
    if any(index < 0 for index in required):
        raise ValueError("XP BOM 表缺少 零件号 / 类型 / 数量 等关键列。")

    records: list[MaterialRecord] = []
    for row_index, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        type_name = as_text(get_cell(row, col_type))
        category = category_from_xp(type_name)
        if category is None:
            continue

        part_no = as_text(get_cell(row, col_part))
        supplier_part = as_text(get_cell(row, col_supplier_part))
        quantity = as_float(get_cell(row, col_qty))
        unit_text = as_text(get_cell(row, col_unit))

        if category == "wire":
            if quantity == 0:
                continue
            key = xp_wire_key_from_part_no(part_no)
            aliases = {key}
            unit = normalize_unit(unit_text, wire_as_mm=wire_scale_to_mm)
        else:
            key, aliases = part_aliases(supplier_part or part_no)
            unit = normalize_unit(unit_text)

        if not key:
            continue

        records.append(
            MaterialRecord(
                category=category,
                key=key,
                quantity=quantity,
                unit=unit,
                part_no=part_no,
                material_no=supplier_part,
                description=type_name,
                source_row=row_index,
                aliases=aliases,
            )
        )
    return records


def source_name(source: str | Path | BinaryIO) -> str:
    name = getattr(source, "name", "")
    if name:
        return Path(str(name)).name
    if isinstance(source, (str, Path)):
        return Path(source).name
    return "上传文件"


def detect_and_parse(source: str | Path | BinaryIO, *, wire_scale_to_mm: bool = True) -> list[MaterialRecord]:
    label = source_name(source)
    data = b""
    try:
        data = read_source_bytes(source)
    except OSError:
        data = b""

    if data and is_excel_html_bytes(data):
        return parse_excel_html_bytes(data, wire_scale_to_mm=wire_scale_to_mm, label=label)

    try:
        wb = load_workbook(source, read_only=True, data_only=True)
    except BadZipFile as exc:
        if data and is_excel_html_bytes(data):
            return parse_excel_html_bytes(data, wire_scale_to_mm=wire_scale_to_mm, label=label)
        raise ValueError(f"{label} 不是标准 .xlsx 工作簿。请确认文件不是 .xls、CSV、网页表格或损坏文件，并在 Excel/WPS 中另存为 .xlsx 后再上传。") from exc
    except InvalidFileException as exc:
        raise ValueError(f"{label} 的格式暂不支持。请在 Excel/WPS 中另存为 .xlsx 后再上传。") from exc
    errors: list[str] = []
    for ws in wb.worksheets:
        headers = [cell.value for cell in ws[1]]
        compact = {clean_header(header) for header in headers if clean_header(header)}
        try:
            if "零件类型" in compact and "单台用量" in compact:
                return parse_internal_bom(ws, wire_scale_to_mm=wire_scale_to_mm)
            if "类型" in compact and "数量" in compact and "零件号" in compact:
                return parse_xp_bom(ws, wire_scale_to_mm=wire_scale_to_mm)
        except ValueError as exc:
            errors.append(str(exc))
    if errors:
        raise ValueError("; ".join(errors))
    raise ValueError("未识别到可对比的 BOM 表头，请确认首行包含物料类型和数量字段。")


def aggregate(records: list[MaterialRecord]) -> list[AggregateRecord]:
    grouped: dict[tuple[str, str], AggregateRecord] = {}
    for record in records:
        key = (record.category, record.key)
        if key not in grouped:
            grouped[key] = AggregateRecord(category=record.category, key=record.key)
        grouped[key].add(record)
    return list(grouped.values())


def pick_detail(records: list[MaterialRecord]) -> str:
    examples = []
    for record in records[:4]:
        name = record.part_no or record.description or record.key
        examples.append(f"{name} ({record.quantity:g} {record.unit}, 行{record.source_row})")
    suffix = "" if len(records) <= 4 else f" 等{len(records)}行"
    return "；".join(examples) + suffix


def format_number(value: float) -> float:
    return round(value, 6)


def wire_row_sort_key(key: str) -> tuple[int, Decimal, str]:
    text = as_text(key).upper()
    match = re.match(r"^(?P<material>FL[A-Z0-9\-/]+)_(?P<diameter>\d+(?:\.\d+)?)$", text)
    if match:
        try:
            diameter = Decimal(match.group("diameter"))
        except InvalidOperation:
            diameter = Decimal("999999")
        return (0, diameter, match.group("material"))
    if text.startswith("FL"):
        return (0, Decimal("999999"), text)
    return (1, Decimal("999999"), text)


def compare_row_sort_key(row: dict) -> tuple:
    category_order = CATEGORY_META[row["category"]]["order"]
    if row["category"] == "wire":
        return (category_order, *wire_row_sort_key(row["key"]), row["key"])
    return (
        category_order,
        0 if row["status"] != "一致" else 1,
        -abs(row["diff"]),
        row["key"],
    )


def compare_aggregates(left: list[AggregateRecord], right: list[AggregateRecord]) -> list[dict]:
    rows: list[dict] = []
    used_right: set[int] = set()
    right_by_alias: dict[tuple[str, str], list[int]] = {}
    for index, item in enumerate(right):
        aliases = item.aliases or {item.key}
        for alias in aliases:
            right_by_alias.setdefault((item.category, alias), []).append(index)

    left_sorted = sorted(left, key=lambda item: (CATEGORY_META[item.category]["order"], item.key))
    for left_item in left_sorted:
        matched_index: int | None = None
        matched_alias = left_item.key
        candidate_aliases = [left_item.key] + sorted((left_item.aliases or set()) - {left_item.key})
        for alias in candidate_aliases:
            candidates = right_by_alias.get((left_item.category, alias), [])
            for candidate in candidates:
                if candidate not in used_right:
                    matched_index = candidate
                    matched_alias = alias
                    break
            if matched_index is not None:
                break

        right_item = right[matched_index] if matched_index is not None else None
        if matched_index is not None:
            used_right.add(matched_index)

        rows.append(build_compare_row(left_item, right_item, matched_alias))

    for index, right_item in enumerate(right):
        if index in used_right:
            continue
        rows.append(build_compare_row(None, right_item, right_item.key))

    return sorted(rows, key=compare_row_sort_key)


def build_compare_row(
    left_item: AggregateRecord | None,
    right_item: AggregateRecord | None,
    key: str,
) -> dict:
    category = (left_item or right_item).category  # type: ignore[union-attr]
    left_qty = left_item.quantity if left_item else 0.0
    right_qty = right_item.quantity if right_item else 0.0
    diff = left_qty - right_qty
    tolerance = 0.001 if category == "wire" else 0.000001
    if left_item and right_item and abs(diff) <= tolerance:
        status = "一致"
    elif left_item and not right_item:
        status = "仅BOM核对"
    elif right_item and not left_item:
        status = "仅XP BOM"
    else:
        status = "数量差异"

    unit = (left_item.unit if left_item else "") or (right_item.unit if right_item else "-")
    return {
        "category": category,
        "categoryLabel": CATEGORY_META[category]["label"],
        "key": key,
        "leftQty": format_number(left_qty),
        "rightQty": format_number(right_qty),
        "diff": format_number(diff),
        "unit": unit,
        "status": status,
        "leftCount": len(left_item.records) if left_item else 0,
        "rightCount": len(right_item.records) if right_item else 0,
        "leftDetail": pick_detail(left_item.records) if left_item else "",
        "rightDetail": pick_detail(right_item.records) if right_item else "",
        "aliases": sorted(((left_item.aliases if left_item else set()) | (right_item.aliases if right_item else set()))),
    }


def summarize(rows: list[dict], left_records: list[MaterialRecord], right_records: list[MaterialRecord]) -> dict:
    by_category = {}
    for category, meta in CATEGORY_META.items():
        category_rows = [row for row in rows if row["category"] == category]
        by_category[category] = {
            "label": meta["label"],
            "items": len(category_rows),
            "diffItems": sum(1 for row in category_rows if row["status"] != "一致"),
            "leftTotal": format_number(sum(row["leftQty"] for row in category_rows)),
            "rightTotal": format_number(sum(row["rightQty"] for row in category_rows)),
            "diffTotal": format_number(sum(row["diff"] for row in category_rows)),
        }
    return {
        "totalItems": len(rows),
        "diffItems": sum(1 for row in rows if row["status"] != "一致"),
        "leftSourceRows": len(left_records),
        "rightSourceRows": len(right_records),
        "byCategory": by_category,
    }


def compare_sources(
    left_source: str | Path | BinaryIO = DEFAULT_LEFT,
    right_source: str | Path | BinaryIO = DEFAULT_RIGHT,
    *,
    wire_scale_to_mm: bool = True,
    left_name: str = "BOM核对",
    right_name: str = "XP BOM",
) -> dict:
    left_records = detect_and_parse(left_source, wire_scale_to_mm=wire_scale_to_mm)
    right_records = detect_and_parse(right_source, wire_scale_to_mm=wire_scale_to_mm)
    rows = compare_aggregates(aggregate(left_records), aggregate(right_records))
    return {
        "leftName": left_name,
        "rightName": right_name,
        "wireScaleToMm": wire_scale_to_mm,
        "summary": summarize(rows, left_records, right_records),
        "rows": rows,
    }


def rows_to_csv(rows: list[dict]) -> str:
    buffer = io.StringIO()
    writer = csv.writer(buffer)
    writer.writerow(["类别", "对比键", "BOM核对用量", "XP BOM用量", "差异", "单位", "状态", "BOM核对明细", "XP BOM明细"])
    for row in rows:
        writer.writerow(
            [
                row["categoryLabel"],
                row["key"],
                row["leftQty"],
                row["rightQty"],
                row["diff"],
                row["unit"],
                row["status"],
                row["leftDetail"],
                row["rightDetail"],
            ]
        )
    return buffer.getvalue()


def main() -> None:
    result = compare_sources()
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
