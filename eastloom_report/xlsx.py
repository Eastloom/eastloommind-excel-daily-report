"""东织AI / Eastloommind — https://eastloommind.com/.

Read a bounded OOXML subset without executing formulas or extracting ZIP files.
"""

from dataclasses import dataclass
import hashlib
import io
from pathlib import Path
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZIP_DEFLATED, ZIP_STORED, ZipFile
import zlib


MAX_FILE_BYTES = 10 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 30 * 1024 * 1024
MAX_ENTRIES = 200
MAX_DATA_ROWS = 50000
MAX_CELLS = 500000
MAX_TEXT_LENGTH = 32767
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
HEADERS = ("订单号", "业务日期", "状态", "销售额", "成本", "渠道")


class InputError(ValueError):
    """A safe, path-free description of unsupported or invalid input."""


@dataclass(frozen=True)
class Cell:
    kind: str
    value: str


EMPTY = Cell("blank", "")


@dataclass(frozen=True)
class OrderRow:
    excel_row: int
    cells: tuple[Cell, ...]


@dataclass(frozen=True)
class Workbook:
    filename: str
    sha256: str
    date1904: bool
    rows: tuple[OrderRow, ...]


def _parse_xml(data: bytes) -> ET.Element:
    # ElementTree does not fetch remote resources. Explicitly reject DTD/entity
    # declarations as well, including UTF-16 encoded documents.
    if b"\x00" in data or re.search(br"<!\s*(?:DOCTYPE|ENTITY)\b", data, re.I):
        raise InputError("不支持XML的DTD、实体声明或非UTF-8编码")
    try:
        return ET.fromstring(data)
    except ET.ParseError:
        raise InputError("xlsx包含无效XML") from None


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _rich_text(parent: ET.Element | None) -> str:
    if parent is None:
        return ""
    text = "".join(node.text or "" for node in parent if node.tag == f"{{{NS}}}t")
    text += "".join(node.text or "" for run in parent.findall(f"{{{NS}}}r") for node in run.findall(f"{{{NS}}}t"))
    if len(text) > MAX_TEXT_LENGTH:
        raise InputError("单元格文本超过32767字符上限")
    return text


def _read_cell(node: ET.Element, strings: list[str]) -> Cell:
    kind = node.get("t", "n")
    raw = node.findtext(f"{{{NS}}}v", default="")
    if kind == "inlineStr":
        return Cell("text", _rich_text(node.find(f"{{{NS}}}is")))
    if kind == "s":
        if not re.fullmatch(r"\d+", raw) or int(raw) >= len(strings):
            raise InputError("共享字符串索引无效")
        return Cell("text", strings[int(raw)])
    if kind == "str":
        # Some exporters emit literal text as t=str even without a formula.
        # Formula elements have already been rejected package-wide.
        if len(raw) > MAX_TEXT_LENGTH:
            raise InputError("单元格文本超过32767字符上限")
        return Cell("text", raw)
    if kind in {"n", "b", "e"}:
        if len(raw) > MAX_TEXT_LENGTH:
            raise InputError("单元格内容超过上限")
        return Cell({"n": "number", "b": "boolean", "e": "error"}[kind], raw) if raw else EMPTY
    raise InputError("不支持的单元格类型（仅支持数值、共享/内联/普通字符串、布尔和错误值）")


def _orders(root: ET.Element, strings: list[str]) -> tuple[OrderRow, ...]:
    if root.tag != f"{{{NS}}}worksheet":
        raise InputError("订单工作表格式无效")
    if root.find(f"{{{NS}}}mergeCells") is not None:
        raise InputError("订单工作表不支持合并单元格")
    data = root.find(f"{{{NS}}}sheetData")
    if data is None:
        raise InputError("订单工作表缺少数据区")
    rows = []
    previous_row = 0
    header = None
    for row in data:
        if row.tag != f"{{{NS}}}row":
            raise InputError("订单工作表存在不支持的数据结构")
        raw_index = row.get("r", "")
        if not re.fullmatch(r"[1-9]\d{0,6}", raw_index):
            raise InputError("Excel行号无效")
        index = int(raw_index)
        if index > MAX_DATA_ROWS + 1:
            raise InputError("订单表超过50000行数据上限")
        if index <= previous_row:
            raise InputError("Excel行号重复或未按升序排列")
        previous_row = index
        values = [EMPTY] * 6
        seen = set()
        for node in row:
            if node.tag != f"{{{NS}}}c":
                raise InputError("订单行存在不支持的单元格结构")
            ref = node.get("r", "")
            match = re.fullmatch(r"([A-Z]{1,3})([1-9]\d{0,6})", ref)
            if not match or int(match[2]) != index or ref in seen:
                raise InputError("单元格坐标无效或重复")
            seen.add(ref)
            column = 0
            for char in match[1]:
                column = column * 26 + ord(char) - 64
            value = _read_cell(node, strings)
            if column > 6:
                if value.value:
                    raise InputError("订单工作表只支持A至F六列")
            else:
                values[column - 1] = value
        if index == 1:
            header = tuple(value.value if value.kind == "text" else None for value in values)
        elif any(value.value != "" for value in values):
            rows.append(OrderRow(index, tuple(values)))
    if header != HEADERS:
        raise InputError("订单表第1行表头必须为：订单号、业务日期、状态、销售额、成本、渠道")
    return tuple(rows)


def read_workbook(path: Path) -> Workbook:
    """Read and fingerprint the same bounded source snapshot."""
    if path.suffix.lower() != ".xlsx":
        raise InputError("仅支持.xlsx文件，不支持宏、旧版Excel或密码文件")
    try:
        if path.stat().st_size > MAX_FILE_BYTES:
            raise InputError("输入超过10MB文件上限")
        with path.open("rb") as stream:
            payload = stream.read(MAX_FILE_BYTES + 1)
    except OSError:
        raise InputError("无法读取输入文件，请检查文件是否存在及读取权限") from None
    if len(payload) > MAX_FILE_BYTES:
        raise InputError("输入超过10MB文件上限")
    try:
        with ZipFile(io.BytesIO(payload)) as archive:
            entries = archive.infolist()
            names = [item.filename for item in entries]
            if len(entries) > MAX_ENTRIES or sum(item.file_size for item in entries) > MAX_UNCOMPRESSED_BYTES:
                raise InputError("xlsx包超过200项或解压后30MB资源上限")
            if len(set(names)) != len(names):
                raise InputError("xlsx包包含重复成员")
            documents = {}
            cell_count = 0
            for item in entries:
                name = item.filename
                if name.startswith("/") or "\\" in name or any(part in {".", "..", ""} for part in name.rstrip("/").split("/")):
                    raise InputError("xlsx包成员路径不合法")
                if item.flag_bits & 1 or item.compress_type not in {ZIP_STORED, ZIP_DEFLATED}:
                    raise InputError("不支持加密或特殊压缩的xlsx包")
                lower = name.lower()
                if "vbaproject" in lower or "externallinks/" in lower or lower.endswith(".bin"):
                    raise InputError("不支持宏、外链或嵌入式二进制内容")
                if item.is_dir():
                    continue
                if lower.endswith((".xml", ".rels")):
                    raw = archive.read(item)
                    if lower == "[content_types].xml" and (b"macroenabled" in raw.lower() or b"vba" in raw.lower()):
                        raise InputError("不支持含宏的工作簿")
                    root = _parse_xml(raw)
                    documents[name] = root
                    for element in root.iter():
                        local = _local(element.tag)
                        if local == "Relationship" and (element.get("TargetMode", "").lower() == "external" or "://" in element.get("Target", "")):
                            raise InputError("不支持外部链接或远程资源")
                        if root.tag == f"{{{NS}}}worksheet" and local == "f":
                            raise InputError("不支持公式；请另存为仅含值的xlsx后重试")
                        if local in {"workbookProtection", "sheetProtection"}:
                            raise InputError("不支持受保护的工作簿或工作表")
                        if element.tag == f"{{{NS}}}c":
                            cell_count += 1
                    if cell_count > MAX_CELLS:
                        raise InputError("xlsx超过500000个单元格资源上限")
    except (BadZipFile, RuntimeError, NotImplementedError, EOFError, OSError, zlib.error, UnicodeError):
        raise InputError("文件不是有效的、未加密的xlsx ZIP包") from None
    required = {"[Content_Types].xml", "xl/workbook.xml", "xl/_rels/workbook.xml.rels"}
    if not required.issubset(documents):
        raise InputError("xlsx缺少工作簿必需结构")
    book = documents["xl/workbook.xml"]
    if book.tag != f"{{{NS}}}workbook":
        raise InputError("不支持此Excel XML命名空间或工作簿格式")
    properties = book.find(f"{{{NS}}}workbookPr")
    epoch = properties.get("date1904", "0") if properties is not None else "0"
    if epoch not in {"0", "1", "false", "true"}:
        raise InputError("Excel日期系统标记无效")
    sheets = [sheet for sheet in book.findall(f"{{{NS}}}sheets/{{{NS}}}sheet") if sheet.get("name") == "订单"]
    if len(sheets) != 1:
        raise InputError("必须且只能存在一个名为“订单”的工作表")
    relationships = documents["xl/_rels/workbook.xml.rels"]
    relation_id = sheets[0].get(f"{{{RNS}}}id")
    matches = [rel for rel in relationships if rel.get("Id") == relation_id and rel.get("Type", "").endswith("/worksheet")]
    if len(matches) != 1:
        raise InputError("订单工作表关系无效")
    target = matches[0].get("Target", "")
    sheet_path = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join("xl", target))
    if not sheet_path.startswith("xl/") or sheet_path not in documents:
        raise InputError("订单工作表路径无效或内容缺失")
    strings_root = documents.get("xl/sharedStrings.xml")
    strings = [] if strings_root is None else [_rich_text(si) for si in strings_root.findall(f"{{{NS}}}si")]
    return Workbook(path.name, hashlib.sha256(payload).hexdigest(), epoch in {"1", "true"}, _orders(documents[sheet_path], strings))
