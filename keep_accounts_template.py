"""Append A:L to a trusted v2 source workbook without rewriting unrelated XML."""

from __future__ import annotations

import io
import posixpath
import re
from datetime import datetime
from decimal import Decimal, InvalidOperation
from xml.etree import ElementTree as ET
from xml.parsers import expat
from xml.sax.saxutils import escape
from zipfile import ZipFile

SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
LIMIT = 32 * 1024 * 1024
HEADERS = (
    {"交易时间"}, {"月份"}, {"来源"}, {"收/支", "收支"}, {"支付状态", "交易状态"},
    {"类型", "交易类型"}, {"交易对方"}, {"商品", "商品名称"}, {"金额", "金额(元)"},
    {"逻辑1"}, {"逻辑2"}, {"乘后金额"},
)


class TemplateError(ValueError):
    """Fixed public diagnostics. Never include worksheet data."""


def validate_package(package):
    files = package.infolist()
    names = {f.filename.casefold() for f in files}
    if (len(files) > 2000 or len(names) != len(files)
            or sum(f.file_size for f in files) > LIMIT * 4
            or any(f.file_size > LIMIT * 2 or f.flag_bits & 1 for f in files)):
        raise TemplateError("模板过大、加密或存在重名部件，请使用普通源数据表。")
    for name in names:
        if (name.startswith(("xl/externallinks/", "_xmlsignatures/", "xl/embeddings/",
                             "xl/activex/", "xl/querytables/", "xl/connections.xml"))
                or name.endswith(".bin")):
            raise TemplateError("模板含外部连接、嵌入内容或签名，无法安全追加。")
    for part in files:
        name = part.filename.lower()
        if name.endswith((".xml", ".rels")):
            data = package.read(part)
            if b"\x00" in data or b"<!DOCTYPE" in data or b"<!ENTITY" in data:
                raise TemplateError("模板的 XML 编码或声明不受支持。")
            if name.endswith(".rels") and any(
                r.get("TargetMode", "").lower() == "external" for r in ET.fromstring(data)
            ):
                raise TemplateError("模板含外部关系，请选择没有外部链接的源数据表。")
    workbook = ET.fromstring(package.read("xl/workbook.xml"))
    sheets = [s for s in workbook.findall(f"{{{SHEET_NS}}}sheets/{{{SHEET_NS}}}sheet")
              if s.get("name") == "明细"]
    if len(sheets) != 1 or sheets[0].get("state", "visible") != "visible":
        raise TemplateError("请选择具有可见「明细」工作表的源数据模板。")
    rels = ET.fromstring(package.read("xl/_rels/workbook.xml.rels"))
    matches = [link for link in rels if link.get("Id") == sheets[0].get(RID)]
    if len(matches) != 1 or not matches[0].get("Type", "").endswith("/worksheet"):
        raise TemplateError("无法确认模板的明细表位置。")
    target = posixpath.normpath(posixpath.join("xl", matches[0].attrib["Target"])).lstrip("/")
    if not target.startswith("xl/worksheets/") or not target.endswith(".xml"):
        raise TemplateError("明细表必须位于同一个工作簿。")
    return target


def worksheet_layout(data):
    # Expat gives byte offsets. Keep namespaces, extension records, dropdowns,
    # charts and existing formula cells exactly as they appeared in the input.
    parser = expat.ParserCreate()
    depth = 0
    positions = {}
    last = 0
    row_open = False
    error = TemplateError("明细表须为常规未保护的连续区域，不能有 Excel 表对象或异常行号。")

    def start(name, attributes):
        nonlocal depth, last, row_open
        if depth == 0 and (name != "worksheet" or attributes.get("xmlns") != SHEET_NS):
            raise error
        if depth == 1:
            if name in {"sheetProtection", "tableParts", "pivotTableParts"}:
                raise error
            if name in {"dimension", "sheetData"}:
                if name in positions:
                    raise error
                positions[name] = parser.CurrentByteIndex
        if depth == 2 and "sheetData" in positions and "end" not in positions:
            if name != "row":
                raise error
            number = int(attributes["r"])
            if not last < number <= 100_000:
                raise error
            last = number
            row_open = True
        if depth == 2 and name == "mergeCell":
            area = re.fullmatch(r"[A-Z]{1,3}([1-9]\d*):[A-Z]{1,3}([1-9]\d*)", attributes.get("ref", ""))
            if not area or not 1 <= int(area[1]) <= int(area[2]) <= last:
                raise TemplateError("明细表合并区域超出现有数据行，无法安全追加。")
        if depth == 3 and row_open and name == "c":
            if not re.fullmatch(rf"[A-Z]{{1,3}}{last}", attributes.get("r", "")):
                raise error
        depth += 1

    def end(name):
        nonlocal depth, row_open
        depth -= 1
        if depth == 2 and name == "row":
            row_open = False
        if depth == 1 and name == "sheetData":
            positions["end"] = parser.CurrentByteIndex

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.Parse(data, True)
    pos = positions.get("end", -1)
    if not last or not data.startswith(b"</sheetData", pos):
        raise error
    return last, pos, positions.get("dimension")


def normalized(value):
    return re.sub(r"\s+", "", str(value)).replace("（", "(").replace("）", ")")


def check_headers(cells):
    labels = [normalized(value) for value in cells]
    if any(label not in allowed for label, allowed in zip(labels, HEADERS)):
        raise TemplateError("「明细」第一行 A 至 L 列与 v2.0 源数据模板不匹配。")
    if labels[12:14] == ["处理", "依据"]:
        raise TemplateError("不能向静态汇总表追加。请选择 v2.0 源数据模板。")


def previous_rows(source, last):
    from openpyxl import load_workbook

    book = load_workbook(io.BytesIO(source), read_only=True, keep_links=False)
    seen = set()
    try:
        detail = book["明细"]
        rows = detail.iter_rows(min_row=1, max_row=last, max_col=14, values_only=True)
        check_headers(next(rows))
        for values in rows:
            moment, _, provider, direction, _, _, partner, item, amount = values[:9]
            # The CSV reader strips outer whitespace. Apply the same rule only
            # to the comparison key; preserve all original cell bytes.
            provider, direction, partner, item = (
                "" if value is None else str(value).strip()
                for value in (provider, direction, partner, item)
            )
            if provider not in ("支付宝", "微信"):
                continue  # Manual entries and import separators have no exported ID.
            try:
                if not isinstance(moment, datetime):
                    moment = datetime.fromisoformat(str(moment).strip().replace("/", "-"))
                if moment.tzinfo is not None:
                    raise ValueError
                cents = Decimal(str(amount)) * 100
                if not cents.is_finite() or not 0 <= cents < 10**12 or cents != int(cents):
                    raise ValueError
            except (InvalidOperation, ValueError):
                raise TemplateError("旧明细中有无法核对的交易时间或金额，请先检查模板。") from None
            seen.add((provider, moment, int(cents), partner, item, direction))
    finally:
        book.close()
    return seen


def encode_row(number, values):
    cells = []
    for column, value in zip("ABCDEFGHIJKL", values):
        ref = f"{column}{number}"
        if isinstance(value, str):
            text = escape(value).replace("\r", "&#13;")
            cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>')
        elif isinstance(value, datetime):
            cells.append(f'<c r="{ref}" t="d"><v>{value.isoformat()}</v></c>')
        else:
            cells.append(f'<c r="{ref}" t="n"><v>{value}</v></c>')
    return (f'<row r="{number}">' + "".join(cells) + "</row>").encode("utf-8")


def append_rows(data, last, pos, dimension, rows):
    if dimension is not None:
        # A stale dimension would hide the new records from read-only clients.
        before = data[:pos]
        tag = before[dimension:before.index(b">", dimension)]
        match = re.search(rb"""\bref\s*=\s*["']A1:([A-Z]{1,3})([1-9][0-9]*)["']""", tag)
        if (not match or int(match[2]) != last or
                (len(match[1]) == 1 and match[1] < b"L")):
            raise TemplateError("明细表的有效区域与实际行数不符，请检查模板。")
        i, j = dimension + match.start(2), dimension + match.end(2)
        prefix = before[:i] + str(last + len(rows)).encode() + before[j:]
    else:
        prefix = data[:pos]
    return prefix + b"".join(rows) + data[pos:]


def append_copy(source, classified, stream):
    with source.open("rb") as handle:
        raw = handle.read(LIMIT + 1)
    if len(raw) > LIMIT:
        raise TemplateError("模板请控制在 32 MiB 以内。")
    with ZipFile(io.BytesIO(raw)) as original:
        target = validate_package(original)
        data = original.read(target)
        last, pos, dimension = worksheet_layout(data)
        previous = previous_rows(raw, last)
        counts = [0, 0, 0]
        rows = []
        for record, sign, action, _ in classified:
            if record.fingerprint() in previous:
                raise TemplateError("模板中有与本次相似的明细，无法排除重复。请缩小导入范围。")
            counts[{"计入": 0, "不计入": 1, "待核对": 2}[action]] += 1
            # J=0 flags ambiguous rows. K=0 preserves the original "excluded"
            # transfer/refund semantics without inventing a cash-flow sign.
            logic = sign if action != "不计入" else {"支出": -1, "收入": 1}.get(record.direction, "")
            rows.append(encode_row(last + len(rows) + 1, [
                record.moment, record.moment.month, record.source, record.direction, record.status,
                record.category, record.partner, record.item, Decimal(record.cents) / 100,
                logic, int(action == "计入"), Decimal(record.cents * sign) / 100,
            ]))
        rows.append(encode_row(last + len(rows) + 1, [
            f"👆导入时间：{datetime.now():%Y-%m-%d %H:%M:%S}", *(["-"] * 11)
        ]))
        updated = append_rows(data, last, pos, dimension, rows)
        if worksheet_layout(updated)[0] != last + len(rows):
            raise TemplateError("新增行数校验失败，未导出副本。")
        with ZipFile(stream, "w") as result:
            for part in original.infolist():
                result.writestr(part.filename, updated if part.filename == target else original.read(part),
                                compress_type=part.compress_type)
        if stream.tell() > LIMIT:
            raise TemplateError("新副本超过 32 MiB，请按年份使用不同的源数据模板。")
        with ZipFile(stream) as result:
            if validate_package(result) != target or result.testzip() or result.read(target) != updated:
                raise TemplateError("副本内容核对失败。")
    return counts
