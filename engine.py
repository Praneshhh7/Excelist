"""Excelist native Excel engine. COM references never leave an operation."""

from __future__ import annotations

import csv
import io
import json
import logging
import math
import platform
import re
import sys
import time
import zipfile
from contextlib import contextmanager
from datetime import date
from datetime import time as clock_time
from decimal import Decimal
from itertools import chain
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, Iterator

from defusedxml import ElementTree as XML

LOG = logging.getLogger(__name__)
UNKNOWN = "Unknown"
ITEM_PREVIEW = 15
ITEM_LIMIT = 250
FIELD_LIMIT = 300
CONTEXT_BYTES = 3_000_000
PREVIEW = (35, 14)
AGG = {
    -4157: "Sum",
    -4112: "Count",
    -4106: "Average",
    -4136: "Max",
    -4139: "Min",
    -4149: "Product",
    -4113: "Count Numbers",
    -4155: "StdDev",
    -4156: "StdDevP",
    -4164: "Variance",
    -4165: "Variance P",
    11: "Distinct Count",
}
CALC = {
    -4143: "Normal",
    2: "Difference From",
    3: "Percentage Of",
    4: "Percentage Difference From",
    5: "Running Total",
    6: "Percentage of Row Total",
    7: "Percentage of Column Total",
    8: "Percentage of Grand Total",
    9: "Index",
    10: "Percentage of Parent Row",
    11: "Percentage of Parent Column",
    12: "Percentage of Parent Total",
    13: "Percentage Running Total",
    14: "Rank Ascending",
    15: "Rank Descending",
}
CELL = (
    "Value",
    "Item",
    "Subtotal",
    "Grand total",
    "Measure",
    "Field",
    "Page item",
    "Custom subtotal",
    "Values field",
    "Blank",
)
SUBTOTALS = (
    "Automatic",
    "Sum",
    "Count",
    "Average",
    "Max",
    "Min",
    "Product",
    "Count Numbers",
    "StdDev",
    "StdDevP",
    "Variance",
    "Variance P",
)


def clean(value: Any) -> Any:
    if isinstance(value, dict):
        return {str(k): clean(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [clean(v) for v in value]
    if isinstance(value, (date, clock_time)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value) if value.is_finite() else None
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    return UNKNOWN


def read(obj: Any, key: str, default: Any = UNKNOWN) -> Any:
    try:
        value = getattr(obj, key)
        return default if value is None else value
    except Exception:
        return default


def label(mapping: dict, code: Any) -> str:
    return mapping.get(code, f"Unknown ({code})" if code != UNKNOWN else UNKNOWN)


# Package checks happen before Excel can start a refresh on open.
def preflight(path: Path) -> None:
    try:
        with zipfile.ZipFile(path) as archive:
            names = set()
            for part in archive.infolist():
                name = part.filename.lower()
                if name in names or part.flag_bits & 1:
                    raise ValueError("Duplicate or encrypted workbook parts are unsupported.")
                names.add(name)
                if any(x in name for x in ("vbaproject", "macrosheets/", "activex/")):
                    raise ValueError("Remove macros and ActiveX controls before uploading.")
                if not name.endswith((".xml", ".rels")):
                    continue
                # Identify nonstandard part locations through the package manifest.
                if name != "[content_types].xml" and not any(
                    x in name for x in ("connections", "querytable", "pivotcachedefinition")
                ):
                    continue
                if part.file_size > 32_000_000:
                    raise ValueError("Connection or cache metadata exceeds the inspection limit.")
                with archive.open(part) as stream:
                    root = XML.parse(stream, forbid_dtd=True).getroot()
                for node in root.iter():
                    kind = node.get("ContentType", "").lower()
                    if "macroenabled" in kind or "vbaproject" in kind or "macrosheet" in kind:
                        raise ValueError("Only macro-free .xlsx workbooks are supported.")
                    target = node.get("PartName", "").lower()
                    for marker in ("connections", "querytable", "pivotcachedefinition"):
                        if marker in kind and (marker not in target or not target.endswith(".xml")):
                            raise ValueError("Unrecognized refresh metadata location.")
                    for attr, value in node.attrib.items():
                        key = attr.split("}")[-1].lower()
                        if key in ("refreshonload", "refreshonopen", "refreshonfileopen"):
                            if value.strip().lower() not in ("0", "false", "off"):
                                raise ValueError("Disable refresh on open in Excel and save a copy.")
                        if key in ("interval", "refreshperiod") and value.strip() != "0":
                            raise ValueError("Disable periodic refresh before uploading.")
            if not {"[content_types].xml", "xl/workbook.xml"} <= names:
                raise ValueError("The file is missing required .xlsx components.")
    except (zipfile.BadZipFile, RuntimeError, XML.ParseError) as exc:
        raise ValueError("Invalid or encrypted workbook. Save an unencrypted .xlsx copy.") from exc


@contextmanager
def excel() -> Iterator[Any]:
    import pythoncom
    from win32com.client import DispatchEx

    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
    app = None
    try:
        app = DispatchEx("Excel.Application")
        app.Visible = False
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        app.EnableEvents = False
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        yield app
    finally:
        try:
            if app is not None:
                app.Quit()
        finally:
            app = None
            pythoncom.CoUninitialize()


def diagnostics() -> dict:
    result = {
        "Operating system": (sys.platform == "win32", platform.system()),
        "Python": (sys.version_info >= (3, 11), platform.python_version()),
    }
    try:
        with TemporaryDirectory() as folder:
            (Path(folder) / "probe").write_bytes(b"ok")
        result["Temporary storage"] = (True, "Writable")
    except OSError as exc:
        result["Temporary storage"] = (False, str(exc))
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401

        result["pywin32"] = (True, "Available")
        with excel() as app:
            result["Excel COM"] = (True, f"Excel {app.Version}")
    except Exception as exc:
        result.setdefault("pywin32", (False, "Unavailable"))
        result["Excel COM"] = (False, str(exc))
    return result


@contextmanager
def workbook(data: memoryview) -> Iterator[Any]:
    with TemporaryDirectory(prefix="excelist-") as folder:
        path = Path(folder) / "working.xlsx"
        path.write_bytes(data)
        preflight(path)
        with excel() as app:
            book = None
            try:
                book = app.Workbooks.Open(
                    Filename=str(path),
                    UpdateLinks=0,
                    ReadOnly=True,
                    Password="Excelist-no-password",
                    WriteResPassword="Excelist-no-password",
                    IgnoreReadOnlyRecommended=True,
                    Notify=False,
                    AddToMru=False,
                    CorruptLoad=0,
                )
                yield book
            finally:
                if book is not None:
                    book.Close(SaveChanges=False)


def calculate(app: Any, timeout: float = 30) -> None:
    import pythoncom

    end = time.monotonic() + timeout
    app.Calculate()
    while app.CalculationState != 0:
        if time.monotonic() >= end:
            raise TimeoutError("Excel calculation did not finish in time.")
        pythoncom.PumpWaitingMessages()
        time.sleep(0.05)


# Collection access and field metadata
def objects(collection: Any, warnings: list, title: str, limit: int | None = None):
    try:
        count = collection.Count
        if limit is not None and count > limit:
            warnings.append(f"{title} truncated to {limit} of {count}.")
            count = limit
    except Exception:
        warnings.append(f"{title} unavailable.")
        return
    for i in range(1, count + 1):
        try:
            item = collection.Item(i)
        except Exception:
            warnings.append(f"{title} item {i} unavailable.")
            continue
        yield item


def collection(obj: Any, name: str) -> Any:
    # Optional-index COM members can be exposed as methods or properties.
    try:
        member = getattr(obj, name)
        return member if hasattr(member, "Count") else member()
    except Exception:
        return None


def items(group: Any, flag: str, limit: int) -> dict:
    count = read(group, "Count")
    rows = []
    if isinstance(count, int):
        for i in range(1, min(count, limit) + 1):
            try:
                item = group.Item(i)
                rows.append(
                    {
                        "name": str(item.Name),
                        "caption": str(read(item, "Caption", item.Name)),
                        "selected": read(item, flag, None),
                    }
                )
            except Exception as exc:
                LOG.debug("Item unavailable (%s)", type(exc).__name__)
                continue
    complete = (
        len(rows) == count
        and len({r["name"] for r in rows}) == count
        and all(isinstance(r["selected"], bool) for r in rows)
    )
    return {
        "count": count,
        "items": rows,
        "truncated": len(rows) != count,
        "selection_complete": complete,
        "selected": [r["name"] for r in rows if r["selected"]],
    }


def field_info(field: Any, role: str, conventional: bool) -> dict:
    info = {k: read(field, k) for k in ("Name", "Caption", "SourceName", "NumberFormat")}
    if role == "measures":
        info.update(
            aggregation=label(AGG, read(field, "Function")),
            calculation=label(CALC, read(field, "Calculation")),
            base_field=read(field, "BaseField"),
            base_item=read(field, "BaseItem"),
        )
    if role in ("rows", "columns"):
        subs = read(field, "Subtotals")
        if callable(subs):
            try:
                subs = subs()
            except Exception:
                subs = UNKNOWN
        info["subtotals"] = (
            [s for s, enabled in zip(SUBTOTALS, subs) if enabled]
            if isinstance(subs, (list, tuple))
            else UNKNOWN
        )
    if role in ("pages", "rows", "columns"):
        page = role == "pages"
        info.update(
            items(
                collection(field, "PivotItems"),
                "Visible",
                ITEM_LIMIT if page and conventional else ITEM_PREVIEW,
            )
        )
        if page:
            page_item = read(field, "CurrentPage")
            info["current_page"] = (
                page_item
                if isinstance(page_item, str) and page_item != UNKNOWN
                else read(page_item, "Name", read(field, "CurrentPageName"))
            )
            info["multiple"] = read(field, "EnableMultiplePageItems")
            info["all_visible"] = read(field, "AllItemsVisible")
            info["editable"] = bool(
                conventional and info["selection_complete"] and info["count"] and info["Name"] != UNKNOWN
            )
            if info["multiple"] is False and info["all_visible"] is not True:
                if info["current_page"] in [i["name"] for i in info["items"]]:
                    info["selected"] = [info["current_page"]]
                elif info["all_visible"] is False:
                    info["selection_complete"] = False
                    info["editable"] = False
    return info


def pivot_id(sheet: str, name: str) -> str:
    return json.dumps([sheet, name], ensure_ascii=False)


def pivot_info(pt: Any, sheet: str, warnings: list) -> dict:
    name = pt.Name
    cache = collection_cache(pt)
    source = read(cache, "SourceData") if read(cache, "SourceType") == 1 else UNKNOWN
    connection = read(cache, "WorkbookConnection")
    result = {
        "id": pivot_id(sheet, name),
        "name": name,
        "sheet": sheet,
        "cache_index": read(pt, "CacheIndex"),
        "olap": read(cache, "OLAP"),
        "data_model": read(connection, "Type") == 7 if read(connection, "Type") != UNKNOWN else UNKNOWN,
        "source_type": label(
            {1: "Worksheet", 2: "External", 3: "Consolidation", 4: "Scenario", -4148: "PivotTable"},
            read(cache, "SourceType"),
        ),
        "source": source[:512]
        if isinstance(source, str) and read(cache, "SourceType") == 1
        else UNKNOWN,
        "row_grand": read(pt, "RowGrand"),
        "column_grand": read(pt, "ColumnGrand"),
        "slicers": [],
        "annotations": [],
    }
    for key in ("TableRange1", "TableRange2", "DataBodyRange"):
        result[key] = read(read(pt, key), "Address")
    for role, key in (
        ("rows", "RowFields"),
        ("columns", "ColumnFields"),
        ("pages", "PageFields"),
        ("measures", "DataFields"),
        ("hidden", "HiddenFields"),
    ):
        fields = collection(pt, key)
        result[role] = []
        result[role + "_count"] = read(fields, "Count")
        for field in objects(fields, warnings, f"{name} {role}", FIELD_LIMIT):
            try:
                result[role].append(field_info(field, role, result["olap"] is False))
            except Exception as exc:
                warnings.append(f"{name} could not inspect a {role} field ({type(exc).__name__}).")
    return result


def collection_cache(pt: Any) -> Any:
    try:
        return pt.PivotCache()
    except Exception:
        return None


def slicer_info(cache: Any, warnings: list) -> dict:
    name = cache.Name
    olap = read(cache, "OLAP")
    kind = label({1: "Slicer", 2: "Timeline"}, read(cache, "SlicerCacheType"))
    links = read(cache, "PivotTables", None)
    result = {
        "name": name,
        "source": read(cache, "SourceName"),
        "type": kind,
        "olap": olap,
        "cleared": read(cache, "FilterCleared"),
        "controls": [],
        "pivots": [],
        "control_count": read(read(cache, "Slicers"), "Count"),
    }
    for pt in objects(links, warnings, name + " connections"):
        try:
            result["pivots"].append(pivot_id(pt.Parent.Name, pt.Name))
        except Exception:
            warnings.append(f"{name} has an unidentified connection.")
    for control in objects(read(cache, "Slicers"), warnings, name + " controls"):
        result["controls"].append(
            {
                "name": read(control, "Name"),
                "caption": read(control, "Caption"),
                "sheet": read(read(read(control, "Shape"), "Parent"), "Name"),
            }
        )
    result["caption"] = result["controls"][0]["caption"] if result["controls"] else name
    if kind == "Timeline":
        state = read(cache, "TimelineState")
        result["period"] = [read(state, k) for k in ("StartDate", "EndDate")]
    if olap is True:
        result["levels"] = [
            {"name": read(level, "Name"), **items(read(level, "SlicerItems"), "Selected", ITEM_PREVIEW)}
            for level in objects(read(cache, "SlicerCacheLevels"), warnings, name + " levels", 20)
        ]
    result.update(items(read(cache, "SlicerItems"), "Selected", ITEM_LIMIT if olap is False else 0))
    result["editable"] = bool(
        kind == "Slicer"
        and olap is False
        and result["selection_complete"]
        and result["count"]
        and result["pivots"]
        and len(result["pivots"]) == read(links, "Count")
    )
    return result


# Bounded range reads and semantic PivotCell identities
def block(sheet: Any, row: int, col: int, height: int, width: int) -> Any:
    cells = sheet.Cells
    return sheet.Range(cells.Item(row, col), cells.Item(row + height - 1, col + width - 1))


def matrix(area: Any) -> list:
    values = area.Value2
    if not isinstance(values, (list, tuple)):
        return [[values]]
    return [list(row) for row in values]


def short(value: Any) -> Any:
    return value[:256] + "…" if isinstance(value, str) and len(value) > 256 else value


def axis(pc: Any, side: str) -> dict:
    line = read(read(pc, "Pivot" + side + "Line"), "LineType")
    group = getattr(pc, side + "Items")
    path = []
    for i in range(1, group.Count + 1):
        item = group.Item(i)
        path.append([item.Parent.Name, item.Name])
    return {
        "line": label({0: "Regular", 1: "Subtotal", 2: "Grand total", 3: "Blank"}, line),
        "path": path,
    }


def preview(pt: Any, size: tuple[int, int] = PREVIEW) -> dict:
    area = pt.TableRange1
    height, width = area.Rows.Count, area.Columns.Count
    h, w = min(size[0], height), min(size[1], width)
    region = block(pt.Parent, area.Row, area.Column, h, w)
    values = matrix(region)
    cells = region.Cells
    display, details = [], []
    row_paths, col_paths = {}, {}
    missing = 0
    for r, row in enumerate(values, 1):
        line = []
        for c, value in enumerate(row, 1):
            cell = cells.Item(r, c)
            text = read(cell, "Text", "" if value is None else str(value))
            fmt = read(cell, "NumberFormat")
            pc = read(cell, "PivotCell", None)
            code = read(pc, "PivotCellType", -1)
            kind = CELL[code] if isinstance(code, int) and 0 <= code < len(CELL) else UNKNOWN
            detail = {"r": r, "c": c, "type": kind, "format": fmt, "value": short(value)}
            if read(cell, "MergeCells", False):
                merged = cell.MergeArea
                detail["merge"] = merged.Address
                if value is None:
                    text = merged.Cells.Item(1, 1).Text
            # Excel error variants may be returned as signed HRESULT integers.
            if (
                isinstance(value, int)
                and 0x800A0000 <= (value & 0xFFFFFFFF) <= 0x800AFFFF
                and str(text).startswith("#")
            ):
                detail["error"] = text
            if code == 0 and type(value) in (float, int) and "error" not in detail:
                try:
                    if r not in row_paths:
                        row_paths[r] = axis(pc, "Row")
                    if c not in col_paths:
                        col_paths[c] = axis(pc, "Column")
                    detail.update(row=row_paths[r], column=col_paths[c], measure=pc.DataField.Name)
                except Exception:
                    missing += 1
            line.append(short(str(text)))
            details.append(detail)
        display.append(line)
    return {
        "display": display,
        "cells": details,
        "shape": [height, width],
        "limit": list(size),
        "truncated": height > h or width > w,
        "unmatched_numeric_cells": missing,
    }


def annotations(pt: Any) -> list:
    area, sheet = pt.TableRange2, pt.Parent
    r, c = area.Row, area.Column
    h, w = area.Rows.Count, area.Columns.Count
    strips = [
        (max(1, r - 3), c, min(3, r - 1), min(w, 14)),
        (r + h, c, min(3, 1048577 - r - h), min(w, 14)),
        (r, c + w, min(h, 12), min(4, 16385 - c - w)),
        (r, max(1, c - 3), min(h, 12), min(3, c - 1)),
    ]
    notes = []
    for top, left, rows, cols in strips:
        if rows <= 0 or cols <= 0:
            continue
        for i, line in enumerate(matrix(block(sheet, top, left, rows, cols))):
            for j, value in enumerate(line):
                if isinstance(value, str) and value.strip():
                    notes.append({"row": top + i, "column": left + j, "text": short(value)})
    return notes[:20]


def differences(before: dict, after: dict) -> list:
    def index(view):
        found = {}
        for cell in view.get("cells", []):
            if not cell.get("measure") or type(cell["value"]) not in (int, float):
                continue
            axes = [cell["row"], cell["column"]]
            if any(a["line"] not in ("Regular", "Grand total", "Subtotal") for a in axes):
                continue
            key = json.dumps([cell["measure"], *axes], sort_keys=True)
            found[key] = None if key in found else cell
        return found

    original, filtered = index(before), index(after)
    rows = []
    for key, a in original.items():
        b = filtered.get(key)
        if not a or not b:
            continue

        def percent(cell):
            return "%" in re.sub(r'"[^"]*"|\\.', "", str(cell["format"]))

        if percent(a) != percent(b):
            continue

        def describe(side):
            chain = " / ".join(f"{k} = {v}" for k, v in side["path"])
            return chain if side["line"] == "Regular" else f"{chain} ({side['line']})"

        rows.append(
            {
                "Measure": a["measure"],
                "Row": describe(a["row"]),
                "Column": describe(a["column"]),
                "Before": a["value"],
                "After": b["value"],
                "Change": (b["value"] - a["value"]) * (100 if percent(a) else 1),
                "Unit": "percentage points" if percent(a) else "value",
            }
        )
    return rows


def sheet_info(sheet: Any, warnings: list) -> dict:
    used = sheet.UsedRange
    rows, cols = used.Rows.Count, used.Columns.Count
    sample = matrix(block(sheet, used.Row, used.Column, min(rows, 8), min(cols, 10)))
    tables = [read(t, "Name") for t in objects(read(sheet, "ListObjects"), warnings, "Tables", 100)]
    count = sheet.PivotTables().Count
    density = sum(v is not None for line in sample for v in line) / (len(sample) * len(sample[0]))
    if count and tables:
        category, reason = "Mixed content", "Contains both PivotTables and structured tables."
    elif count:
        category, reason = "Pivot report", "Contains native PivotTables."
    elif tables or (rows >= 20 and density >= 0.65):
        category, reason = "Potential raw data", "Structured table or dense sample across a tall range."
    elif density:
        category, reason = "Formatted summary report", "Small or sparse populated sample."
    else:
        category, reason = "Empty or unknown", "Top-left sample is empty."
    return {
        "name": sheet.Name,
        "visibility": label(
            {-1: "Visible", 0: "Hidden", 2: "Very hidden", True: "Visible"}, sheet.Visible
        ),
        "used_range": used.Address,
        "rows": rows,
        "columns": cols,
        "tables": tables,
        "pivots": count,
        "classification": category,
        "reason": reason,
        "preview": [[short(v) for v in line] for line in sample],
        "truncated": rows > 8 or cols > 10,
    }


# CSV files are flat text. Stream rows without invoking Excel or evaluating formulas.
class UploadReader(io.RawIOBase):
    def __init__(self, data: memoryview):
        self.data = data
        self.position = 0

    def readable(self) -> bool:
        return True

    def readinto(self, buffer: bytearray) -> int:
        part = self.data[self.position : self.position + len(buffer)]
        buffer[: len(part)] = part
        self.position += len(part)
        return len(part)


def inspect_csv(
    data: memoryview,
    filename: str,
    progress=lambda fraction, message: None,
    *,
    delimiter: str | None = None,
    header: bool = True,
    encoding: str | None = None,
) -> dict:
    prefix = bytes(data[:4])
    if prefix.startswith((b"PK\x03\x04", b"\xd0\xcf\x11\xe0")):
        raise ValueError("This looks like a workbook. Save it as .xlsx or export a CSV from Excel.")
    if encoding is None:
        encoding = "utf-16" if prefix.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
        try:
            return inspect_csv(
                data, filename, progress, delimiter=delimiter, header=header, encoding=encoding
            )
        except UnicodeDecodeError:
            if encoding == "utf-16" or prefix.startswith(b"\xef\xbb\xbf"):
                raise
            return inspect_csv(
                data, filename, progress, delimiter=delimiter, header=header, encoding="cp1252"
            )

    raw = UploadReader(data)
    preview = []
    headings = None
    clipped = False
    width = count = uneven = 0
    warnings = []
    with io.TextIOWrapper(io.BufferedReader(raw), encoding=encoding, newline="") as stream:
        first = stream.readline(1_048_576)
        if len(first) == 1_048_576 and not first.endswith(("\r", "\n")):
            raise ValueError("First CSV line exceeds the supported one-million-character limit.")
        if "\x00" in first:
            raise ValueError("Unexpected binary data. Check the encoding or export as CSV UTF-8.")
        if len(first.rstrip("\r\n")) == 5 and first[:4].lower() == "sep=" and first[4] in ",;\t|":
            delimiter = delimiter or first[4]
        else:
            stream = chain([first], stream)
        if not delimiter:
            sample = []
            for line in stream:
                sample.append(line)
                if len(sample) >= 20 or sum(map(len, sample)) >= 65536:
                    break
            try:
                delimiter = csv.Sniffer().sniff("".join(sample)[:65536], delimiters=",;\t|").delimiter
            except csv.Error:
                line = next((line for line in sample if line.strip()), "")
                delimiter = max(",;\t|", key=lambda d: len(next(csv.reader([line], delimiter=d), [])))
            stream = chain(sample, stream)
        reader = csv.reader(stream, delimiter=delimiter, strict=True)
        try:
            for row in reader:
                if not row:
                    continue
                if count < 50:
                    clipped |= len(row) > 40 or any(len(v) > 256 for v in row[:40])
                if not width:
                    width = len(row)
                    if header:
                        headings = [short(v) for v in row[:40]]
                        continue
                count += 1
                uneven += len(row) != width
                if count <= 50:
                    preview.append([short(v) for v in row[:40]])
                if count % 50000 == 0:
                    progress(raw.position / len(data), f"Read {count:,} CSV records…")
        except csv.Error as exc:
            raise ValueError(
                f"CSV parsing failed near line {reader.line_num}. Check delimiter and quotes. {exc}"
            ) from exc
    if not width:
        raise ValueError("No CSV records found.")
    if uneven:
        warnings.append(f"{uneven:,} records differ from the first row's width. Check the delimiter.")
    if width == 1:
        warnings.append("Only one column detected. Check the delimiter if you expected more.")
    if encoding == "cp1252":
        warnings.append("Reading as Windows-1252. Check accented characters in the preview.")
    return {
        "format": "CSV",
        "filename": filename,
        "bytes": len(data),
        "encoding": encoding,
        "delimiter": delimiter,
        "header": headings,
        "records": count,
        "columns": width,
        "preview": preview,
        "warnings": warnings,
        "truncated": count > 50 or clipped,
        "limits": {"rows": 50, "columns": 40, "characters_per_cell": 256},
        "unsupported": ["Native PivotTables", "Slicers", "Report filters"],
    }


def inspect(data: memoryview, filename: str, progress=lambda fraction, message: None) -> dict:
    warnings = []
    with workbook(data) as book:
        sheets, pivots, slicers = [], {}, {}
        count = book.Worksheets.Count
        calculate(book.Application)
        for i, sheet in enumerate(objects(book.Worksheets, warnings, "Worksheets")):
            progress((i + 1) / (count + 2), f"Inspecting worksheet {i + 1} of {count}")
            try:
                sheets.append(sheet_info(sheet, warnings))
            except Exception as exc:
                sheets.append({"name": sheet.Name, "classification": "Empty or unknown"})
                warnings.append(f"{sheet.Name} summary unavailable ({type(exc).__name__}).")
            for pt in objects(collection(sheet, "PivotTables"), warnings, sheet.Name + " PivotTables"):
                try:
                    info = pivot_info(pt, sheet.Name, warnings)
                    pivots[info["id"]] = info
                    info["preview"] = preview(pt, PREVIEW if len(pivots) == 1 else (7, 7))
                    info["annotations"] = annotations(pt)
                except Exception as exc:
                    warnings.append(
                        f"{sheet.Name} / {read(pt, 'Name')} incomplete ({type(exc).__name__})."
                    )
        progress((count + 1) / (count + 2), "Checking slicer connections")
        caches = read(book, "SlicerCaches")
        for cache in objects(caches, warnings, "Slicer caches"):
            try:
                entry = slicer_info(cache, warnings)
                slicers[entry["name"]] = entry
                for key in entry["pivots"]:
                    if key in pivots:
                        pivots[key]["slicers"].append(entry["name"])
            except Exception as exc:
                warnings.append(f"Slicer inspection incomplete ({type(exc).__name__}).")
        names = []
        for named in objects(read(book, "Names"), warnings, "Named ranges", 100):
            target = read(named, "RefersToRange", None)
            if target is not None:
                names.append(
                    [read(named, "Name"), read(read(target, "Parent"), "Name"), read(target, "Address")]
                )
        counts = [s["control_count"] for s in slicers.values()]
        result = {
            "filename": filename,
            "bytes": len(data),
            "worksheets": count,
            "sheets": sheets,
            "pivots": pivots,
            "slicers": slicers,
            "cache_count": read(caches, "Count"),
            "controls": sum(counts)
            if len(counts) == read(caches, "Count") and all(isinstance(n, int) for n in counts)
            else UNKNOWN,
            "named_ranges": names,
            "warnings": warnings,
            "operations": ["Select one", "Select several", "Clear / select all", "Reset"],
            "unsupported": [
                "Timeline and OLAP editing",
                "Incomplete or oversized item lists",
                "External data refresh",
            ],
            "limits": {
                "item_preview": ITEM_PREVIEW,
                "filter_items": ITEM_LIMIT,
                "text_chars": 256,
                "fields_per_role": FIELD_LIMIT,
            },
        }
    return clean(result)


def context_json(report: dict) -> str:
    # Keep the operational inventory intact even if the AI export needs clipping.
    def encode(obj):
        return json.dumps(obj, allow_nan=False, ensure_ascii=False)

    raw = encode(report)
    if len(raw.encode()) <= CONTEXT_BYTES:
        return raw
    if report.get("format") == "CSV":
        reduced = dict(report, truncated=True, preview=list(report["preview"]))
        while reduced["preview"] and len(encode(reduced).encode()) > CONTEXT_BYTES:
            reduced["preview"].pop()
        return encode(reduced)
    reduced = {
        k: report[k]
        for k in (
            "filename",
            "bytes",
            "worksheets",
            "cache_count",
            "controls",
            "operations",
            "unsupported",
            "limits",
        )
    }
    reduced["truncated"] = True
    for key in ("warnings", "sheets", "pivots", "slicers", "named_ranges"):
        entries = report[key]
        reduced[key] = []
        remaining = CONTEXT_BYTES // 6
        for entry in entries.values() if isinstance(entries, dict) else entries:
            remaining -= len(encode(entry).encode()) + 2
            if remaining < 0:
                break
            reduced[key].append(entry)
    return encode(reduced)


# Filter experiments. An omitted control always retains its workbook setting.
def controls(report: dict, key: str) -> dict:
    pt = report["pivots"][key]
    return {
        **{"s:" + n: report["slicers"][n] for n in pt["slicers"]},
        **{"p:" + f["Name"]: f for f in pt["pages"] if isinstance(f["Name"], str)},
    }


def set_flags(group: Any, flag: str, wanted: set[str]) -> None:
    if not wanted or not 0 < group.Count <= ITEM_LIMIT:
        raise ValueError("Choose at least one item within the supported limit.")
    names = {str(group.Item(i).Name): i for i in range(1, group.Count + 1)}
    if len(names) != group.Count or not wanted <= names.keys():
        raise ValueError("Some Excel items are missing or ambiguous.")
    # Resolve by current name if Excel reorders the collection during updates.
    for enabled in (True, False):
        for name, i in names.items():
            if (name in wanted) != enabled:
                continue
            item = group.Item(i)
            if str(item.Name) != name:
                item = group.Item(name)
                if str(item.Name) != name:
                    raise ValueError("Excel reordered an ambiguous item.")
            if getattr(item, flag) != enabled:
                setattr(item, flag, enabled)


def apply_control(target: Any, slicer: bool, wanted: set[str], all_names: set[str]) -> None:
    if not wanted or not wanted <= all_names:
        raise ValueError("A selection is empty or unavailable.")
    if slicer:
        if target.OLAP or target.SlicerCacheType != 1:
            raise ValueError("Only conventional slicers can be edited.")
        if wanted == all_names:
            target.ClearManualFilter()
        else:
            set_flags(target.SlicerItems, "Selected", wanted)
    else:
        if wanted == all_names:
            target.ClearAllFilters()
        elif len(wanted) == 1:
            target.EnableMultiplePageItems = False
            target.CurrentPage = next(iter(wanted))
        else:
            target.EnableMultiplePageItems = True
            set_flags(collection(target, "PivotItems"), "Visible", wanted)


def verify_control(target: Any, slicer: bool, wanted: set[str], all_names: set[str]) -> list:
    if slicer:
        status = items(target.SlicerItems, "Selected", ITEM_LIMIT)
    else:
        status = field_info(target, "pages", True)
    if not slicer and len(wanted) == 1 and wanted != all_names:
        if (
            status["multiple"] is not False
            or status["current_page"] not in wanted
            or status["all_visible"] is True
        ):
            raise ValueError("Excel could not confirm the single report filter selection.")
    if not status["selection_complete"] or {i["name"] for i in status["items"]} != all_names:
        raise ValueError("Excel could not confirm the complete item list.")
    if wanted == all_names and not slicer and status["all_visible"] is False:
        raise ValueError("The report filter is still active.")
    if set(status["selected"]) != wanted:
        raise ValueError(
            "Excel returned a different selection. Check linked filters and item availability."
        )
    return status["selected"]


def experiment(data: memoryview, report: dict, key: str, changes: dict) -> dict:
    start = time.monotonic()
    info = report["pivots"][key]
    available = controls(report, key)
    affected = {key}
    verified = {}
    linked = {}
    with workbook(data) as book:
        sheet = book.Worksheets.Item(info["sheet"])
        pt = sheet.PivotTables(info["name"])
        calculate(book.Application)
        before = preview(pt)
        targets = {}
        for code, selection in changes.items():
            config = available[code]
            if not config["editable"]:
                raise ValueError("This filter is inspection-only.")
            slicer = code.startswith("s:")
            if slicer:
                target = book.SlicerCaches.Item(code[2:])
                affected.update(config["pivots"])
            else:
                target = pt.PivotFields(code[2:])
                if pt.PivotCache().OLAP or target.Orientation != 3:
                    raise ValueError("This field is not a conventional page filter.")
            params = (target, slicer, set(selection), {i["name"] for i in config["items"]})
            apply_control(*params)
            targets[code] = params
        if changes:
            calculate(book.Application)
            for code, params in targets.items():
                verified[code] = verify_control(*params)
        after = preview(pt) if changes else before
        # Report linked changes too, including fields affected by slicer propagation.
        active = {}
        for code, config in available.items():
            if code in verified:
                active[code] = verified[code]
            elif config["editable"]:
                if code.startswith("s:"):
                    current = items(book.SlicerCaches.Item(code[2:]).SlicerItems, "Selected", ITEM_LIMIT)
                else:
                    current = field_info(pt.PivotFields(code[2:]), "pages", True)
                active[code] = current["selected"] if current["selection_complete"] else UNKNOWN
                if (
                    code.startswith("s:")
                    and active[code] != UNKNOWN
                    and set(active[code]) != set(config["selected"])
                ):
                    affected.update(config["pivots"])
            else:
                active[code] = UNKNOWN
        # Read shared results before the unsaved, dedicated instance closes.
        for other in sorted(affected - {key})[:8]:
            sheet_name, pivot_name = json.loads(other)
            try:
                other_pt = book.Worksheets.Item(sheet_name).PivotTables(pivot_name)
                linked[other] = preview(other_pt, (8, 8))
            except Exception as exc:
                LOG.debug("Linked preview unavailable (%s)", type(exc).__name__)
                linked[other] = None
    return clean(
        {
            "linked": linked,
            "before": before,
            "after": after,
            "verified": verified,
            "active": active,
            "affected": sorted(affected),
            "seconds": time.monotonic() - start,
        }
    )
