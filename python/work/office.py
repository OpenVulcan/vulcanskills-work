"""Read PDF and XLSX files through fixed managed-runtime handlers.
通过固定的受管运行时处理器读取 PDF 与 XLSX 文件。
"""

from contextlib import closing
from datetime import date, datetime, time, timedelta
from io import BytesIO

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from pypdf import PdfReader

from work.batch import operation
from work.local_files import read_local_file, read_office_zip
from work.xlsx_regions import annotate_cells
from work.pdf_order import pdf_page_text
from work.text_pages import document_text, select_items, single_item_offset, slice_text

# Limit structural results without concealing that additional items exist.
# 限制结构化结果数量，并显式报告还有其他条目。
MAX_LIST_ITEMS = 100
# Limit both page count and retained text per page.
# 同时限制页数和每页保留的文本量。
MAX_PDF_PAGES = 10
# Limit both cell count and retained text per cell.
# 同时限制单元格数量和每个单元格保留的文本量。
MAX_XLSX_CELLS = 100
MAX_XLSX_RANGES = 10
MAX_XLSX_REQUEST_CELLS = MAX_XLSX_CELLS * MAX_XLSX_RANGES
MAX_XLSX_WORKBOOKS = 10
# Limit the text retained for an individual cell value or formula.
# 限制单个单元格值或公式保留的文本量。
MAX_XLSX_CELL_CHARS = 160


def open_pdf(path: str) -> PdfReader:
    """Open the PDF at path and return a reader for an unencrypted document.
    打开 path 指向的 PDF，返回未加密文档的读取器。
    """
    # Work from an in-memory snapshot so the source is closed before parsing.
    # 对内存快照进行解析，确保解析前已关闭源文件。
    reader = PdfReader(BytesIO(read_local_file(path, ".pdf")))
    if reader.is_encrypted:
        raise ValueError("Encrypted PDF files are unsupported.")
    return reader


def pdf_fields(reader: PdfReader) -> dict:
    # A form's namespace nodes have no field type and cannot be filled.
    # 表单的分组节点没有字段类型，不能作为可填写字段返回。
    return {name: field for name, field in (reader.get_fields() or {}).items() if "/FT" in field}


def form_value(field):
    value = field.get("/V")
    return ([str(part) for part in value] if isinstance(value, list)
            else str(value) if isinstance(value, str) else None)


def pdf_inspect(args: dict, _context: dict) -> dict:
    """Return the PDF page count and bounded AcroForm field names from args.path.
    返回 args.path 指定 PDF 的总页数和限定数量的 AcroForm 字段名。
    """
    reader = open_pdf(args["path"])
    return {"page_count": len(reader.pages), **_pdf_field_data(reader, args)}


def _pdf_field_data(reader: PdfReader, args: dict) -> dict:
    # AcroForm fields belong to the whole document, even for a partial text selection.
    # 即使仅读取部分页面的正文，表单字段仍按整份文档返回。
    include_values = args.get("include_values", False)
    if not isinstance(include_values, bool):
        raise ValueError("include_values must be a boolean.")
    fields = pdf_fields(reader)
    names, next_field = select_items(
        list(fields), args.get("start_field", 1), args.get("limit", MAX_LIST_ITEMS), MAX_LIST_ITEMS,
    )
    # Fields expose their editable type and accepted button or choice states.
    # 字段提供可编辑类型，以及可接受的按钮或选项状态。
    details = []
    for name in names:
        field = fields[name]
        item = {"name": name, "type": str(field.get("/FT", "")), "read_only": bool(int(field.get("/Ff", 0)) & 1)}
        if "/_States_" in field:
            item["states"] = [str(value) for value in field["/_States_"]]
        if include_values:
            item["value"] = form_value(field)
        details.append(item)
    return {
        "field_count": len(fields),
        "fields": details,
        "field_names": names,
        "fields_truncated": next_field is not None,
        "next_field": next_field,
    }


def pdf_extract_text(args: dict, _context: dict) -> dict:
    """Extract bounded text from the inclusive one-based page range in args.
    提取 args 中一基且端点包含的页码范围内的限定长度文本。
    """
    return read_pdf_pages(args, with_fields=False)


def read_pdf_pages(args: dict, *, with_fields: bool) -> dict:
    # Validate range size before parsing and document bounds after opening.
    # 解析前验证范围大小，打开后验证文档页数边界。
    start_page, end_page = args["start_page"], args["end_page"]
    if not 1 <= start_page <= end_page < start_page + MAX_PDF_PAGES:
        raise ValueError("Specify an ascending range of one to ten PDF pages.")
    # A text offset refers to one exact page in the document.
    # 文本偏移对应文档中一张确定的页。
    offset = single_item_offset(args.get("text_offset", 0), end_page - start_page + 1)
    # Resolve the page count once for both validation and the returned metadata.
    # 页数只计算一次，供校验和返回元数据共用。
    reader = open_pdf(args["path"])
    page_count = len(reader.pages)
    if end_page > page_count:
        raise ValueError(f"Requested PDF page {end_page}, but the document has {page_count} pages.")

    # Retain the original numbering and report truncation per returned page.
    # 保留原始页码，并逐页报告是否截断。
    pages = []
    notices = {}
    for page_number in range(start_page, end_page + 1):
        # Convert one-based user page numbers to zero-based parser indices.
        # 将用户的一基页码转换为解析器的零基索引。
        page_text = pdf_page_text(reader.pages[page_number - 1], page_number, notices)
        pages.append({
            "page": page_number,
            **document_text(page_text, offset),
        })
    result = {"page_count": page_count, **notices, "pages": pages}
    if with_fields:
        result.update(_pdf_field_data(reader, args))
    return result


def list_sheets(path: str, start: int, limit: int) -> dict:
    """Return worksheet names and visibility without loading worksheet cell data.
    返回工作表名称与可见性，无需加载工作表中的单元格数据。
    """
    with closing(load_workbook(BytesIO(read_office_zip(path, ".xlsx")), read_only=True, keep_links=False)) as workbook:
        # Worksheets exclude chart-only sheets, which have no cell ranges.
        # 工作表列表排除没有单元格范围的图表工作表。
        worksheets = workbook.worksheets
        selected, next_sheet = select_items(worksheets, start, limit, MAX_LIST_ITEMS)
        return {
            "sheet_count": len(worksheets),
            "sheets": [{"name": sheet.title, "visibility": sheet.sheet_state} for sheet in selected],
            "sheets_truncated": next_sheet is not None,
            "next_sheet": next_sheet,
        }


def xlsx_list_sheets(args: dict, _context: dict) -> dict:
    if "paths" not in args:
        return list_sheets(args["path"], args.get("start_sheet", 1), args.get("limit", MAX_LIST_ITEMS))
    paths = args["paths"]
    if len(args) != 1 or not isinstance(paths, list) or not 1 <= len(paths) <= MAX_XLSX_WORKBOOKS or (
        not all(isinstance(path, str) and path for path in paths) or len(set(paths)) != len(paths)
    ):
        raise ValueError(f"Use paths alone with up to {MAX_XLSX_WORKBOOKS} distinct workbook paths.")
    # Bound the whole response and finish one workbook before opening the next.
    # 限制整批返回量，每份工作簿读完关闭后再打开下一份。
    limit = MAX_LIST_ITEMS // len(paths)
    workbooks = []
    for index, path in enumerate(paths, 1):
        with operation(f"Workbook {index}"):
            workbooks.append({"path": path, **list_sheets(path, 1, limit)})
    return {"workbooks": workbooks}


def cell_value(value: object, offset: int) -> tuple[object, int | None]:
    """Return a JSON-compatible cell value and the next offset for string values.
    返回兼容 JSON 的单元格值，字符串有剩余时返回续读偏移。
    """
    if isinstance(value, (date, datetime, time)):
        return value.isoformat(), None
    if isinstance(value, timedelta):
        return {"seconds": value.total_seconds()}, None
    if isinstance(value, str):
        return slice_text(value, offset, MAX_XLSX_CELL_CHARS)
    return value, None


def serialize_cell(cell: object, cached_cell: object, address: str, offset: int) -> dict:
    """Combine source and cached cells at address without recalculating a formula.
    合并 address 处的源单元格与缓存单元格，无需重算公式。
    """
    if cell is None or cell.data_type != "f":
        # Missing worksheet rows are represented as blank cells with their original addresses.
        # 缺失的工作表行表示为保留原地址的空白单元格。
        value, next_value_offset = cell_value(cell.value if cell is not None else None, offset)
        if value is None:
            return {"address": address, "value": None}
        return {
            "address": address,
            "kind": "value",
            "type": cell.data_type if value is not None else None,
            "value": value,
            "value_truncated": next_value_offset is not None,
            "next_value_offset": next_value_offset,
        }

    # Some workbook formula types carry structured metadata rather than a string.
    # 部分工作簿公式类型携带结构化元数据，且没有普通公式字符串。
    formula = cell.value
    formula_kind = "standard"
    if isinstance(formula, ArrayFormula):
        formula_kind = "array"
        formula = formula.text
    elif isinstance(formula, DataTableFormula):
        formula_kind = "data_table"
        formula = None
    # Keep formula display and the stored result independently bounded.
    # 分别限制公式正文与工作簿中保存的结果。
    formula_text, next_formula_offset = cell_value(formula, offset)
    cached_value, next_cached_value_offset = cell_value(cached_cell.value, offset)
    return {
        "address": address,
        "kind": "formula",
        "formula_kind": formula_kind,
        "formula": formula_text,
        "formula_truncated": next_formula_offset is not None,
        "next_formula_offset": next_formula_offset,
        "cached_type": cached_cell.data_type if cached_value is not None else None,
        "cached_value": cached_value,
        "cached_value_truncated": next_cached_value_offset is not None,
        "next_cached_value_offset": next_cached_value_offset,
    }


def read_cells(formulas, cached, sheet_name, bounds, offset):
    first_col, first_row, last_col, last_row = bounds
    # Do not trust stale worksheet dimensions when the caller provides exact bounds.
    # 调用方提供了精确范围，此时无需依赖可能过时的工作表维度。
    bounds = {"min_row": first_row, "max_row": last_row, "min_col": first_col, "max_col": last_col}
    formula_rows = formulas[sheet_name].iter_rows(**bounds)
    cache_rows = cached[sheet_name].iter_rows(**bounds)
    # openpyxl may stop at the last stored row even when max_row is supplied.
    # 即使传入 max_row，openpyxl 也可能在最后一条已存储行停止迭代。
    row_pairs = zip(formula_rows, cache_rows, strict=True)
    empty_row = (None,) * (last_col - first_col + 1)
    # Pad to the requested rectangle so an empty selection has the same shape as a populated one.
    # 补全到请求的矩形范围，使空范围和有数据的范围具有相同形状。
    # Flush bounded batches without restarting the worksheet XML reader at each boundary.
    # 分批返回，跨批次继续使用原工作表 XML 流，避免从头扫描。
    cells = []
    for row in range(first_row, last_row + 1):
        # Both readers share the same snapshot and use the same row and column limits.
        # 两个读取器共用同一快照，且使用相同的行列边界。
        formula_row, cache_row = next(row_pairs, (empty_row, empty_row))
        for column, (cell, cached_cell) in enumerate(zip(formula_row, cache_row, strict=True), first_col):
            cells.append(serialize_cell(cell, cached_cell, f"{get_column_letter(column)}{row}", offset))
            if len(cells) == MAX_XLSX_CELLS:
                yield cells
                cells = []
    if cells:
        yield cells


def read_ranges(path, ranges):
    if not 1 <= len(ranges) <= MAX_XLSX_RANGES:
        raise ValueError(f"Provide one to {MAX_XLSX_RANGES} ranges.")
    plan = []
    total = 0
    for index, item in enumerate(ranges, 1):
        with operation(f"Range {index}"):
            ref = item["range"].upper()
            bounds = range_boundaries(ref)
            left, top, right, bottom = bounds
            if None in bounds or not (1 <= left <= right <= 16384 and 1 <= top <= bottom <= 1048576):
                raise ValueError("Cell range must be ascending and inside the Excel grid.")
            count = (right - left + 1) * (bottom - top + 1)
            total += count
            if total > MAX_XLSX_REQUEST_CELLS:
                raise ValueError(
                    f"Selections through this range cover {total} cells (limit {MAX_XLSX_REQUEST_CELLS} per workbook). "
                    "Use smaller, non-overlapping ranges without blank padding.")
            plan.append((item["sheet"], ref, bounds, single_item_offset(item.get("text_offset", 0), count)))

    # Share one file snapshot and both workbook views. Scan formula anchors once per sheet.
    # 同一批次共用原文件快照及公式、缓存视图，每个表只扫描一次公式锚点。
    content = read_office_zip(path, ".xlsx")
    results = []
    by_sheet = {}
    with (
        closing(load_workbook(BytesIO(content), read_only=True, keep_links=False)) as formulas,
        closing(load_workbook(BytesIO(content), read_only=True, keep_links=False, data_only=True)) as cached,
    ):
        sheets = [sheet.title for sheet in formulas.worksheets]
        for index, (sheet, _, _, _) in enumerate(plan, 1):
            if sheet not in sheets:
                available = ", ".join(repr(name) for name in sheets[:MAX_XLSX_RANGES])
                more = " For the remaining sheets use xlsx_list_sheets." if len(sheets) > MAX_XLSX_RANGES else ""
                raise ValueError(f"Range {index}: Unknown worksheet: {sheet!r}. "
                                 f"Sheets in this workbook: {available}.{more} "
                                 "Map other files separately with xlsx_list_sheets(paths).")
        for index, (sheet, ref, bounds, offset) in enumerate(plan, 1):
            with operation(f"Range {index}"):
                # Reuse covered cells only within this file snapshot. Keep each requested rectangle in order.
                # 仅在本次文件快照内复用已覆盖的单元格，按原顺序返回每个选区。
                covered = by_sheet.setdefault(sheet, {})
                left, top, right, bottom = bounds
                keys = [(f"{get_column_letter(col)}{row}", offset)
                        for row in range(top, bottom + 1) for col in range(left, right + 1)]
                if not all(key in covered for key in keys):
                    for batch in read_cells(formulas, cached, sheet, bounds, offset):
                        for cell in batch:
                            covered.setdefault((cell["address"], offset), cell)
                cells = [covered[key] for key in keys]
                results.append({"sheet": sheet, "range": ref, "cells": cells})
    for sheet, covered in by_sheet.items():
        annotate_cells(content, sheet, covered.values())
    return results


def xlsx_read_range(args: dict, _context: dict) -> dict:
    return read_ranges(args["path"], [args])[0]


def xlsx_read_ranges(args: dict, _context: dict) -> dict:
    return {"ranges": read_ranges(args["path"], args["ranges"])}
