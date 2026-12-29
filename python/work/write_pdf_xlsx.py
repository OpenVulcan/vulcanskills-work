"""Create PDF page collections and write cells into new workbook copies.
创建 PDF 页面集合，并将单元格写入新的工作簿副本。
"""

from contextlib import closing
from math import isfinite
from re import fullmatch, search

from openpyxl import Workbook
from openpyxl.utils.cell import coordinate_to_tuple
from pypdf import PdfWriter
from pypdf.generic import NameObject, TextStringObject

from work.office import form_value, open_pdf, pdf_fields, MAX_LIST_ITEMS
from work.batch import operation
from work.output_files import stage_receipt, work_destination, write_new_file
from work.xlsx_package import write_workbook_copy

# Keep each call bounded regardless of which host validates the schema.
# 无论由哪个宿主校验 Schema，都限制每次调用的规模。
MAX_PDF_SOURCES = 10
MAX_COMPOSE_PAGES = 500
MAX_CELL_UPDATES = 100


def separate_pdf_forms(readers: list) -> dict:
    # pypdf matches both the qualified name and the short /T when filling a form.
    # pypdf 填写表单时既匹配全名也匹配短名 /T，冲突双方都需要分组。
    prefixes = {}
    owners = {}
    conflicts = set()
    for index, reader in enumerate(readers, 1):
        for name, field in (reader.get_fields() or {}).items():
            for key in (name, field.get("/T")):
                if key:
                    owner = owners.setdefault(key, index)
                    if owner != index:
                        conflicts.update((owner, index))
    roots = {key.split(".", 1)[0] for key in owners}
    for index in sorted(conflicts):
        reader = readers[index - 1]
        prefix = f"source_{index}"
        while prefix in roots:
            prefix += "_"
        # Mapping names override the parent hierarchy during lookup.
        # 映射名优先于父级路径，因此也需要带上同一前缀。
        for field in (reader.get_fields() or {}).values():
            if "/TM" in field:
                field.indirect_reference.get_object()[NameObject("/TM")] = TextStringObject(prefix + "." + field["/TM"])
        if reader.add_form_topname(prefix) is None:
            raise ValueError("Cannot separate conflicting PDF form fields.")
        prefixes[index] = prefix + "."
    return prefixes


def pdf_compose(args: dict, context: dict) -> dict:
    """Write a new PDF from the ordered source files or inclusive page ranges.
    按输入文件或包含端点的页码范围生成新的 PDF。
    """
    # The order in sources is the order of pages in the resulting document.
    # sources 的顺序决定输出文档中的页序。
    sources = args["sources"]
    if not 1 <= len(sources) <= MAX_PDF_SOURCES:
        raise ValueError(f"Provide between 1 and {MAX_PDF_SOURCES} PDF sources.")
    inputs = []
    total = 0
    for index, source in enumerate(sources, 1):
        with operation(f"PDF source {index}"):
            reader = open_pdf(source["path"])
            page_count = len(reader.pages)
            first = source.get("start_page", 1)
            last = source.get("end_page", page_count)
            if not 1 <= first <= last <= page_count:
                raise ValueError(f"Select an ascending page range inside the PDF's {page_count} pages.")
            total += last - first + 1
            if total > MAX_COMPOSE_PAGES:
                raise ValueError(f"Compose at most {MAX_COMPOSE_PAGES} pages per call.")
            inputs.append((reader, (first - 1, last)))
    readers = [reader for reader, _ in inputs]
    names = [list(pdf_fields(reader)) for reader in readers]
    prefixes = separate_pdf_forms(readers) if len(readers) > 1 else {}
    with closing(PdfWriter()) as writer:
        for reader, pages in inputs:
            writer.append(reader, pages=pages)
        # Page selection can omit form fields. Report only the ones present in the result.
        # 选页可能会移除字段，映射只返回实际写入的字段。
        fields = pdf_fields(writer)
        mapping = []
        for index, original in enumerate(names, 1):
            for name in original:
                target = prefixes.get(index, "") + name
                if target in fields:
                    entry = {"source": index, "from": name, "to": target}
                    if args.get("include_values", False):
                        entry["value"] = form_value(fields[target])
                    mapping.append(entry)
                    if len(mapping) >= MAX_LIST_ITEMS:
                        break
            if len(mapping) >= MAX_LIST_ITEMS:
                break
        result = write_new_file(work_destination(args, context, ".pdf"), ".pdf", writer.write)
        return {**stage_receipt(args, result, "pdf_fill_form"), "page_count": len(writer.pages),
                "field_map": mapping, "field_count": len(fields), "field_map_truncated": len(fields) > len(mapping)}


def normalize_updates(updates: list[dict]) -> list[tuple[str, object, bool]]:
    """Validate cell addresses and values before either workbook writer is invoked.
    在调用任一工作簿写入器前校验地址和值。
    """
    if not 1 <= len(updates) <= MAX_CELL_UPDATES:
        raise ValueError(f"Provide between 1 and {MAX_CELL_UPDATES} cell updates.")
    # Canonical addresses identify duplicates regardless of casing.
    # 规范地址能够识别大小写不同的重复项。
    addresses = set()
    normalized = []
    for index, update in enumerate(updates, 1):
        with operation(f"update {index} ({update['address']})"):
            address = update["address"].upper()
            if not fullmatch(r"[A-Z]{1,3}[1-9][0-9]{0,6}", address):
                raise ValueError("Each update must specify one A1 cell address.")
            # Explicitly reject addresses outside Excel's physical grid.
            # 显式拒绝超出 Excel 实际网格的地址。
            row, column = coordinate_to_tuple(address)
            if row > 1048576 or column > 16384 or address in addresses:
                raise ValueError(f"Invalid or duplicate Excel cell address: {address}.")
            addresses.add(address)
            has_value, has_formula = "value" in update, "formula" in update
            if has_value == has_formula:
                raise ValueError(f"Specify exactly one value or formula for {address}.")
            value = update["value"] if has_value else update["formula"]
            if isinstance(value, str) and (len(value) > 32767 or search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", value)):
                raise ValueError(f"Excel text exceeds the cell limit or contains invalid XML characters at {address}.")
            if has_formula and (not isinstance(value, str) or not value.startswith("=") or not 2 <= len(value) <= 8192):
                raise ValueError(f"An explicit formula at {address} must begin with '=' and fit in 8192 characters.")
            if value is not None and not isinstance(value, (str, bool, int, float)):
                raise ValueError(f"Provide a scalar value or formula at {address}.")
            if isinstance(value, float) and not isfinite(value):
                raise ValueError(f"Excel numeric values must be finite at {address}.")
            normalized.append((address, value, has_formula))
    return normalized


def style_sheet(sheet, updates, spec):
    from unicodedata import east_asian_width
    from openpyxl.styles import Alignment, Font, PatternFill

    header_row = spec.get("header_row")
    total_row = spec.get("total_row")
    styles = {"integer": "#,##0", "decimal": "#,##0.00", "percent": "0.00%"}
    formats = spec.get("column_formats", {})
    if header_row is not None and total_row is not None and total_row <= header_row:
        raise ValueError("The total row must follow the header row.")
    rows = set()
    widths = {}
    for address, value, formula in updates:
        cell = sheet[address]
        rows.add(cell.row)
        header, total = cell.row == header_row, cell.row == total_row
        cell.font = Font(name="Calibri", size=11, bold=header or total, color="FFFFFF" if header else "203247")
        background = "F0F6FA" if cell.row % 2 == 0 else "FFFFFF"
        cell.fill = PatternFill("solid", fgColor="184863" if header else "D8E9ED" if total else background)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        numeric = isinstance(value, (float, int)) and not isinstance(value, bool)
        if not header and (numeric or formula):
            if cell.column_letter in formats:
                cell.number_format = styles[formats[cell.column_letter]]
            elif numeric:
                cell.number_format = styles["decimal" if isinstance(value, float) else "integer"]
        text = "" if formula or value is None else str(value)
        width = sum(2 if east_asian_width(c) in ("F", "W") else 1 for c in text)
        widths[cell.column_letter] = max(widths.get(cell.column_letter, 14), min(48, width + 4))
    if formats.keys() - widths.keys():
        raise ValueError("Only format columns with supplied cells.")
    if total_row is not None:
        if total_row not in rows:
            raise ValueError("The total row must contain at least one supplied cell.")
        sheet.row_dimensions[total_row].height = 22
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width
    if header_row is not None:
        if header_row not in rows:
            raise ValueError("The header row must contain at least one supplied cell.")
        sheet.row_dimensions[header_row].height = 25
        sheet.freeze_panes = f"A{header_row + 1}"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0


def xlsx_edit(args: dict, context: dict) -> dict:
    output = work_destination(args, context, ".xlsx")
    changes = {}
    sheets = args["sheets"]
    if not 1 <= len(sheets) <= 10:
        raise ValueError("Provide one to ten worksheet edits.")
    seen = set()
    for index, spec in enumerate(sheets, 1):
        with operation(f"Worksheet {index} ({spec['sheet']})"):
            name = spec["sheet"]
            if not 1 <= len(name) <= 31 or name.casefold() in seen:
                raise ValueError("Provide distinct worksheet names between 1 and 31 characters.")
            seen.add(name.casefold())
            layout = {"header_row", "total_row", "column_formats"}.intersection(spec)
            if "path" in args and ("style" in spec or layout):
                raise ValueError("Style options apply only when creating a workbook.")
            if layout and spec.get("style") != "report":
                raise ValueError("Row and column formatting options require the report style.")
            changes[name] = normalize_updates(spec["cells"])
    if "path" in args:
        result = write_workbook_copy(args["path"], output, changes)
    else:
        with closing(Workbook()) as workbook:
            workbook.remove(workbook.active)
            for index, spec in enumerate(sheets, 1):
                with operation(f"Worksheet {index} ({spec['sheet']})"):
                    sheet = workbook.create_sheet(spec["sheet"])
                    updates = changes[sheet.title]
                    for address, value, is_formula in updates:
                        cell = sheet[address]
                        cell.value = value
                        if not is_formula and isinstance(value, str):
                            cell.data_type = "s"
                    if spec.get("style") == "report":
                        style_sheet(sheet, updates, spec)
            result = write_new_file(output, ".xlsx", workbook.save)
    return {**stage_receipt(args, result, "xlsx_recalculate"), "sheets_written": len(changes), "cells_written": sum(map(len, changes.values())),
            "formula_cache": "not_recalculated"}


def xlsx_write_cells(args: dict, context: dict) -> dict:
    result = xlsx_edit({**args, "sheets": [args]}, context)
    return {**result, "sheet": args["sheet"]}
