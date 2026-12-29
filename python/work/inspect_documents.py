"""Bounded inventories for planning edits without reading entire documents into model context.
用于安排编辑的分页清单，避免向模型返回全文。
"""
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from defusedxml.ElementTree import iterparse
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter

from work.local_files import read_office_zip
from work.office import open_pdf, pdf_fields
from work.pdf_order import pdf_page_text
from work.office_documents import (
    main_part, namespace, pptx_extract_text, related_part, relationship_base, relationships,
    relationship_target, root_variant, word_blocks, word_block_text, xml_part,
)
from work.text_pages import select_items

MAX_ITEMS = 10


def sheet_summary(package, part, ns):
    # Do not trust dimension: formatted empty sheets may declare A1 or a million rows.
    # 不使用工作表声明的范围，只有样式的空表也可能声明 A1 或上百万行。
    first_row = first_col = None
    last_row = last_col = row = col = formulas = caches = count = 0
    with package.open(part) as stream:
        for event, node in iterparse(stream, events=("start", "end"), forbid_dtd=True):
            if node.tag == ns + "row":
                if event == "start":
                    row, col = int(node.get("r", row + 1)), 0
                else:
                    node.clear()
            elif event == "end" and node.tag == ns + "c":
                if node.get("r"):
                    row, col = coordinate_to_tuple(node.get("r"))
                else:
                    col += 1
                formula = node.find(ns + "f") is not None
                value = node.findtext(ns + "v")
                inline = node.find(ns + "is")
                if formula or value or (inline is not None and any(inline.itertext())):
                    count += 1
                    formulas += formula
                    caches += formula and bool(value)
                    first_row = min(first_row or row, row)
                    first_col = min(first_col or col, col)
                    last_row, last_col = max(last_row, row), max(last_col, col)
                node.clear()
    area = None
    if count:
        area = f"{get_column_letter(first_col)}{first_row}:{get_column_letter(last_col)}{last_row}"
    return {"used_range": area, "empty": not count, "cell_count": count,
            "formula_count": formulas, "cached_formula_count": caches}


def workbook_summary(package, part, root, start, limit):
    variant = root_variant(root, "spreadsheetml", "workbook")
    ns = namespace("spreadsheetml", variant)
    rel = relationship_base(variant)
    targets = {record.attrib["Id"]: record for record in relationships(package, part)
               if record.get("Type") == rel + "/worksheet"}
    worksheets = [(sheet, targets[key]) for sheet in root.findall(f"{ns}sheets/{ns}sheet")
                  if (key := sheet.get("{" + rel + "}id")) in targets]
    selected, cursor = select_items(worksheets, start, limit, MAX_ITEMS)
    sheets = [{"name": sheet.attrib["name"], "visibility": sheet.get("state", "visible"),
               **sheet_summary(package, relationship_target(part, target), ns)} for sheet, target in selected]
    return {"sheet_count": len(worksheets), "sheets": sheets, "next_start": cursor}


def word_summary(package, part, root, start, limit):
    ns = namespace("wordprocessingml", root_variant(root, "wordprocessingml", "document"))
    body = root.find(ns + "body")
    if body is None:
        raise ValueError("Word document has no main body.")
    blocks = list(word_blocks(body, ns))
    selected, cursor = select_items(blocks, start, limit, MAX_ITEMS)
    comments = related_part(package, part, "comments")
    return {"block_count": len(blocks), "table_count": sum(b.tag == ns + "tbl" for b in blocks),
            "comment_count": len(xml_part(package, comments).findall(ns + "comment")) if comments else 0,
            "blocks": [{"block": i, "kind": "table" if b.tag == ns + "tbl" else "paragraph",
                        "preview": word_block_text(b, ns)[:120]} for i, b in enumerate(selected, start)],
            "next_start": cursor}


def document_inspect(args, context):
    path = args["path"]
    kind = Path(path).suffix.lower().removeprefix(".")
    start, limit = args.get("start", 1), args.get("limit", MAX_ITEMS)
    if kind == "pdf":
        reader = open_pdf(path)
        count = len(reader.pages)
        selected, cursor = select_items(range(1, count + 1), start, limit, MAX_ITEMS)
        pages = []
        notices = {}
        for number in selected:
            text = pdf_page_text(reader.pages[number - 1], number, notices).strip()
            pages.append({"page": number, "has_text": bool(text), "preview": text[:120]})
        return {"format": kind, "page_count": count, "field_count": len(pdf_fields(reader)), **notices,
                "pages": pages, "next_start": cursor}
    if kind == "pptx":
        info = pptx_extract_text({"path": path, "start_slide": start, "limit": limit, "include_notes": True}, context)
        slides = [{"slide": slide["slide"], "hidden": slide["hidden"], "preview": slide["text"][:120],
                   "has_notes": bool(slide["notes"]["text"].strip())} for slide in info["slides"]]
        return {"format": kind, "slide_count": info["slide_count"], "slides": slides, "next_start": info["next_slide"]}
    if kind not in ("docx", "xlsx"):
        raise ValueError("Inspect a DOCX, XLSX, PPTX or PDF. Convert legacy Office files first.")
    with ZipFile(BytesIO(read_office_zip(path, "." + kind))) as package:
        part = main_part(package)
        inspect = word_summary if kind == "docx" else workbook_summary
        return {"format": kind, **inspect(package, part, xml_part(package, part), start, limit)}
