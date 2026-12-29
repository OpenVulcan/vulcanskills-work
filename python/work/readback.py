"""Read final deliverables together without running another conversion.
合并回读已保存的成品，不触发二次转换。
"""
import json
from pathlib import Path
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException
from pypdf.errors import PyPdfError

from work.office import pdf_inspect, read_pdf_pages, xlsx_read_ranges
from work.office_documents import docx_read_blocks

MAX_READBACK_FILES = 8
# Reserve headroom for the worker envelope. Count escaped JSON, including non-ASCII values.
# 为工作进程消息封装预留空间，按转义后的 JSON 计量，包含非 ASCII 字符。
READBACK_PAGE_BYTES = 3 * 1024 * 1024


def encoded_size(value: dict) -> int:
    return len(json.dumps(value, ensure_ascii=True, allow_nan=False))


def read_saved_file(item: dict, context: dict) -> dict:
    suffix = Path(item["path"]).suffix.lower()
    options = item.keys() - {"path"}
    if suffix == ".xlsx" and options == {"ranges"}:
        return xlsx_read_ranges(item, context)
    if suffix == ".docx" and not options:
        return docx_read_blocks(item, context)
    if suffix == ".pdf" and options <= {"start_page", "end_page", "include_values"}:
        if not options & {"start_page", "end_page"}:
            return pdf_inspect(item, context)
        if "start_page" not in item or "end_page" not in item:
            raise ValueError("Supply both start_page and end_page for PDF text. Omit both for fields only.")
        return read_pdf_pages(item, with_fields="include_values" in item)
    raise ValueError("Use path alone for DOCX, ranges for XLSX, and optional include_values "
                     "and/or a start_page and end_page pair for PDF.")


def document_readback(args: dict, context: dict) -> dict:
    files = args["files"]
    if not 1 <= len(files) <= MAX_READBACK_FILES:
        raise ValueError(f"Select one to {MAX_READBACK_FILES} final documents.")
    if len({Path(item["path"]) for item in files}) != len(files):
        raise ValueError("Use each final path once. Combine worksheet selections in its ranges array.")

    start = args.get("start_file", 1)
    if type(start) is not int or not 1 <= start <= len(files):
        raise ValueError("start_file must point to a file in this request.")

    # Preserve entire file results. A parser error cannot discard other files' evidence.
    # 以完整文件结果为分页单位，单个文件解析失败不影响其他文件。
    results = []
    remaining = READBACK_PAGE_BYTES - 1024
    for index, item in enumerate(files[start - 1:], start):
        try:
            entry = {"path": item["path"], "data": read_saved_file(item, context)}
            size = encoded_size(entry)
        except (ValueError, OSError, BadZipFile, KeyError, SyntaxError, PyPdfError,
                InvalidFileException, IndexError, TypeError, OverflowError) as error:
            entry = {"path": item["path"], "error": str(error)[:1024] or type(error).__name__}
            size = encoded_size(entry)
        if size > remaining and results:
            return {"next_file": index, "next": f"Repeat with the same files and start_file={index}.",
                    "failed": sum("error" in entry for entry in results), "results": results}
        if size > remaining:
            entry = {"path": item["path"][:4096], "error": "Result too large. Request a smaller selection or fewer fields."}
            size = encoded_size(entry)
        remaining -= size + 2
        results.append(entry)
    hint = "Compare returned data with requirements. Read only failed, truncated, missing or changed items again."
    if any(item.get("include_values") is True for item in files):
        hint += " Check PDF values and editability in fields[].value and read_only. Page text cannot verify them."
    return {"results": results, "failed": sum("error" in entry for entry in results), "next": hint}
