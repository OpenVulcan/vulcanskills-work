"""Read final deliverables together without running another conversion.
合并回读已保存的成品，不触发二次转换。
"""
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from pypdf.errors import PyPdfError

from work.office import pdf_extract_text, pdf_inspect, xlsx_read_ranges
from work.office_documents import docx_read_blocks

MAX_READBACK_FILES = 8


def read_saved_file(item: dict, context: dict) -> dict:
    suffix = Path(item["path"]).suffix.lower()
    options = item.keys() - {"path"}
    if suffix == ".xlsx" and options == {"ranges"}:
        return xlsx_read_ranges(item, context)
    if suffix == ".docx" and not options:
        return docx_read_blocks(item, context)
    if suffix == ".pdf":
        if options == {"start_page", "end_page"}:
            return pdf_extract_text(item, context)
        if options <= {"include_values"}:
            return pdf_inspect(item, context)
    raise ValueError("Use path alone for DOCX, ranges for XLSX, and either include_values "
                     "or start_page and end_page for PDF.")


def document_readback(args: dict, context: dict) -> dict:
    files = args["files"]
    if not 1 <= len(files) <= MAX_READBACK_FILES:
        raise ValueError(f"Select one to {MAX_READBACK_FILES} final documents.")
    if len({Path(item["path"]) for item in files}) != len(files):
        raise ValueError("Use each final path once. Combine worksheet selections in its ranges array.")

    # Keep successful evidence when one parser rejects its file. A read is not a correctness verdict.
    # 单文件解析失败时保留其他文件的证据。读取成功只表示拿到内容，仍需按任务核对。
    results = []
    for item in files:
        try:
            data = read_saved_file(item, context)
        except (ValueError, OSError, BadZipFile, KeyError, ParseError, PyPdfError) as error:
            results.append({"path": item["path"], "error": str(error) or type(error).__name__})
        else:
            results.append({"path": item["path"], "data": data})
    failed = sum("error" in item for item in results)
    return {"results": results, "failed": failed,
            "next": "Compare returned data with requirements. Read only failed, truncated, missing or changed items again."}
