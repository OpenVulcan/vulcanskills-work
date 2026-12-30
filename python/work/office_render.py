"""Consume authorized DSH Office outputs. Never accept a renderer or executable from tool arguments.
使用 DSH 已授权的 Office 结果，不接受工具参数指定的渲染器或可执行文件。
"""
from functools import partial
from pathlib import Path
from shutil import copyfileobj, which
from subprocess import run
from sys import platform
from io import BytesIO
from os import environ
from time import monotonic

from PIL import Image

from work.local_files import read_local_file, read_office_zip
from work.output_files import finish_stage, write_new_file, write_new_files
from work.text_pages import document_text, single_item_offset
from work.xlsx_recalculate import save_recalculated
from work.pdf_order import verify_pdf

WINDOWS_LANGUAGES = {"eng": "en-US", "chi_sim": "zh-Hans-CN", "chi_tra": "zh-Hant-TW", "auto": ""}


def save_conversion(args: dict, context: dict) -> dict:
    host = context.get("host")
    if not host:
        raise ValueError("This action requires the official Work package and DSH Office.")
    extension = "." + host["format"]
    details = {}
    if extension in {".txt", ".csv", ".pdf"}:
        data = read_local_file(host["file"], extension)
        if extension == ".pdf" and not data.startswith(b"%PDF-"):
            raise ValueError("DSH returned an invalid PDF.")
        word = Path(args["path"]).suffix.lower() in (".docx", ".doc")
        if extension == ".pdf":
            data, details = verify_pdf(data, host.get("pageCount"), word=word)
        if extension == ".pdf" and word:
            details["verification_hint"] = (
                "Check titles and reading order on the saved PDF in document_readback using start_page "
                "and end_page. Only read the source if comparison is required."
            )
    else:
        data = read_office_zip(host["file"], extension)
    if extension == ".xlsx" and Path(args["path"]).suffix.lower() == ".xlsx":
        result = save_recalculated(args["path"], args["output_path"], data)
        result.update(finish_stage(args, context, preserve_formulas=result.get("formula_structure_changed", False)))
    else:
        result = write_new_file(args["output_path"], extension, lambda stream: stream.write(data))
    return {**result, **details, "format": host["format"], "page_count": host.get("pageCount"),
            "missing_fonts": host["missingFonts"]}


pptx_export_preview = document_convert = document_recalculate = save_conversion


def xlsx_recalculate(args: dict, context: dict) -> dict:
    # A successful host conversion confirms execution, not the accuracy of every cached value.
    # 宿主重算成功只证明已经执行，结果仍需要按公式核对。
    result = save_conversion(args, context)
    return {
        **result,
        "recalculated_by": "document_recalculate",
        "verification_hint": (
            "Check caches once against the formula and inputs. For multiple files defer this to document_readback. "
            "For elementwise arrays, unchanged inputs can keep their prior results. "
            "If consistent, finish. Report any mismatch without switching engines."
        ),
    }


def export_png(path, stream):
    with open(path, "rb") as image, Image.open(image) as source:
        if source.format == "PNG":
            source.verify()
            image.seek(0)
            copyfileobj(image, stream)
        else:
            source.save(stream, format="PNG")


def document_render(args: dict, context: dict) -> dict:
    host = context.get("host")
    if not host:
        raise ValueError("Rendering requires the official Work package and DSH Office.")
    images = host["images"]
    result = {"page_count": host["pageCount"], "missing_fonts": host["missingFonts"],
              "dpi": host["dpi"], "renderer": host["renderer"],
              "images": [{key: value for key, value in item.items() if key != "path"} for item in images]}
    if "output_path" in args:
        if len(images) != 1 or "output_dir" in args:
            raise ValueError("Use output_path for a single image, or output_dir for a set.")
        paths = [args["output_path"]]
    elif "output_dir" in args:
        folder = Path(args["output_dir"])
        if not folder.is_absolute() or not folder.is_dir():
            raise ValueError("Provide an existing absolute output directory.")
        # The index identifies a fragment even when a single worksheet yields several images.
        # 同一工作表可能拆为多张图，用序号避免重名。
        stem = Path(args["path"]).stem
        paths = []
        used = set()
        for index, image in enumerate(images, 1):
            number = image.get("page") or index
            suffix = f"{number:03d}"
            if suffix in used:
                suffix += f"-part-{index:03d}"
            used.add(suffix)
            paths.append(str(folder / f"{stem}-{suffix}.png"))
    else:
        return result

    files = [(destination, partial(export_png, item["path"])) for destination, item in zip(paths, images, strict=True)]
    for output, saved in zip(result["images"], write_new_files(files, ".png"), strict=True):
        output.update(saved)
    return result


def recognize(image: bytes, language: str, timeout: float) -> str:
    if platform == "win32":
        powershell = Path(environ["SystemRoot"]) / "System32/WindowsPowerShell/v1.0/powershell.exe"
        command = [str(powershell), "-NoProfile", "-NonInteractive", "-File",
                   str(Path(__file__).with_name("ocr_windows.ps1"))]
        if language != "auto":
            command.extend(["-Language", WINDOWS_LANGUAGES[language]])
    else:
        tesseract = which("tesseract")
        if not tesseract:
            raise ValueError("Install Tesseract and the required language data to use local OCR.")
        command = [tesseract, "stdin", "stdout", "-l", "eng" if language == "auto" else language]
    result = run(command, input=image, capture_output=True, timeout=timeout)
    if result.returncode:
        raise ValueError("OCR failed: " + (result.stderr or result.stdout).decode("utf-8", "replace")[-500:])
    return result.stdout.decode("utf-8", "replace").strip()


def pdf_ocr_pages(args: dict, context: dict) -> dict:
    rendered = context["host"]
    images = rendered["images"]
    offset = single_item_offset(args.get("text_offset", 0), len(images))
    pages = []
    deadline = monotonic() + 45
    # Stream normalized PNG bytes to OCR without writing a second copy of the page.
    # 将标准化 PNG 直接传给 OCR，避免在磁盘上生成第二份页面副本。
    for item in images:
        with Image.open(item["path"]) as source, BytesIO() as buffer:
            source.save(buffer, "PNG")
            text = recognize(buffer.getvalue(), args.get("language", "auto"), max(0.01, deadline - monotonic()))
        pages.append({"page": item["page"], **document_text(text, offset)})
    return {"page_count": rendered["pageCount"], "pages": pages}
