"""Recover reading order in horizontal Office text split across fallback fonts."""
from contextlib import closing
from io import BytesIO
import re

from pypdf import PdfReader, PdfWriter
from pypdf.generic import ByteStringObject, FloatObject, NameObject


def glyph_map(font):
    # Match the single-byte, explicit Unicode maps produced by Office. Never guess
    # composite font encodings, vertical text or ligatures from glyph numbers.
    # 仅处理 Office 明确声明的单字节映射，不推断复合字库、竖排或连字。
    if font.get("/Subtype") != "/TrueType" or not all(
            k in font for k in ("/ToUnicode", "/FirstChar", "/Widths")):
        return {}
    data = font["/ToUnicode"].get_data()
    result = {}
    for block in re.findall(rb"beginbfchar(.*?)endbfchar", data, re.S):
        for code, target in re.findall(rb"<([0-9a-fA-F]{2})>\s*<([0-9a-fA-F]{4})>", block):
            index = int(code, 16) - font["/FirstChar"]
            if 0 <= index < len(font["/Widths"]):
                result[int(code, 16)] = (chr(int(target, 16)), font["/Widths"][index])
    return result


def interleave(runs, maps, fonts):
    glyphs = []
    for x, face, items in runs:
        key, size = face
        if key not in fonts or size <= 0:
            return
        if key not in maps:
            maps[key] = glyph_map(fonts[key])
        for value in items:
            if isinstance(value, (int, float)):
                x -= value * size / 1000
                continue
            for code in value.original_bytes:
                char, width = maps[key].get(code, ("", 0))
                if not width or not (char == " " or "\u3400" <= char <= "\u9fff"):
                    return
                advance = width * size / 1000
                glyphs.append((x, advance, face, code))
                x += advance
    if not any(a[0] > b[0] for a, b in zip(glyphs, glyphs[1:])):
        return
    ordered = sorted(glyphs, key=lambda glyph: glyph[0])
    # Two columns, overlapping marks or gaps inconsistent with one line are ambiguous.
    # 多列、重叠字形以及不能拼合为一行的间隔不做重排。
    if any(abs(a[0] + a[1] - b[0]) > a[1] * 0.08 for a, b in zip(ordered, ordered[1:])):
        return
    return ordered


def fix_page_order(page):
    content = page.get_contents()
    if content is None:
        return 0, 0
    operations = content.operations
    fonts = page["/Resources"].get("/Font") if "/Resources" in page else None
    if not fonts:
        return 0, 0
    fonts = fonts.get_object()
    result, maps = [], {}
    fixed = skipped = 0
    start = None
    # Glyph advances below assume default character/word spacing and horizontal scaling.
    # 遇到非默认字距或水平缩放时，不能按字宽推断精确的绘制位置。
    custom_spacing = any(tag in (b"Tc", b"Tw", b"Tz", b'"') for _, tag in operations)
    for i, (args, op) in enumerate(operations):
        if op == b"BT":
            start = i
        if op != b"ET" or start is None or i - start < 7:
            result.append((args, op))
            continue
        group = operations[i-6:i]
        start_ops = operations[start+1:i-6]
        start = None
        if ([item[1] for item in group] != [b"Td", b"Tf", b"TJ", b"Tm", b"Tf", b"TJ"]
                or any(tag not in (b"Tr", b"w") for _, tag in start_ops)):
            result.append((args, op))
            continue
        (x, y), left, (a,), matrix, right, (b,) = (item[0] for item in group)
        if (matrix[:4] != [1, 0, 0, 1] or y != matrix[5] or left[0] == right[0]
                or left[1] != right[1] or not any(isinstance(v, (int, float)) and v < -500 for v in a)):
            result.append((args, op))
            continue
        ordered = None if custom_spacing else interleave([(x, left, a), (matrix[4], right, b)], maps, fonts)
        if not ordered:
            skipped += 1
        else:
            # Keep original glyphs and absolute positions. Only the painting order changes.
            # 保留原字形与绝对位置，只调整绘制顺序。
            del result[-6:]
            for pos, _, face, code in ordered:
                result.append(([*matrix[:4], FloatObject(pos), y], b"Tm"))
                result.append((face, b"Tf"))
                result.append(([ByteStringObject(bytes([code]))], b"Tj"))
            fixed += 1
        result.append((args, op))
    if fixed:
        # Preserve the original encoded bytes of all untouched text runs as well.
        # 未调整的文字也必须使用原字库的编码，避免重新编码为 PDFDocEncoding。
        for operands, tag in result:
            if tag == b"TJ":
                array = operands[0]
                for index, value in enumerate(array):
                    if isinstance(value, str):
                        array[index] = ByteStringObject(value.original_bytes)
            elif tag in (b"Tj", b"'", b'"') and isinstance(operands[-1], str):
                operands[-1] = ByteStringObject(operands[-1].original_bytes)
        content.operations = result
        page[NameObject("/Contents")] = content
    return fixed, skipped


def pdf_page_text(page, number, notices):
    # A normalized preview cannot prove the delivered PDF has the right reading order.
    # 内存预览中的重排不能作为交付文件本身顺序正确的依据。
    fixed, skipped = fix_page_order(page)
    if fixed:
        if "text_order_normalized_pages" not in notices:
            notices.setdefault("warnings", []).append(
                "Reading order corrected for this read only. The file is unchanged. For Word exports, "
                "use Work document_convert on the original with path, format and a fresh output_path.")
        notices.setdefault("text_order_normalized_pages", []).append(number)
    if skipped:
        if "text_order_uncertain_pages" not in notices:
            notices.setdefault("warnings", []).append("Mixed-font reading order could not be verified.")
        notices.setdefault("text_order_uncertain_pages", []).append(number)
    return page.extract_text()


def verify_pdf(data, expected=None, *, word=False):
    reader = PdfReader(BytesIO(data), strict=True)
    pages = list(reader.pages)
    if not pages or (expected is not None and len(pages) != expected):
        raise ValueError("Unexpected PDF page count.")
    if not word:
        return data, {}
    return check_word_pdf(data, reader)


def check_word_pdf(data, reader=None):
    reader = reader or PdfReader(BytesIO(data))
    corrected, uncertain = [], []
    for number, page in enumerate(reader.pages, 1):
        fixed, skipped = fix_page_order(page)
        if fixed:
            corrected.append(number)
        if skipped:
            uncertain.append(number)
    details = {}
    if uncertain:
        details["warnings"] = [f"Check mixed-font text order on pages {uncertain[:20]}."]
    if not corrected:
        return data, details
    details["text_order_corrected_pages"] = corrected[:20]
    stream = BytesIO()
    with closing(PdfWriter(clone_from=reader)) as writer:
        for number in corrected:
            writer.pages[number - 1].replace_contents(reader.pages[number - 1].get_contents())
        writer.write(stream)
    result = PdfReader(BytesIO(stream.getvalue()))
    if len(reader.pages) != len(result.pages) or any(
            result.pages[n-1].extract_text() != reader.pages[n-1].extract_text() for n in corrected):
        raise ValueError("PDF reading order failed round-trip verification.")
    return stream.getvalue(), details
