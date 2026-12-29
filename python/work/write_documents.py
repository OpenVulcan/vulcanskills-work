"""Write targeted Office changes to a new DOCX or PPTX package.
将针对性的 Office 文档改动写入新的 DOCX 或 PPTX 包。
"""

from bisect import bisect_left, bisect_right
from io import BytesIO
from itertools import accumulate, islice
from re import escape, finditer, search, split
from xml.dom.minidom import Document, Element, getDOMImplementation
from zipfile import ZIP_DEFLATED, ZipFile

from defusedxml.minidom import parseString

from work.batch import operation
from work.local_files import read_office_zip
from work.office_documents import (
    main_part, namespace, relationship_base, root_variant,
    xml_part,
)
from work.output_files import write_new_file

# Namespace constants for newly created Word markup and XML attributes.
# 新建 Word 标记与 XML 属性使用的命名空间常量。
WORD_NS = namespace("wordprocessingml", 0)[1:-1]
XMLNS = "http://www.w3.org/2000/xmlns/"
XML = "http://www.w3.org/XML/1998/namespace"

# Bound edit batches and the size of one paragraph or replacement.
# 限制编辑批量及单段或单项替换的长度。
MAX_PARAGRAPHS = 100
MAX_EDIT_CHARS = 10000
MAX_REPLACEMENTS = 100
MAX_TABLES = 10
MAX_TABLE_CELLS = 1000


def checked_text(text: str) -> str:
    """Reject text that cannot be stored in an Office XML part.
    拒绝无法存储于 Office XML 部件的文本。
    """
    if len(text) > MAX_EDIT_CHARS or search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", text):
        raise ValueError("Text is too long or contains invalid XML characters.")
    return text


def checked_package(content: bytes) -> ZipFile:
    """Open a ZIP for a rewrite while rejecting duplicate members and signatures.
    为重写打开 ZIP，并拒绝重复成员和数字签名。
    """
    # A changed signed package would no longer carry a valid signature.
    # 修改后的已签名包将失去有效签名。
    package = ZipFile(BytesIO(content))
    try:
        names = package.namelist()
        if len(names) != len(set(names)) or any(name.lower().startswith("_xmlsignatures/") for name in names):
            raise ValueError("Office packages with duplicate members or digital signatures are unsupported for writing.")
        return package
    except Exception:
        package.close()
        raise


def replace_package_member(package: ZipFile, part: str, data: bytes, output_path: str, extension: str) -> dict:
    """Copy an Office archive to a new file with only the selected member replaced.
    复制 Office 归档到新文件，仅替换指定成员。
    """
    return rewrite_package(package, {part: data}, set(), output_path, extension)


def rewrite_package(package: ZipFile, replacements: dict[str, bytes], omitted: set[str],
                    output_path: str, extension: str) -> dict:
    """Preserve untouched Office members while replacing, adding, or removing selected parts.
    在替换、添加或删除指定部件时保留未修改的 Office 成员。
    """
    def generate(stream) -> None:
        """Write original archive members and the requested changes.
        写入原始归档成员和请求的改动。
        """
        # A new member has no source ZipInfo, so it uses the archive compression default.
        # 新成员没有源 ZipInfo，因此使用归档的默认压缩方式。
        members = package.infolist()
        original = {member.filename for member in members}
        with ZipFile(stream, "w", compression=ZIP_DEFLATED) as output:
            for member in members:
                name = member.filename
                if name not in omitted:
                    output.writestr(member, replacements[name] if name in replacements else package.read(member))
            for name, data in replacements.items():
                if name not in original:
                    output.writestr(name, data)

    return write_new_file(output_path, extension, generate)


def child(document: Document, parent: Element, word: str, name: str) -> Element:
    """Append a WordprocessingML child and return it for further population.
    追加 WordprocessingML 子元素并返回它，以便继续填充。
    """
    # Bind every generated name to the existing document's Word vocabulary.
    # 每个生成的名称都绑定到现有文档的 Word 词汇表。
    element = document.createElementNS(word, f"w:{name}")
    parent.appendChild(element)
    return element


def add_word_paragraph(document: Document, body: Element, word: str, specification: dict, report=False) -> None:
    """Insert a paragraph before the terminal Word section properties.
    在 Word 末尾的分节属性之前插入一个段落。
    """
    # A local binding also works when the source uses a different namespace prefix.
    # 即使源文档使用其他命名空间前缀，本地绑定仍然有效。
    text = checked_text(specification["text"])
    heading = specification.get("heading_level")
    if heading is not None and not 1 <= heading <= 9:
        raise ValueError("Word heading levels must be between 1 and 9.")
    paragraph = document.createElementNS(word, "w:p")
    paragraph.setAttributeNS(XMLNS, "xmlns:w", word)
    # The optional outline level gives new headings structure in Word and the read tool.
    # 可选的大纲级别为新标题提供 Word 和读取工具可识别的结构。
    if report or heading is not None:
        properties = child(document, paragraph, word, "pPr")
    if heading is not None:
        style = child(document, properties, word, "pStyle")
        style.setAttributeNS(word, "w:val", f"Heading{heading}")
        if report:
            child(document, properties, word, "keepNext")
    if report:
        spacing = child(document, properties, word, "spacing")
        for key, value in {"before": "240" if heading else "0", "after": "140", "line": "300"}.items():
            spacing.setAttributeNS(word, "w:" + key, value)
    if heading is not None:
        outline = child(document, properties, word, "outlineLvl")
        outline.setAttributeNS(word, "w:val", str(heading - 1))
    # Word represents breaks and tabs as dedicated elements within a run.
    # Word 用文本片段中的独立元素表示换行和制表符。
    run = child(document, paragraph, word, "r")
    if report or heading is not None:
        props = child(document, run, word, "rPr")
    if heading is not None:
        child(document, props, word, "b")
    if report:
        size = 23 if not heading else max(26, 40 - 6 * (heading - 1))
        child(document, props, word, "color").setAttributeNS(word, "w:val", "184863" if heading else "203247")
        child(document, props, word, "sz").setAttributeNS(word, "w:val", str(size))
    for piece in split(r"(\r\n|\r|\n|\t)", text):
        if piece in ("\n", "\r", "\r\n", "\t"):
            child(document, run, word, "tab" if piece == "\t" else "br")
        elif piece:
            node = child(document, run, word, "t")
            node.setAttributeNS(XML, "xml:space", "preserve")
            node.appendChild(document.createTextNode(piece))
    # Section properties must remain the final element in the main body.
    # 分节属性必须继续作为正文中的最后一个元素。
    section = next((node for node in body.childNodes if node.nodeType == node.ELEMENT_NODE
                    and node.namespaceURI == word and node.localName == "sectPr"), None)
    body.insertBefore(paragraph, section)


def add_word_table(document, body, word, rows, header, report):
    columns = len(rows[0])
    table = document.createElementNS(word, "w:tbl")
    table.setAttributeNS(XMLNS, "xmlns:w", word)
    props = child(document, table, word, "tblPr")
    width = child(document, props, word, "tblW")
    width.setAttributeNS(word, "w:type", "pct")
    width.setAttributeNS(word, "w:w", "5000")
    borders = child(document, props, word, "tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        line = child(document, borders, word, edge)
        for key, value in (("val", "single"), ("sz", "4"), ("color", "A6B9C5")):
            line.setAttributeNS(word, "w:" + key, value)
    grid = child(document, table, word, "tblGrid")
    for _ in range(columns):
        child(document, grid, word, "gridCol").setAttributeNS(word, "w:w", str(9000 // columns))
    for index, values in enumerate(rows, 1):
        if len(values) != columns:
            raise ValueError(f"Row {index}: expected {columns} columns, found {len(values)}.")
        row = child(document, table, word, "tr")
        first = header and index == 1
        if first:
            child(document, child(document, row, word, "trPr"), word, "tblHeader")
        for column, text in enumerate(values, 1):
            cell = child(document, row, word, "tc")
            if first or (report and index % 2 == 0):
                shade = child(document, child(document, cell, word, "tcPr"), word, "shd")
                shade.setAttributeNS(word, "w:fill", "D9EAF7" if first else "F2F6FA")
            with operation(f"Row {index}, column {column}"):
                add_word_paragraph(document, cell, word, {"text": text})
    section = direct_word_children(body, word, "sectPr")
    body.insertBefore(table, section[0] if section else None)


def append_word_content(document, body, word, args):
    paragraphs, tables = args.get("paragraphs", []), args.get("tables", [])
    report = args.get("style") == "report"
    if len(tables) > MAX_TABLES:
        raise ValueError(f"Append at most {MAX_TABLES} Word tables.")
    by_position = {}
    total = 0
    for index, spec in enumerate(tables, 1):
        position = spec.get("after_paragraph", len(paragraphs))
        rows = spec["rows"]
        total += sum(map(len, rows))
        if not 0 <= position <= len(paragraphs):
            raise ValueError(f"Table {index}: after_paragraph must be between 0 and {len(paragraphs)}.")
        if not rows or not rows[0] or total > MAX_TABLE_CELLS:
            raise ValueError(f"Table {index}: provide nonempty rows and at most {MAX_TABLE_CELLS} cells per call.")
        by_position.setdefault(position, []).append((index, spec))
    for position in range(len(paragraphs) + 1):
        if position:
            with operation(f"Paragraph {position}"):
                add_word_paragraph(document, body, word, paragraphs[position - 1], report)
        for index, spec in by_position.get(position, []):
            with operation(f"Table {index}"):
                add_word_table(document, body, word, spec["rows"], spec.get("header_row", True), report)
    return {"paragraphs_appended": len(paragraphs), "tables_appended": len(tables)}


def docx_append_paragraphs(args: dict, _context: dict) -> dict:
    """Create a Word document or append ordered paragraphs to an existing copy.
    新建 Word 文档或按顺序向现有文档的副本追加段落。
    """
    # A missing source path is an explicit request to generate a blank document.
    # 省略源路径明确表示新建空白文档。
    paragraphs = args.get("paragraphs", [])
    output_path = args["output_path"]
    source_path = args.get("path")
    if not (paragraphs or args.get("tables")) or len(paragraphs) > MAX_PARAGRAPHS:
        raise ValueError(f"Provide tables or up to {MAX_PARAGRAPHS} Word paragraphs.")

    if source_path is None:
        # A minimal Word package needs a main part, content types, and a root relationship.
        # 最小 Word 包需要主部件、内容类型和包根关系。
        document = getDOMImplementation().createDocument(WORD_NS, "w:document", None)
        document.documentElement.setAttributeNS(XMLNS, "xmlns:w", WORD_NS)
        body = child(document, document.documentElement, WORD_NS, "body")
        appended = append_word_content(document, body, WORD_NS, args)
        result = write_new_file(output_path, ".docx", lambda stream: create_word_package(stream, document))
    else:
        if "style" in args:
            raise ValueError("Style applies only to new Word documents.")
        return docx_edit(args, _context)
    return {**result, **appended}


def create_word_package(stream, document: Document) -> None:
    """Serialize a minimal DOCX package with a generated main document.
    序列化包含生成的主文档的最小 DOCX 包。
    """
    # File extensions and the main relationship supply the OPC loader's part metadata.
    # 文件扩展名和主关系为 OPC 加载器提供部件元数据。
    types = (
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '</Types>'
    )
    root_relationships = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{relationship_base(0)}/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    with ZipFile(stream, "w", compression=ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", types)
        package.writestr("_rels/.rels", root_relationships)
        package.writestr("word/document.xml", document.toxml(encoding="UTF-8"))


def replace_text_runs(runs: list[Element], before: str, after: str) -> int:
    """Replace exact matches across runs, retaining formatting outside each match.
    跨文本片段替换精确匹配，同时保留每处匹配之外的格式。
    """
    # Concatenated positions map to each original run's ending offset.
    # 拼接后的字符位置对应各原始文本片段的结束偏移。
    values = ["".join(node.data for node in run.childNodes if node.nodeType == node.TEXT_NODE)
              for run in runs]
    ends = list(accumulate(map(len, values)))
    matches = list(islice(finditer(escape(before), "".join(values)), MAX_REPLACEMENTS + 1))
    if len(matches) > MAX_REPLACEMENTS:
        raise ValueError(f"At most {MAX_REPLACEMENTS} matches may be replaced per call.")
    # Apply right to left so each earlier match keeps its original indices.
    # 从右到左替换，确保更靠前的匹配保留原始索引。
    for match in reversed(matches):
        # Match positions refer to the original, pre-edit paragraph.
        # 匹配位置对应编辑前的原始段落。
        first, last = match.span()
        # A boundary at the start belongs to the following run; an ending boundary belongs to the preceding run.
        # 起点恰逢边界时属于后一文本片段，终点恰逢边界时属于前一片段。
        start_run = bisect_right(ends, first)
        end_run = bisect_left(ends, last)
        start_at = first - (ends[start_run - 1] if start_run else 0)
        end_at = last - (ends[end_run - 1] if end_run else 0)
        if start_run == end_run:
            values[start_run] = values[start_run][:start_at] + after + values[start_run][end_at:]
        else:
            values[start_run] = values[start_run][:start_at] + after
            values[start_run + 1:end_run] = [""] * (end_run - start_run - 1)
            values[end_run] = values[end_run][end_at:]
    if matches:
        for run, value in zip(runs, values, strict=True):
            # Store the changed text on the original styled run.
            # 将修改后的文本保存在原有样式片段上。
            while run.firstChild:
                run.removeChild(run.firstChild)
            run.appendChild(run.ownerDocument.createTextNode(value))
    return len(matches)


def replace_slide_paragraph(paragraph: Element, drawing: str, before: str, after: str) -> int:
    """Replace text within paragraph segments, stopping at explicit line breaks.
    在段落分段内替换文本，并在显式换行处断开。
    """
    # A match can cross adjacent styled runs, but cannot cross a break or field.
    # 匹配可以跨相邻的样式片段，但不能跨过换行或字段。
    runs = []
    changed = 0
    for element in paragraph.childNodes:
        if element.nodeType != element.ELEMENT_NODE or element.namespaceURI != drawing:
            continue
        if element.localName in ("br", "fld"):
            changed += replace_text_runs(runs, before, after)
            runs.clear()
        elif element.localName == "r":
            runs.extend(element.getElementsByTagNameNS(drawing, "t"))
    return changed + replace_text_runs(runs, before, after)


def replace_on_slide(document, variant, args):
    # A confirmed match count makes stale or ambiguous changes fail before publication.
    # 使用确认过的匹配数量，在发布前拒绝过时或歧义的修改。
    before = checked_text(args["find"])
    after = checked_text(args["replacement"])
    expected = args["expected_matches"]
    if not before or any(character in before + after for character in ("\r", "\n", "\t")):
        raise ValueError("Provide nonempty find text and keep the replacement on one line without tabs.")
    if not 1 <= expected <= MAX_REPLACEMENTS:
        raise ValueError(f"Expected matches must be between 1 and {MAX_REPLACEMENTS}.")

    slide_ns = namespace("presentationml", variant)[1:-1]
    if (document.documentElement.namespaceURI, document.documentElement.localName) != (slide_ns, "sld"):
        raise ValueError("The selected member is not a PowerPoint slide.")
    trees = document.documentElement.getElementsByTagNameNS(slide_ns, "spTree")
    if len(trees) != 1:
        raise ValueError("The selected slide must have one shape tree.")
    drawing = namespace("drawingml", variant)[1:-1]
    # Count only editable, stored text runs in the selected shape tree.
    # 只统计选定形状树中可编辑的已存储文本片段。
    actual = sum(replace_slide_paragraph(paragraph, drawing, before, after)
                 for paragraph in trees[0].getElementsByTagNameNS(drawing, "p"))
    if actual != expected:
        raise ValueError(f"Expected {expected} matching text occurrences, found {actual}.")
    return actual


def word_dom_blocks(container: Element, word: str):
    """Yield the same logical Word blocks used by the read tool.
    逐个返回与读取工具相同的 Word 逻辑块。
    """
    for element in container.childNodes:
        if element.nodeType != element.ELEMENT_NODE or element.namespaceURI != word:
            continue
        if element.localName in ("p", "tbl"):
            yield element
        elif element.localName in ("sdt", "sdtContent", "customXml"):
            yield from word_dom_blocks(element, word)


def word_text_elements(paragraph: Element, word: str):
    """Yield Word text and boundaries between independently editable spans.
    逐个返回 Word 文本和独立可编辑片段之间的边界。
    """
    for element in paragraph.childNodes:
        if element.nodeType != element.ELEMENT_NODE or element.namespaceURI != word:
            continue
        if element.localName in ("t", "tab", "br", "cr", "fldChar", "instrText"):
            yield element
        elif element.localName not in ("del", "p", "drawing", "object", "pict"):
            yield from word_text_elements(element, word)


def replace_word_paragraph(paragraph: Element, word: str, before: str, after: str) -> int:
    """Replace text in a Word paragraph without crossing a field, tab, or break.
    替换 Word 段落中的文字，同时保持字段、制表符和换行边界。
    """
    # A blank match means this one paragraph must contain no editable text.
    # 空匹配表示该段落必须没有可编辑文本。
    elements = list(word_text_elements(paragraph, word))
    if not before:
        if any(node.localName != "t" or node.firstChild for node in elements):
            return 0
        node = child(paragraph.ownerDocument, child(paragraph.ownerDocument, paragraph, word, "r"), word, "t")
        node.setAttributeNS(XMLNS, "xmlns:w", word)
        node.parentNode.setAttributeNS(XMLNS, "xmlns:w", word)
        node.setAttributeNS(XML, "xml:space", "preserve")
        node.appendChild(paragraph.ownerDocument.createTextNode(after))
        return 1

    # Accumulate ordinary runs and restart the match at every boundary.
    # 累积普通文本片段，并在每个边界重新匹配。
    runs = []
    changed = 0
    for element in elements:
        if element.localName == "t":
            runs.append(element)
        else:
            changed += replace_text_runs(runs, before, after)
            runs.clear()
    changed += replace_text_runs(runs, before, after)
    if changed:
        for element in elements:
            if element.localName == "t":
                element.setAttributeNS(XML, "xml:space", "preserve")
    return changed


def direct_word_children(parent: Element, word: str, tag: str) -> list[Element]:
    """Return direct children matching a Word element name.
    返回与指定 Word 元素名匹配的直接子元素。
    """
    return [node for node in parent.childNodes if node.nodeType == node.ELEMENT_NODE
            and node.namespaceURI == word and node.localName == tag]


def replace_word_block(blocks, word, args):
    # Exact text and match count protect against stale block numbers and unexpected replacements.
    # 精确文本和匹配次数用于防止块位置过时及意外替换。
    before = checked_text(args["find"])
    after = checked_text(args["replacement"])
    expected = args["expected_matches"]
    if not 1 <= expected <= MAX_REPLACEMENTS or any(char in before + after for char in ("\r", "\n", "\t")):
        raise ValueError("Provide a valid match count and single-line text without tabs.")
    row_number, column_number = args.get("row"), args.get("column")
    if (row_number is None) != (column_number is None):
        raise ValueError("Provide both row and column for a table cell.")
    number = args["block"]
    if not 1 <= number <= len(blocks):
        raise ValueError(f"Block {number} is outside the {len(blocks)} available blocks.")
    block = blocks[number - 1]
    if block.localName == "p" and row_number is None:
        paragraphs = [block]
    elif block.localName == "tbl" and row_number is not None:
        # Resolve physical XML cells; grid spans do not create extra editable cells.
        # 按实际 XML 单元格定位，跨列不会创建额外可编辑单元格。
        rows = direct_word_children(block, word, "tr")
        if not 1 <= row_number <= len(rows):
            raise ValueError("The requested Word table row does not exist.")
        cells = direct_word_children(rows[row_number - 1], word, "tc")
        if not 1 <= column_number <= len(cells):
            raise ValueError("The requested physical Word table cell does not exist.")
        paragraphs = [item for item in word_dom_blocks(cells[column_number - 1], word)
                      if item.localName == "p"]
    else:
        raise ValueError("Select a paragraph block or provide row and column for a table block.")
    actual = sum(replace_word_paragraph(paragraph, word, before, after) for paragraph in paragraphs)
    if actual != expected:
        raise ValueError(f"Expected {expected} matching text occurrences, found {actual}.")
    return actual


def docx_edit(args: dict, _context: dict) -> dict:
    changes = args.get("replacements", [])
    paragraphs = args.get("paragraphs", [])
    if not (changes or paragraphs or args.get("tables")) or len(changes) > MAX_REPLACEMENTS or len(paragraphs) > MAX_PARAGRAPHS:
        raise ValueError("Provide a bounded, nonempty Word edit batch.")
    with checked_package(read_office_zip(args["path"], ".docx")) as package:
        # Use the authoritative main document relationship and its namespace.
        # 使用主文档的权威关系及其命名空间。
        part = main_part(package)
        variant = root_variant(xml_part(package, part), "wordprocessingml", "document")
        word = namespace("wordprocessingml", variant)[1:-1]
        document = parseString(package.read(part), forbid_dtd=True)
        bodies = direct_word_children(document.documentElement, word, "body")
        if len(bodies) != 1:
            raise ValueError("Word document must have one main body.")
        # Read and write use identical one-based body block positions.
        # 读写共用同一套一基正文块位置。
        blocks = list(word_dom_blocks(bodies[0], word))
        counts = []
        for index, edit in enumerate(changes, 1):
            location = f"block {edit['block']}"
            if "row" in edit:
                location += f", row {edit['row']}, column {edit.get('column')}"
            with operation(f"Replacement {index} ({location})"):
                counts.append(replace_word_block(blocks, word, edit))
        appended = append_word_content(document, bodies[0], word, args)
        result = replace_package_member(package, part, document.toxml(encoding="UTF-8"), args["output_path"], ".docx")
    return {**result, "matches_replaced": sum(counts), **appended}


def docx_replace_text(args: dict, context: dict) -> dict:
    result = docx_edit({"path": args["path"], "output_path": args["output_path"], "replacements": [args]}, context)
    return {**result, "block": args["block"]}
