"""Create, append, and remove slides while preserving unrelated package parts.
创建、追加和删除幻灯片，同时保留无关的包部件。
"""

from posixpath import dirname, join, relpath
from xml.sax.saxutils import escape
from zipfile import ZipFile

from defusedxml.minidom import parseString

from work.batch import operation
from work.local_files import read_office_zip
from work.office_documents import main_part, namespace, relationship_base, relationship_target, relationships, root_variant, xml_part
from work.output_files import write_new_file
from work.opc_dom import REL, TYPES, add_dom, nodes, rels_name, target_for_id
from work.write_documents import XMLNS, checked_package, checked_text, replace_on_slide, rewrite_package

# Use the exact OPC metadata namespaces when adding or deleting parts.
# 添加或删除部件时使用准确的 OPC 元数据命名空间。
SLIDE_CONTENT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
MAX_SLIDE_EDITS = 30


def slide_content(items: list) -> list[tuple[str, list[str]]]:
    """Validate a batch of titles and body paragraphs before creating slides.
    在创建幻灯片前校验批量标题和正文段落。
    """
    if not 1 <= len(items) <= MAX_SLIDE_EDITS:
        raise ValueError(f"Provide between 1 and {MAX_SLIDE_EDITS} slides.")
    # Validate XML characters once for both creation and append paths.
    # 为新建和追加路径统一校验 XML 字符。
    result = []
    for index, item in enumerate(items, 1):
        with operation(f"New slide {index}"):
            title = checked_text(item["title"])
            paragraphs = [checked_text(text) for text in item.get("body", [])]
            if len(paragraphs) > 12:
                raise ValueError("Each new slide accepts up to 12 body paragraphs.")
            result.append((title, paragraphs))
    return result


def report_slide(deck, title, paragraphs):
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_AUTO_SIZE
    from pptx.util import Pt

    def x(inches):
        return round(deck.slide_width * inches / (13 + 1 / 3))

    def y(inches):
        return round(deck.slide_height * inches / 7.5)

    slide = deck.slides.add_slide(deck.slide_layouts.get_by_name("Blank"))
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string("F3F7FA")
    mark = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x(.75), y(.60), x(.94), y(.08))
    mark.fill.solid()
    mark.fill.fore_color.rgb = RGBColor.from_string("007F83")
    mark.line.fill.background()
    mark.shadow.inherit = False

    def textbox(top, height, lines, size, color, bold):
        box = slide.shapes.add_textbox(x(.68), y(top), x(11.95), y(height))
        frame = box.text_frame
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        for i, line in enumerate(lines):
            p = frame.add_paragraph() if i else frame.paragraphs[0]
            p.text = line
            p.font.size = Pt(size * min(x(1), y(1)) / 914400)
            p.font.bold = bold
            p.font.color.rgb = RGBColor.from_string(color)
            p.space_after = y(1 / 6)
            p.line_spacing = 1.12

    textbox(.88, 1.42, [title], 32, "143851", True)
    if paragraphs:
        textbox(2.48, 4.5, paragraphs, 21 if len(paragraphs) <= 6 else 14, "284A5F", False)
    return slide


def pptx_create(args: dict, _context: dict) -> dict:
    """Build an editable deck with the DSH Python runtime.
    通过 DSH 的 Python 环境生成可编辑的幻灯片。
    """
    from pptx import Presentation
    from pptx.util import Inches

    slides = slide_content(args["slides"])
    deck = Presentation()
    deck.slide_width = Inches(13 + 1 / 3)
    deck.slide_height = Inches(7.5)
    layout = deck.slide_layouts.get_by_name("Title and Content")
    if layout is None:
        raise ValueError("Missing the default PowerPoint content layout.")
    for title, paragraphs in slides:
        if args.get("style") == "report":
            report_slide(deck, title, paragraphs)
            continue
        slide = deck.slides.add_slide(layout)
        slide.shapes.title.text = title
        slide.placeholders[1].text = "\n".join(paragraphs)
    result = write_new_file(args["output_path"], ".pptx", deck.save)
    return {**result, "slide_count": len(slides)}


def presentation_nodes(package: ZipFile):
    """Return the declared presentation, its relationships, and content types.
    返回声明的演示文稿、其关系以及内容类型。
    """
    # Retain original namespace prefixes for markup compatibility in the copied presentation.
    # 保留演示文稿原有命名空间前缀，维持标记兼容性。
    source = main_part(package)
    variant = root_variant(xml_part(package, source), "presentationml", "presentation")
    presentation = namespace("presentationml", variant)[1:-1]
    document = parseString(package.read(source), forbid_dtd=True)
    relation = parseString(package.read(rels_name(source)), forbid_dtd=True)
    types = parseString(package.read("[Content_Types].xml"), forbid_dtd=True)
    return source, variant, presentation, document, relation, types


def blank_slide_xml(variant: int, width: int, height: int, title: str, body: list[str]) -> bytes:
    """Build a slide part with a title and ordinary DrawingML text boxes.
    创建具有标题和常规 DrawingML 文本框的幻灯片部件。
    """
    # Keep the generated shapes within the actual presentation dimensions.
    # 将生成形状限制在当前演示文稿的实际尺寸之内。
    drawing = namespace("drawingml", variant)[1:-1]
    presentation = namespace("presentationml", variant)[1:-1]
    left, content_width = width // 16, width * 7 // 8

    def box(identifier: int, label: str, top: int, box_height: int, lines: list[str], font_size: int) -> str:
        """Serialize a horizontally inset text box.
        序列化一个带水平边距的文本框。
        """
        # A fixed font size is recorded in editable runs rather than rasterized.
        # 固定字号存储于可编辑的文本片段中。
        text = "".join(f'<a:p><a:r><a:rPr sz="{font_size}"/><a:t>{escape(line)}</a:t></a:r></a:p>'
                       for line in lines) or "<a:p/>"
        return (f'<p:sp><p:nvSpPr><p:cNvPr id="{identifier}" name="{label}"/><p:cNvSpPr txBox="1"/>'
                '<p:nvPr/></p:nvSpPr><p:spPr>'
                f'<a:xfrm><a:off x="{left}" y="{top}"/><a:ext cx="{content_width}" cy="{box_height}"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{text}</p:txBody></p:sp>')

    shapes = (box(2, "Title", height // 16, height // 6, [title], 2800)
              + box(3, "Body", height // 4, height * 2 // 3, body, 1800))
    return (f'<p:sld xmlns:p="{presentation}" xmlns:a="{drawing}"><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f'{shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>').encode("utf-8")


def primary_layout(package: ZipFile, source: str, presentation: str, relation: str, root, slides: list) -> str:
    """Choose the first current slide's layout or the first master layout of an empty deck.
    选择首张幻灯片的布局，空演示文稿则选首个母版布局。
    """
    if slides:
        first = target_for_id(package, source, slides[0].getAttributeNS(relation, "id"), "slide")
        layout = [record for record in relationships(package, first)
                  if record.get("Type") == relation + "/slideLayout"]
        if len(layout) != 1:
            raise ValueError("The first slide must have one slide layout.")
        return relationship_target(first, layout[0])

    # Empty decks still declare their masters and ordered layout lists.
    # 空演示文稿仍声明母版及有序布局列表。
    masters = nodes(root, presentation, "sldMasterIdLst")
    if not masters or not nodes(masters[0], presentation, "sldMasterId"):
        raise ValueError("The presentation has no slide master for new slides.")
    master = nodes(masters[0], presentation, "sldMasterId")[0]
    master_part = target_for_id(package, source, master.getAttributeNS(relation, "id"), "slideMaster")
    master_xml = xml_part(package, master_part)
    layouts = master_xml.findall(f"{{{presentation}}}sldLayoutIdLst/{{{presentation}}}sldLayoutId")
    if not layouts:
        raise ValueError("The slide master has no usable slide layout.")
    return target_for_id(package, master_part, layouts[0].attrib["{" + relation + "}id"], "slideLayout")


def append_parts(package, parts, additions, style):
    source, variant, presentation, document, relation_doc, types = parts
    relation = relationship_base(variant)
    root = document.documentElement
    lists = nodes(root, presentation, "sldIdLst")
    sizes = nodes(root, presentation, "sldSz")
    if len(lists) != 1 or len(sizes) != 1:
        raise ValueError("Expected one slide list and one slide size.")
    slides = nodes(lists[0], presentation, "sldId")
    layout = primary_layout(package, source, presentation, relation, root, slides)
    width, height = (int(sizes[0].getAttribute(key)) for key in ("cx", "cy"))
    if min(width, height) <= 0:
        raise ValueError("The presentation slide size must be positive.")
    # Allocate distinct IDs in both the presentation list and its relationship table.
    # 在演示文稿列表和关系表中分别分配唯一 ID。
    next_id = max([255, *(int(slide.getAttribute("id")) for slide in slides)]) + 1
    used = {record.getAttribute("Id") for record in nodes(relation_doc.documentElement, REL, "Relationship")}
    archive_names = set(package.namelist())
    replacements = {}
    if style == "report":
        # Compose new parts separately; loading the source with python-pptx would rewrite unrelated parts.
        # 只在独立模板上排版新增幻灯片，避免重新序列化原演示文稿。
        from pptx import Presentation
        template = Presentation()
        template.slide_width, template.slide_height = width, height
    for title, body in additions:
        # The package member name and relationship ID use independent authoritative collision checks.
        # 包成员名和关系 ID 分别按实际归档检查冲突。
        while True:
            part = join(dirname(source), "slides", f"vulcan-work-{next_id}.xml")
            relation_id = f"rIdVulcanWork{next_id}"
            if part not in archive_names and rels_name(part) not in archive_names and relation_id not in used:
                break
            next_id += 1
        slide_id = add_dom(lists[0], presentation, "sldId", id=next_id)
        slide_id.setAttributeNS(XMLNS, "xmlns:r", relation)
        slide_id.setAttributeNS(relation, "r:id", relation_id)
        add_dom(relation_doc.documentElement, REL, "Relationship", Id=relation_id,
                Type=relation + "/slide", Target=relpath(part, dirname(source)))
        add_dom(types.documentElement, TYPES, "Override", PartName="/" + part, ContentType=SLIDE_CONTENT)
        if style == "report":
            xml = report_slide(template, title, body).element.xml
            if variant:
                for prefix, vocabulary in (("a", "drawingml"), ("p", "presentationml")):
                    xml = xml.replace(f'xmlns:{prefix}="{namespace(vocabulary, 0)[1:-1]}"',
                                      f'xmlns:{prefix}="{namespace(vocabulary, variant)[1:-1]}"', 1)
                xml = xml.replace(f'xmlns:r="{relationship_base(0)}"', f'xmlns:r="{relation}"', 1)
            replacements[part] = xml.encode("utf-8")
        else:
            replacements[part] = blank_slide_xml(variant, width, height, title, body)
        relative_layout = escape(relpath(layout, dirname(part)), {'"': "&quot;"})
        replacements[rels_name(part)] = (
            f'<Relationships xmlns="{REL}"><Relationship Id="rId1" Type="{relation}/slideLayout" '
            f'Target="{relative_layout}"/></Relationships>').encode("utf-8")
        next_id += 1
    return replacements


def reachable_parts(package: ZipFile, source: str, excluded_ids: set[str]) -> set[str]:
    """Traverse internal OPC links from the package root while skipping removed slide links.
    从包根遍历内部 OPC 链接，并跳过已删除幻灯片的链接。
    """
    # Ignore external targets and detect missing internal members before creating an output.
    # 忽略外部目标，并在生成输出前检测缺失的内部成员。
    members = set(package.namelist())
    visited = set()
    pending = [""]
    while pending:
        owner = pending.pop()
        if owner in visited:
            continue
        visited.add(owner)
        for record in relationships(package, owner):
            if record.get("TargetMode") == "External" or (owner == source and record.get("Id") in excluded_ids):
                continue
            target = relationship_target(owner, record)
            if target not in members:
                raise ValueError(f"Office relationship references a missing member: {target}.")
            if target not in visited:
                pending.append(target)
    return visited


def remove_parts(package, parts, positions, lists, slides):
    source, variant, presentation, document, relation_doc, types = parts
    relation = relationship_base(variant)
    for index, position in enumerate(positions, 1):
        if not 1 <= position <= len(slides):
            raise ValueError(f"Removal {index}: slide {position} is outside the presentation.")
    # Keep the copy usable as a presentation, before rewriting any package parts.
    # 在改写任何包部件前，确保副本至少有一张幻灯片可展示。
    if len(positions) == len(slides):
        raise ValueError("At least one slide must remain in the presentation.")
    selected = [slides[position - 1] for position in positions]
    identifiers = {item.getAttributeNS(relation, "id") for item in selected}
    numeric_ids = {item.getAttribute("id") for item in selected}
    removed = {target_for_id(package, source, identity, "slide") for identity in identifiers}
    # Reuse reachability to prune orphan notes and media while retaining shared resources.
    # 使用可达性清除孤立备注和媒体，同时保留共享资源。
    original = reachable_parts(package, source, set())
    remaining = reachable_parts(package, source, identifiers)
    if remaining & removed:
        raise ValueError("A selected slide remains linked from another part of the presentation.")
    discarded = original - remaining
    omitted = discarded | {rels_name(part) for part in discarded}

    # Remove references from the primary slide list, custom shows, and standard Office section lists.
    # 从主幻灯片列表、自定义放映和标准 Office 分节列表中移除引用。
    for item in selected:
        lists[0].removeChild(item)
    for item in list(document.getElementsByTagNameNS(presentation, "sld")):
        if item.getAttributeNS(relation, "id") in identifiers:
            item.parentNode.removeChild(item)
    for item in list(document.getElementsByTagNameNS(
        "http://schemas.microsoft.com/office/powerpoint/2010/main", "sldId",
    )):
        if item.getAttribute("id") in numeric_ids:
            item.parentNode.removeChild(item)
    for record in nodes(relation_doc.documentElement, REL, "Relationship"):
        if record.getAttribute("Id") in identifiers:
            record.parentNode.removeChild(record)
    for part in nodes(types.documentElement, TYPES, "Override"):
        if part.getAttribute("PartName").removeprefix("/") in discarded:
            part.parentNode.removeChild(part)
    return omitted


def pptx_edit(args: dict, _context: dict) -> dict:
    positions = args.get("remove_slides", [])
    changes = args.get("replacements", [])
    additions = slide_content(args["append_slides"]) if "append_slides" in args else []
    if "style" in args and not additions:
        raise ValueError("Slide style only applies to appended slides.")
    if not (positions or changes or additions) or len(changes) > MAX_SLIDE_EDITS:
        raise ValueError("Provide a bounded, nonempty presentation edit batch.")
    for index, position in enumerate(positions, 1):
        if position in positions[:index-1]:
            raise ValueError(f"Removal {index}: duplicate slide {position}.")
    if len(positions) > MAX_SLIDE_EDITS:
        raise ValueError(f"Provide at most {MAX_SLIDE_EDITS} distinct slide positions.")
    with checked_package(read_office_zip(args["path"], ".pptx")) as package:
        parts = presentation_nodes(package)
        source, variant, presentation, document, relation_doc, types = parts
        relation = relationship_base(variant)
        lists = nodes(document.documentElement, presentation, "sldIdLst")
        if len(lists) != 1:
            raise ValueError("The presentation has no unique slide list.")
        slides = nodes(lists[0], presentation, "sldId")
        # Resolve all edits against original slide positions before any structural change.
        # 所有定位基于原始顺序，先替换，再删除并追加，最后仅发布一次。
        drawings = {}
        count = 0
        for index, edit in enumerate(changes, 1):
            with operation(f"Replacement {index} (slide {edit['slide']})"):
                number = edit["slide"]
                if not 1 <= number <= len(slides) or number in positions:
                    raise ValueError(f"Slide {number} is missing or scheduled for removal.")
                identity = slides[number - 1].getAttributeNS(relation, "id")
                part = target_for_id(package, source, identity, "slide")
                if part not in drawings:
                    drawings[part] = parseString(package.read(part), forbid_dtd=True)
                count += replace_on_slide(drawings[part], variant, edit)
        replacements = {part: slide.toxml(encoding="UTF-8") for part, slide in drawings.items()}
        omitted = remove_parts(package, parts, positions, lists, slides) if positions else set()
        if additions:
            replacements.update(append_parts(package, parts, additions, args.get("style")))
        if positions or additions:
            replacements.update({
                source: document.toxml(encoding="UTF-8"),
                rels_name(source): relation_doc.toxml(encoding="UTF-8"),
                "[Content_Types].xml": types.toxml(encoding="UTF-8"),
            })
        result = rewrite_package(package, replacements, omitted, args["output_path"], ".pptx")
    return {**result, "slide_count": len(slides) - len(positions) + len(additions),
            "slides_appended": len(additions), "slides_removed": len(positions), "matches_replaced": count}


def pptx_replace_text(args: dict, context: dict) -> dict:
    result = pptx_edit({"path": args["path"], "output_path": args["output_path"], "replacements": [args]}, context)
    return {**result, "slide": args["slide"]}


def pptx_append_slides(args: dict, context: dict) -> dict:
    return pptx_edit({**args, "append_slides": args["slides"]}, context)


def pptx_remove_slides(args: dict, context: dict) -> dict:
    return pptx_edit({**args, "remove_slides": args["slides"]}, context)
