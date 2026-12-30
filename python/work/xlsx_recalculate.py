"""Verify Excel formulas before publishing a native Office result."""
from io import BytesIO
from zipfile import ZipFile

from defusedxml.minidom import parseString
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter

from work.local_files import read_office_zip
from work.opc_dom import nodes
from work.office_documents import relationship_target, relationships, xml_part
from work.output_files import write_new_file
from work.write_documents import checked_package, rewrite_package
from work.xlsx_regions import regions, worksheet_parts


def restore_table(region, cells, uri):
    # Only restore a complete, geometrically equivalent one-input table.
    # 只有每一项都与原单变量模拟运算表的位置、公式及输入一致才还原。
    attrs = dict(region.inputs)
    left, top, right, bottom = region.bounds
    if (not attrs.get("r1") or set(attrs) - {"r1", "dtr"} or left < 2 or top < 2 or
            coordinate_to_tuple(region.anchor) != (top, left) or
            (right - left + 1) * (bottom - top + 1) > len(cells)):
        return False
    horizontal = attrs.get("dtr") in ("1", "true")
    verified = []
    for row in range(top, bottom + 1):
        for column in range(left, right + 1):
            col = get_column_letter(column)
            cell = cells.get(f"{col}{row}")
            values = nodes(cell, uri, "v") if cell is not None else []
            if len(values) != 1 or not values[0].firstChild or cell.getAttribute("t") == "e":
                return False
            formulas = nodes(cell, uri, "f")
            if len(formulas) != 1 or formulas[0].getAttribute("t") not in ("", "normal"):
                return False
            formula = formulas[0]
            axis, scenario = f"{col}{top - 1}", f"{get_column_letter(left - 1)}{row}"
            if horizontal:
                axis, scenario = scenario, axis
            expected = f"TABLE({axis},{attrs['r1']},{scenario})"
            text = "".join(node.data for node in formula.childNodes if node.nodeType == node.TEXT_NODE)
            if text.upper().replace("$", "") != expected.upper().replace("$", ""):
                return False
            verified.append(formula)
    anchor = verified[0]
    for node in list(anchor.childNodes):
        anchor.removeChild(node)
    for key in list(anchor.attributes.keys()):
        anchor.removeAttribute(key)
    for key, value in {"t": "dataTable", "ref": region.ref, **attrs}.items():
        anchor.setAttribute(key, value)
    for formula in verified[1:]:
        formula.parentNode.removeChild(formula)
    return True


def table_formulas(package, part, ns):
    for relation in relationships(package, part):
        if not relation.get("Type", "").endswith("/table"):
            continue
        table = xml_part(package, relationship_target(part, relation))
        for column in table.findall(f"{ns}tableColumns/{ns}tableColumn"):
            for kind in ("calculatedColumnFormula", "totalsRowFormula"):
                formula = column.find(ns + kind)
                if formula is not None:
                    yield (table.get("name"), column.get("name"), kind, formula.text)


def save_recalculated(source_path, output_path, content):
    changes = []
    replacements = {}
    with (ZipFile(BytesIO(read_office_zip(source_path, ".xlsx"))) as source,
          checked_package(content) as result):
        _, ns, sheets = worksheet_parts(source)
        _, target_ns, targets = worksheet_parts(result)
        uri = target_ns[1:-1]
        for name, part in sheets.items():
            target = targets.get(name)
            if not target:
                changes.append({"sheet": name, "ref": name, "kind": "worksheet", "status": "structure_changed"})
                continue
            before, after = {}, {}
            original = set(regions(source, part, ns, formulas=before))
            current = set(regions(result, target, target_ns, formulas=after))
            missing = {region.anchor for region in original - current}
            for address, value in before.items():
                if after.get(address) != value and address not in missing:
                    changes.append({"sheet": name, "ref": address, "kind": "formula", "status": "structure_changed"})
            remaining = set(table_formulas(result, target, target_ns))
            for table, column, kind, text in table_formulas(source, part, ns):
                if (table, column, kind, text) not in remaining:
                    changes.append({"sheet": name, "ref": f"{table}[{column}]", "kind": kind,
                                    "status": "structure_changed"})
            document = None
            changed = False
            for region in sorted(original - current, key=lambda item: item.anchor):
                restored = False
                if region.kind == "dataTable":
                    if document is None:
                        document = parseString(result.read(target), forbid_dtd=True)
                        cells = {cell.getAttribute("r"): cell for cell in document.getElementsByTagNameNS(uri, "c")}
                    restored = restore_table(region, cells, uri)
                    changed |= restored
                changes.append({"sheet": name, "ref": region.ref, "kind": region.kind,
                                "status": "restored" if restored else "structure_changed"})
            if changed:
                replacements[target] = document.toxml(encoding="UTF-8")
        if replacements:
            saved = rewrite_package(result, replacements, set(), output_path, ".xlsx")
        else:
            saved = write_new_file(output_path, ".xlsx", lambda stream: stream.write(content))
    if changes:
        changes.sort(key=lambda item: item["status"] == "restored")
        saved.update(formula_changes=changes[:20], formula_change_count=len(changes))
        if any(change["status"] == "structure_changed" for change in changes):
            saved["formula_structure_changed"] = True
            saved["warnings"] = ["Workbook formulas or sheets changed. Use the original workbook for further edits."]
    return saved
