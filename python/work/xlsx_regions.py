"""Share worksheet protection rules between inspection, editing and recalculation."""
from dataclasses import dataclass
from io import BytesIO
import re
from zipfile import ZipFile

from defusedxml.ElementTree import iterparse
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries

from work.office_documents import (main_part, namespace, relationship_base, relationship_target,
                                   relationships, root_variant, xml_part)


@dataclass(frozen=True)
class Region:
    kind: str
    anchor: str
    ref: str
    bounds: tuple
    inputs: tuple = ()

    def covers(self, row, column):
        left, top, right, bottom = self.bounds
        return left <= column <= right and top <= row <= bottom


def formula_region(address, attrs, text):
    kind = attrs.get("t")
    ref = attrs.get("ref")
    if kind in ("array", "dataTable", "shared") and ref:
        inputs = tuple((key, attrs[key]) for key in ("r1", "r2", "dt2D", "dtr", "del1", "del2")
                       if attrs.get(key) not in (None, "0", "false")) if kind == "dataTable" else ()
        return Region(kind, address, ref, range_boundaries(ref), inputs)
    # Office can serialize a What-If range as independent TABLE calls.
    # 重算可能把模拟运算表拆为独立的 TABLE 调用，单个结果仍不能改写。
    if text and re.match(r"^\s*=?\s*(?:_xlfn\.)?TABLE\s*\(", text, re.I):
        return Region("table_formula", address, address, range_boundaries(address))
    return None


def worksheet_parts(package):
    source = main_part(package)
    workbook = xml_part(package, source)
    variant = root_variant(workbook, "spreadsheetml", "workbook")
    ns = namespace("spreadsheetml", variant)
    relation = relationship_base(variant)
    targets = {record.attrib["Id"]: relationship_target(source, record)
               for record in relationships(package, source) if record.get("Type") == relation + "/worksheet"}
    sheets = {sheet.attrib["name"]: targets[identity]
              for sheet in workbook.findall(f"{ns}sheets/{ns}sheet")
              if (identity := sheet.get(f"{{{relation}}}id")) in targets}
    return source, ns, sheets


def regions(package, part, ns, metadata=None, *, formulas=None):
    # Scan physical cells only, including anchors outside the selected range.
    # 只扫描实际存储的单元格，查询框之外的锚点也有效。
    with package.open(part) as stream:
        for _, node in iterparse(stream, events=("end",), forbid_dtd=True):
            if node.tag == ns + "mergeCell" and metadata is not None:
                ref = node.attrib["ref"]
                yield Region("merged", ref.split(":")[0], ref, range_boundaries(ref))
            elif node.tag == ns + "c":
                address = node.get("r")
                formula = node.find(ns + "f")
                if formula is not None and formulas is not None and formula.get("t") != "dataTable":
                    if not address or address in formulas:
                        raise ValueError("Missing or duplicate formula cell address.")
                    # Cached values may change during recalculation. Formula bodies must survive.
                    # 重算可以更新缓存值，但必须保留公式本身。
                    formulas[address] = (formula.get("t", "normal"), formula.text)
                if formula is not None and address:
                    region = formula_region(address, formula.attrib, formula.text)
                    if region:
                        yield region
                if metadata is not None and address in metadata and (
                    "cm" in node.attrib or "vm" in node.attrib or
                    (formula is not None and formula.get("t") in ("array", "dataTable", "shared"))
                ):
                    metadata[address] = False
                node.clear()
            elif node.tag == ns + "row":
                node.clear()


def annotate_cells(content, sheet_name, cells):
    editable = {cell["address"]: True for cell in cells}
    coordinates = [(cell, coordinate_to_tuple(cell["address"])) for cell in cells]
    with ZipFile(BytesIO(content)) as package:
        _, ns, sheets = worksheet_parts(package)
        for region in regions(package, sheets[sheet_name], ns, editable):
            for cell, (row, col) in coordinates:
                if not region.covers(row, col):
                    continue
                address = cell["address"]
                if region.kind == "merged":
                    cell["merged_range"] = region.ref
                    if address == region.anchor:
                        continue
                else:
                    cell["formula_kind"] = "data_table" if region.kind == "dataTable" else region.kind
                    cell["anchor"], cell["ref"] = region.anchor, region.ref
                    if region.kind == "table_formula":
                        cell["warning"] = "Standalone TABLE result. Original range not available."
                editable[address] = False
    for cell in cells:
        cell["editable"] = editable[cell["address"]]
