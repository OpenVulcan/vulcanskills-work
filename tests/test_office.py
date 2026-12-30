"""Test the DSH skill handlers on synthetic Office files."""
import importlib
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "tests" / "fixtures"
TOOLS = {tool["id"]: tool for tool in json.loads((ROOT / "vulcan-skill.json").read_text(encoding="utf-8"))["tools"]}
sys.path.insert(0, str(ROOT / "python"))


def load_module(tool):
    return importlib.import_module(tool["entry"].removesuffix(".py").removeprefix("python/").replace("/", "."))


def invoke(entry, arguments):
    tool = TOOLS[entry.replace("-", "_")]
    return getattr(load_module(tool), tool["export"])(arguments, {})


def replace_fixture_xml(source: Path, target: Path, member_name: str, old: str, new: str) -> None:
    """Copy a synthetic Office ZIP, replacing one known XML text value.
    复制合成 Office ZIP 并替换一个已知的 XML 文本值。
    """
    # Encode replacement text so the fixture can exercise Unicode character offsets.
    # 编码替换文本，使样例能够验证 Unicode 字符偏移。
    before, after = old.encode("utf-8"), new.encode("utf-8")
    with ZipFile(source) as original, ZipFile(target, "w") as modified:
        for name in original.namelist():
            # Preserve every unrelated package member.
            # 保留归档中其他成员。
            content = original.read(name)
            if name == member_name:
                if before not in content:
                    raise ValueError(f"Fixture XML changed: {member_name}.")
                content = content.replace(before, after, 1)
            modified.writestr(name, content)


def write_pdf_fixture(path: Path, text: str) -> None:
    """Write a minimal one-page PDF with an ASCII text layer and valid cross-reference offsets.
    写入带有 ASCII 文本层和有效交叉引用偏移的最小单页 PDF。
    """
    # The synthetic page draws one literal string using a PDF standard font.
    # 合成页面使用 PDF 标准字体绘制一个字面字符串。
    stream = f"BT /F1 12 Tf 10 220 Td ({text}) Tj ET".encode("ascii")
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        (b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 240] "
         b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>"),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream",
    ]
    # Record each byte offset while assembling the PDF objects.
    # 写入 PDF 对象时记录每个对象的字节偏移。
    body = bytearray(b"%PDF-1.4\n")
    offsets = []
    for number, obj in enumerate(objects, 1):
        offsets.append(len(body))
        body.extend(f"{number} 0 obj\n".encode("ascii") + obj + b"\nendobj\n")
    # The trailer points at the exact cross-reference table appended below.
    # 文件尾部指向下方追加的精确交叉引用表。
    xref = len(body)
    body.extend(f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for offset in offsets:
        body.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
    body.extend(f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode("ascii"))
    path.write_bytes(body)


class OfficeEntryTests(unittest.TestCase):
    """Validate manifest-driven calls and their user-visible output contracts.
    验证清单驱动的调用及其面向用户的输出约定。
    """

    def result(self, entry: str, filename: str | Path, **arguments: object) -> dict:
        """Return the decoded user-visible result for a fixture and operation.
        返回指定样例与操作的用户可见结果。
        """
        return self.invoke(entry, path=str(FIXTURES / filename), **arguments)

    def invoke(self, entry: str, **arguments: object) -> dict:
        return invoke(entry, arguments)

    def test_readback_matches_individual_readers_and_hides_field_values_by_default(self):
        from unittest.mock import patch
        from work import office

        with TemporaryDirectory() as tmp:
            text = Path(tmp) / "page.pdf"
            write_pdf_fixture(text, "Delivered")
            files = [
                {"path": str(FIXTURES / "office.docx")},
                {"path": str(FIXTURES / "office.xlsx"), "ranges": [
                    {"sheet": "Data", "range": "C1:D1"}, {"sheet": "Hidden", "range": "A1"}]},
                {"path": str(FIXTURES / "office.pdf")},
                {"path": str(text), "start_page": 1, "end_page": 1},
            ]
            actions = ["docx_read_blocks", "xlsx_read_ranges", "pdf_inspect", "pdf_extract_text"]
            expected = [{"path": item["path"], "data": invoke(action, item)}
                        for action, item in zip(actions, files, strict=True)]
            with patch.object(office, "read_office_zip", wraps=office.read_office_zip) as read:
                result = self.invoke("document_readback", files=files)
                read.assert_called_once_with(files[1]["path"], ".xlsx")
            self.assertEqual(result["failed"], 0)
            self.assertEqual(result["results"], expected)
            self.assertNotIn("value", result["results"][2]["data"]["fields"][0])
            fields = self.invoke("document_readback", files=[dict(files[2], include_values=True)])
            self.assertIn("value", fields["results"][0]["data"]["fields"][0])

    def test_readback_combines_document_fields_and_selected_pages_from_one_snapshot(self):
        from unittest.mock import patch
        from work import office

        with TemporaryDirectory() as tmp:
            paths = []
            for department in ("Finance", "Human Resources", "Marketing"):
                path = str(Path(tmp) / (department + ".pdf"))
                self.result("pdf_fill_form", "office.pdf", output_path=path,
                            fields=[{"name": "Department", "value": department}])
                paths.append({"path": path})
            merged = str(Path(tmp) / "departments.pdf")
            self.invoke("pdf_compose", sources=paths, output_path=merged)
            fields = self.invoke("pdf_inspect", path=merged, include_values=True)
            for start in (1, 2):
                selection = dict(path=merged, start_page=start, end_page=3)
                text = self.invoke("pdf_extract_text", **selection)
                with patch.object(office, "open_pdf", wraps=office.open_pdf) as opened:
                    batch = self.invoke("document_readback", files=[
                        dict(selection, include_values=True), {"path": str(FIXTURES / "office.docx")}])
                    self.assertEqual(batch["failed"], 0, batch["results"][0].get("error"))
                    opened.assert_called_once_with(merged)
                data = batch["results"][0]["data"]
                self.assertEqual(data, {**fields, **text})
                self.assertEqual({item["value"] for item in data["fields"]},
                                 {"Finance", "Human Resources", "Marketing"})
                self.assertTrue(all(not item["read_only"] for item in data["fields"]))
                self.assertEqual([page["page"] for page in data["pages"]], list(range(start, 4)))

    def test_readback_limits_pdf_work_to_requested_evidence(self):
        from unittest.mock import patch

        path = str(FIXTURES / "office.pdf")
        pages = dict(path=path, start_page=1, end_page=1)
        with patch("work.office.pdf_page_text", side_effect=AssertionError("Unexpected text extraction")):
            check = self.invoke("document_readback", files=[dict(path=path, include_values=True)])
            fields = check["results"][0]["data"]
            self.assertIn("value", fields["fields"][0])
            self.assertNotIn("pages", fields)
        with patch("work.office.pdf_fields", side_effect=AssertionError("Unexpected form inspection")):
            check = self.invoke("document_readback", files=[pages])
            text = check["results"][0]["data"]
            self.assertNotIn("fields", text)
        with patch("work.office.form_value", side_effect=AssertionError("Unexpected value disclosure")):
            check = self.invoke("document_readback", files=[dict(pages, include_values=False)])
            data = check["results"][0]["data"]
            self.assertEqual(data["pages"], text["pages"])
            self.assertEqual(data["field_names"], fields["field_names"])
            self.assertNotIn("value", data["fields"][0])

    def test_readback_invalid_pdf_options_fail_only_their_item(self):
        from work.office import MAX_PDF_PAGES

        form = dict(path=str(FIXTURES / "office.pdf"), include_values=True)
        doc = dict(path=str(FIXTURES / "office.docx"))
        for options in (dict(start_page=1), dict(end_page=1), dict(start_page=2, end_page=1),
                        dict(start_page=1, end_page=MAX_PDF_PAGES + 1), dict(start_page=1, end_page=2),
                        dict(start_page=1, end_page=1, ranges=[]), dict(include_values="false")):
            with self.subTest(options=options):
                batch = self.invoke("document_readback", files=[dict(form, **options), doc])
                self.assertEqual(batch["failed"], 1)
                self.assertIn("error", batch["results"][0])
                self.assertIn("blocks", batch["results"][1]["data"])

    def test_readback_keeps_independent_results_and_refreshes_changed_files(self):
        with TemporaryDirectory() as tmp:
            page = Path(tmp) / "page.pdf"
            write_pdf_fixture(page, "Before")
            broken = Path(tmp) / "broken.docx"
            broken.write_bytes(b"invalid ZIP")
            item = {"path": str(page), "start_page": 1, "end_page": 1}
            result = self.invoke("document_readback", files=[
                {"path": str(broken)}, item, {"path": str(FIXTURES / "office.xlsx"),
                                              "ranges": [{"sheet": "Data", "range": "A1:XFD1048576"}]},
            ])
            self.assertEqual(result["failed"], 2)
            first, saved, last = result["results"]
            self.assertTrue(first["error"])
            self.assertTrue(last["error"])
            self.assertIn("Before", saved["data"]["pages"][0]["text"])
            write_pdf_fixture(page, "After")
            refreshed = self.invoke("document_readback", files=[item])
            self.assertIn("After", refreshed["results"][0]["data"]["pages"][0]["text"])

    def test_readback_isolates_malformed_workbook_xml(self):
        with TemporaryDirectory() as tmp:
            broken = Path(tmp) / "broken.xlsx"
            good = FIXTURES / "office.xlsx"
            with ZipFile(good) as original, ZipFile(broken, "w") as target:
                for member in original.namelist():
                    data = original.read(member)
                    target.writestr(member, data[:-12] if member == "[Content_Types].xml" else data)
            ranges = [dict(sheet="Data", range="C1")]
            files = [dict(path=str(good), ranges=ranges), dict(path=str(broken), ranges=ranges),
                     dict(path=str(FIXTURES / "office.docx"))]
            page = self.invoke("document_readback", files=files)
            self.assertEqual(page["failed"], 1)
            self.assertEqual([item["path"] for item in page["results"] if "data" in item],
                             [str(good), str(FIXTURES / "office.docx")])
            self.assertTrue(next(item for item in page["results"] if item["path"] == str(broken))["error"])

    def test_readback_paginates_by_encoded_bytes_without_losing_records(self):
        from openpyxl import Workbook
        from work.office import MAX_XLSX_CELL_CHARS, MAX_XLSX_REQUEST_CELLS
        from work.readback import READBACK_PAGE_BYTES
        with TemporaryDirectory() as tmp:
            book = Workbook()
            value = "审" * MAX_XLSX_CELL_CHARS
            for _ in range(MAX_XLSX_REQUEST_CELLS):
                book.active.append([value])
            files = []
            for number in range(4):
                path = Path(tmp) / f"{number}.xlsx"
                book.save(path)
                files.append(dict(path=str(path), ranges=[dict(sheet=book.active.title,
                                                              range=f"A1:A{MAX_XLSX_REQUEST_CELLS}")]))
            book.close()
            for invalid in [0, True, len(files) + 1]:
                with self.assertRaises(ValueError):
                    self.invoke("document_readback", files=files, start_file=invalid)
            paths = []
            start = 1
            while True:
                page = self.invoke("document_readback", files=files, start_file=start)
                self.assertLessEqual(len(json.dumps(page).encode()), READBACK_PAGE_BYTES)
                self.assertEqual(page["failed"], 0)
                self.assertTrue(page["results"])
                for item in page["results"]:
                    paths.append(item["path"])
                    cells = [cell for group in item["data"]["ranges"] for cell in group["cells"]]
                    self.assertEqual(len(cells), MAX_XLSX_REQUEST_CELLS)
                    self.assertTrue(all(cell["value"] == value for cell in cells))
                if "next_file" not in page:
                    break
                start = page["next_file"]
                self.assertEqual(start, len(paths) + 1)
            self.assertGreater(start, 1)
            self.assertEqual(paths, [item["path"] for item in files])

    def test_readback_oversize_single_item_is_bounded_and_does_not_block_following_items(self):
        from unittest.mock import patch
        from work.readback import READBACK_PAGE_BYTES
        files = [dict(path="large.pdf"), dict(path="small.pdf")]
        with patch("work.readback.read_saved_file", side_effect=[{"value": "x" * READBACK_PAGE_BYTES}, {"ok": True}]):
            page = self.invoke("document_readback", files=files)
        self.assertEqual(page["failed"], 1)
        self.assertTrue(page["results"][0]["error"])
        self.assertTrue(page["results"][1]["data"]["ok"])
        self.assertNotIn("next_file", page)

    def test_readback_rejects_duplicate_paths_invalid_combinations_and_oversize_batches(self):
        from unittest.mock import patch
        from work.readback import MAX_READBACK_FILES
        pdf = {"path": str(FIXTURES / "office.pdf")}
        word = {"path": str(FIXTURES / "office.docx")}
        schema = json.loads((ROOT / TOOLS["document_readback"]["inputSchema"]).read_text(encoding="utf-8"))
        self.assertEqual(schema["properties"]["files"]["maxItems"], MAX_READBACK_FILES)
        with patch("work.readback.read_saved_file") as read:
            for files in [[], [pdf, dict(pdf, include_values=True)],
                          [{"path": f"{i}.docx"} for i in range(MAX_READBACK_FILES + 1)]]:
                with self.assertRaises(ValueError):
                    self.invoke("document_readback", files=files)
            read.assert_not_called()
        invalid = [dict(word, start_page=1), dict(pdf, start_page=1, include_values=True),
                   {"path": str(FIXTURES / "office.xlsx")}, {"path": str(FIXTURES / "office.pptx")}]
        response = self.invoke("document_readback", files=invalid)
        self.assertEqual(response["failed"], len(invalid))
        self.assertTrue(all("error" in entry and "data" not in entry for entry in response["results"]))

    def test_pdf_inspect(self) -> None:
        """Confirm the tool returns page counts and interactive form names.
        确认工具返回页数和交互表单字段名。
        """
        # The synthetic PDF has one page and one form field.
        # 合成 PDF 只有一页和一个表单字段。
        result = self.result("pdf-inspect", "office.pdf")
        self.assertEqual(result["page_count"], 1)
        self.assertEqual(result["field_names"], ["Department"])

    def test_pdf_extract_text(self) -> None:
        """Confirm one-based selection extracts actual page text.
        确认一基范围能够提取实际页面文本。
        """
        # Request the first page through the same schema exposed to the host.
        # 使用暴露给宿主的同一套 Schema 请求第一页。
        result = self.result("pdf-extract-text", "office.pdf", start_page=1, end_page=1)
        self.assertEqual(result["pages"][0]["page"], 1)
        self.assertIn("Vulcan Work", result["pages"][0]["text"])

    def test_xlsx_list_sheets(self) -> None:
        """Confirm sheet identity and hidden state are preserved.
        确认工作表名称与隐藏状态得到保留。
        """
        # Hidden is a worksheet state and must be represented explicitly.
        # 隐藏属于工作表状态，需要显式返回。
        result = self.result("xlsx-list-sheets", "office.xlsx")
        self.assertIn({"name": "Hidden", "visibility": "hidden"}, result["sheets"])
        self.assertEqual(result["sheet_count"], 2)

    def test_workbook_map_preserves_ownership_and_has_per_file_continuations(self):
        from openpyxl import Workbook
        from work.office import MAX_LIST_ITEMS

        with TemporaryDirectory() as tmp:
            first = str(FIXTURES / "office.xlsx")
            second = str(Path(tmp) / "second.xlsx")
            book = Workbook()
            book.active.title = "Data"
            for i in range(MAX_LIST_ITEMS // 2):
                book.create_sheet(f"Other{i}")
            book.save(second)
            book.close()
            paths = [first, second]
            items = invoke("xlsx_list_sheets", {"paths": paths})["workbooks"]
            self.assertEqual([item["path"] for item in items], paths)
            self.assertEqual(items[0]["sheets"], self.result("xlsx-list-sheets", "office.xlsx")["sheets"])
            self.assertIsNone(items[0]["next_sheet"])
            self.assertNotIn("Hidden", [s["name"] for s in items[1]["sheets"]])
            tail = invoke("xlsx_list_sheets", {"path": second, "start_sheet": items[1]["next_sheet"]})
            self.assertEqual(items[1]["sheets"] + tail["sheets"], invoke("xlsx_list_sheets", {"path": second})["sheets"])
            with self.assertRaisesRegex(ValueError, "Workbook 2"):
                invoke("xlsx_list_sheets", {"paths": [first, "relative.xlsx"]})

    def test_workbook_map_rejects_ambiguous_or_unbounded_batches(self):
        from work.office import MAX_XLSX_WORKBOOKS
        schema = json.loads((ROOT / TOOLS["xlsx_list_sheets"]["inputSchema"]).read_text(encoding="utf-8"))
        self.assertEqual(schema["properties"]["paths"]["maxItems"], MAX_XLSX_WORKBOOKS)
        path = str(FIXTURES / "office.xlsx")
        for args in [{"paths": []}, {"path": path, "paths": [path]}, {"paths": [path], "limit": 1},
                     {"paths": [path, path]}, {"paths": [str(i) for i in range(MAX_XLSX_WORKBOOKS + 1)]}]:
            with self.assertRaises(ValueError):
                invoke("xlsx_list_sheets", args)

    def test_batch_reuses_covered_cells_only_on_the_same_sheet_and_snapshot(self):
        from unittest.mock import patch
        from work import office

        ranges = [dict(sheet="Data", range=ref) for ref in ("A1:C2", "$B$1:C2", "a1", "A1:C2")]
        ranges.append(dict(sheet="Hidden", range="A1"))
        expected = [self.result("xlsx-read-range", "office.xlsx", **r) for r in ranges]
        with patch.object(office, "read_cells", wraps=office.read_cells) as read:
            result = self.result("xlsx-read-ranges", "office.xlsx", ranges=ranges)
            self.assertEqual(result["ranges"], expected)
            self.assertEqual(read.call_count, 2)
            self.result("xlsx-read-ranges", "office.xlsx", ranges=ranges[:1])
            self.assertEqual(read.call_count, 3)

    def test_batch_ranges_share_a_snapshot_and_preserve_single_range_results(self):
        from unittest.mock import patch
        from work import office

        requested = [dict(sheet="Data", range="a1:C1"), dict(sheet="Hidden", range="A1"),
                     dict(sheet="Data", range="C1:D2")]
        expected = [self.result("xlsx-read-range", "office.xlsx", **selection) for selection in requested]
        with patch.object(office, "read_office_zip", wraps=office.read_office_zip) as read, \
                patch.object(office, "annotate_cells", wraps=office.annotate_cells) as annotate:
            batch = self.result("xlsx-read-ranges", "office.xlsx", ranges=requested)
            self.assertEqual(batch["ranges"], expected)
            read.assert_called_once()
            self.assertEqual(annotate.call_count, 2)

    def test_large_selections_stream_once_across_boundaries_in_all_readers(self):
        from unittest.mock import patch
        from work import office

        sizes = []
        original = office.read_cells

        def batches(*args):
            for batch in original(*args):
                sizes.append(len(batch))
                yield batch

        with patch.object(office, "read_cells", batches), \
                patch.object(office, "read_office_zip", wraps=office.read_office_zip) as opened:
            book = str(FIXTURES / "office.xlsx")
            wide = dict(sheet="Data", range="A1:CZ2")
            selected = [wide, dict(sheet="Hidden", range="A1:F10"), dict(sheet="Data", range="C1:D1")]
            result = self.result("xlsx-read-ranges", book, ranges=selected)
            self.assertEqual(sizes, [100, 100, 8, 60])
            self.assertEqual(opened.call_count, 1)
            whole, hidden, overlap = result["ranges"]
            self.assertEqual(whole, self.result("xlsx-read-range", book, **wide))
            self.assertEqual(overlap, self.result("xlsx-read-range", book, **selected[-1]))
            self.assertEqual([cell["address"] for cell in whole["cells"]],
                             [f"{office.get_column_letter(col)}{row}" for row in (1, 2) for col in range(1, 105)])
            self.assertEqual(len(hidden["cells"]), 60)
            self.assertEqual(next(c for c in whole["cells"] if c["address"] == "C1")["cached_value"], 42)
            for count in (2, 3):
                ranges = [dict(sheet=sheet, range=ref) for sheet, ref in
                          [("Data", "A1:F10"), ("Hidden", "A1:F10"), ("Data", "A11:F20")][:count]]
                checked = self.invoke("document_readback", files=[dict(path=book, ranges=ranges)])
                self.assertEqual(checked["failed"], 0)
                found = checked["results"][0]["data"]["ranges"]
                self.assertEqual(found, [self.result("xlsx-read-range", book, **item) for item in ranges])
                self.assertEqual(sum(len(r["cells"]) for r in found), 60 * count)

    def test_array_anchors_and_editability_span_batches(self):
        from openpyxl import Workbook
        from openpyxl.worksheet.formula import ArrayFormula
        from work import office

        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "large.xlsx"
            book = Workbook()
            sheet = book.active
            end = office.MAX_XLSX_CELLS + 1
            sheet["A1"] = ArrayFormula(ref=f"A1:A{end}", text=f"=B1:B{end}*2")
            book.save(path)
            book.close()
            selection = self.result("xlsx-read-range", path, sheet=sheet.title, range=f"A1:A{end}")
            last = selection["cells"][-1]
            self.assertEqual(last["address"], f"A{end}")
            self.assertFalse(last["editable"])
            self.assertEqual(last, self.result("xlsx-read-range", path, sheet=sheet.title, range=f"A{end}")["cells"][0])
            full = self.result("xlsx-read-range", path, sheet=sheet.title, range=f"A1:A{office.MAX_XLSX_REQUEST_CELLS}")
            self.assertEqual(len(full["cells"]), office.MAX_XLSX_REQUEST_CELLS)

    def test_batch_ranges_enforce_a_shared_budget_and_identify_invalid_sheet(self):
        first = dict(sheet="Data", range="A1:J10")
        extra = dict(sheet="Hidden", range="A1")
        for selections in [[], [extra] * 11, [dict(sheet="Data", range="A1:XFD1")]]:
            with self.assertRaises(ValueError):
                self.result("xlsx-read-ranges", "office.xlsx", ranges=selections)
        with self.assertRaisesRegex(ValueError, "2.*Missing"):
            self.result("xlsx-read-ranges", "office.xlsx", ranges=[extra, dict(sheet="Missing", range="A1")])
        batch = self.result("xlsx-read-ranges", "office.xlsx", ranges=[first])
        self.assertEqual(len(batch["ranges"][0]["cells"]), 100)

    def test_range_errors_report_workbook_scope_and_running_area_before_reading(self):
        from unittest.mock import patch
        from work import office

        with patch.object(office, "read_cells") as read:
            with self.assertRaises(ValueError) as missing:
                self.result("xlsx-read-ranges", "office.xlsx",
                            ranges=[dict(sheet="Data", range="B2"), dict(sheet="Other", range="A1")])
            for name in ["Data", "Hidden", "Other"]:
                self.assertIn(repr(name), str(missing.exception))
            with self.assertRaises(ValueError) as large:
                self.result("xlsx-read-ranges", "office.xlsx",
                            ranges=[dict(sheet="Data", range=ref) for ref in ["A1:J50", "A51:J100", "A101"]])
            self.assertIn("1001", str(large.exception))
            self.assertIn(str(office.MAX_XLSX_REQUEST_CELLS), str(large.exception))
            read.assert_not_called()

    def test_xlsx_range_contains_values_formulas_and_caches(self) -> None:
        """Confirm cached and uncached formulas, values, and blanks are distinguishable.
        确认可区分有缓存和无缓存的公式、普通值以及空白单元格。
        """
        # Include a blank column and row outside the recorded worksheet dimensions.
        # 包含一列和一行超出工作表记录维度的空白单元格。
        result = self.result("xlsx-read-range", "office.xlsx", sheet="Data", range="A1:E2")
        # Resolve returned cells by address rather than relying on their position.
        # 按地址定位返回单元格，无需依赖其位置。
        cells = {cell["address"]: cell for cell in result["cells"]}
        self.assertEqual(cells["A1"]["value"], "Label")
        self.assertEqual(cells["B1"]["value"], 6)
        self.assertEqual(cells["C1"]["formula"], "=B1*7")
        self.assertEqual(cells["C1"]["cached_value"], 42)
        self.assertEqual(cells["D1"]["kind"], "formula")
        self.assertIsNone(cells["D1"]["cached_value"])
        self.assertIsNone(cells["E1"]["value"])
        self.assertIsNone(cells["A2"]["value"])
        self.assertIsNone(cells["E2"]["value"])
        self.assertEqual(len(cells), 10)

    def test_out_of_bounds_pdf_range_fails(self) -> None:
        """Confirm invalid page selection surfaces an actionable error.
        确认无效页码范围会返回可操作的错误。
        """
        # There is no page two in the fixture.
        # 样例中没有第二页。
        with self.assertRaisesRegex(ValueError, "document has 1 pages"):
            invoke("pdf-extract-text", {
                "path": str(FIXTURES / "office.pdf"), "start_page": 2, "end_page": 2,
            })


    def test_word_blocks_keep_structure_and_comments(self) -> None:
        """Read a heading, a paragraph with a comment, and a table in document order.
        按文档顺序读取标题、带批注的段落和表格。
        """
        # The first page ends immediately after the heading.
        # 第一页仅包含标题。
        first = self.result("docx-read-blocks", "office.docx", limit=1)
        self.assertEqual(first["block_count"], 3)
        self.assertEqual(first["next_block"], 2)
        self.assertEqual(first["blocks"][0]["style_id"], "Heading1")
        # The rest demonstrates tab separators, comment anchors, and table cell order.
        # 剩余内容验证制表符、批注锚点和表格单元格顺序。
        rest = self.result("docx-read-blocks", "office.docx", start_block=first["next_block"])
        paragraph, table = rest["blocks"]
        self.assertEqual(paragraph["text"], "Review\tneeded")
        self.assertEqual(len(paragraph["comment_ids"]), 1)
        self.assertEqual(table["kind"], "table")
        self.assertEqual(table["text"], "Item\tTotal")
        self.assertIsNone(rest["next_block"])

    def test_word_comments_return_anchored_text_and_author(self) -> None:
        """Read the comment entry and match its identifier to the body reference.
        读取批注入口，并验证标识与正文引用对应。
        """
        # Page into the paragraph that anchors the fixture's single comment.
        # 定位到包含样例唯一批注锚点的正文段落。
        body = self.result("docx-read-blocks", "office.docx", start_block=2, limit=1)
        comments = self.result("docx-list-comments", "office.docx")
        self.assertEqual(comments["comment_count"], 1)
        # Compare the ID across entries so renumbering the source cannot invalidate the test.
        # 跨入口比较 ID，避免源文件重新编号影响测试。
        comment = comments["comments"][0]
        self.assertEqual([comment["id"]], body["blocks"][0]["comment_ids"])
        self.assertEqual(comment["author"], "Reviewer")
        self.assertEqual(comment["text"], "Confirm the figures.")

    def test_powerpoint_uses_presentation_order_and_shape_text(self) -> None:
        """Read reordered and hidden slides, grouped text, and table cells.
        读取重新排序及隐藏的幻灯片、组合文本和表格单元格。
        """
        # The first presented slide is stored as the second ZIP slide member.
        # 放映顺序的第一页存储于 ZIP 中的第二个幻灯片成员。
        first = self.result("pptx-extract-text", "office.pptx", limit=1)
        self.assertEqual(first["slide_count"], 2)
        self.assertEqual(first["next_slide"], 2)
        # The shape tree contains grouped text and a table, while notes live in a separate part.
        # 形状树包含组合文本和表格，演讲者备注位于独立部件。
        slide = first["slides"][0]
        self.assertTrue(slide["hidden"])
        self.assertEqual(slide["text"].splitlines(), ["Grouped content", "Item", "Total"])
        # Resume from the cursor to confirm exact slide membership and ordering.
        # 从游标处继续读取，确认范围和顺序。
        second = self.result("pptx-extract-text", "office.pptx", start_slide=first["next_slide"])
        self.assertEqual(second["slides"][0]["text"], "Original first")
        self.assertFalse(second["slides"][0]["hidden"])
        self.assertIsNone(second["next_slide"])


    def test_powerpoint_rejects_external_slide_relationships(self) -> None:
        """Reject external slide targets at the managed tool boundary.
        在受管工具边界拒绝外部幻灯片目标。
        """
        with TemporaryDirectory() as directory:
            # Change only the slide relationships of the synthetic fixture.
            # 仅修改合成样例中的幻灯片关系。
            path = Path(directory) / "external-slide.pptx"
            relations_name = "ppt/_rels/presentation.xml.rels"
            with ZipFile(FIXTURES / "office.pptx") as source, ZipFile(path, "w") as output:
                for member in source.infolist():
                    # The archive fixture never needs to reach an actual network host.
                    # 归档样例无需访问真实网络主机。
                    content = source.read(member)
                    if member.filename == relations_name:
                        root = ElementTree.fromstring(content)
                        for record in root:
                            if record.attrib["Type"].endswith("/slide"):
                                record.set("TargetMode", "External")
                                record.set("Target", "https://example.invalid/slide.xml")
                        content = ElementTree.tostring(root)
                    output.writestr(member.filename, content)
            with self.assertRaisesRegex(ValueError, "internal Office package relationship"):
                invoke("pptx-extract-text", {"path": str(path)})


    def test_pdf_continuation_recovers_full_page_text(self) -> None:
        """Read and reassemble all stored text from a long synthetic PDF page.
        读取并重组较长合成 PDF 页面中的全部存储文本。
        """
        with TemporaryDirectory() as directory:
            # The expected text exceeds the per-call budget.
            # 预期文本长度超过单次调用预算。
            path = Path(directory) / "long.pdf"
            expected = "Office page text " * 90
            write_pdf_fixture(path, expected)
            first = self.result("pdf-extract-text", path, start_page=1, end_page=1)["pages"][0]
            self.assertTrue(first["text_truncated"])
            # Resume the exact page at the offset returned by the first call.
            # 使用第一次调用返回的偏移续读同一页。
            second = self.result("pdf-extract-text", path, start_page=1, end_page=1,
                                 text_offset=first["next_text_offset"])["pages"][0]
            self.assertEqual(first["text"] + second["text"], expected)
            self.assertIsNone(second["next_text_offset"])

    def test_sheet_discovery_returns_a_usable_next_index(self) -> None:
        """Use one list page to discover the next hidden worksheet.
        使用一个工作表列表页定位下一张隐藏工作表。
        """
        # The first page contains the data sheet and exposes the hidden sheet's index.
        # 第一页包含数据表并返回下一张隐藏表的索引。
        first = self.result("xlsx-list-sheets", "office.xlsx", limit=1)
        self.assertEqual(first["sheets"][0]["name"], "Data")
        second = self.result("xlsx-list-sheets", "office.xlsx", start_sheet=first["next_sheet"])
        self.assertEqual(second["sheets"], [{"name": "Hidden", "visibility": "hidden"}])
        self.assertIsNone(second["next_sheet"])

    def test_excel_continuation_preserves_unicode_text(self) -> None:
        """Recover the full string value of a cell using its returned continuation.
        使用续读参数恢复单元格的完整字符串值。
        """
        with TemporaryDirectory() as directory:
            # Multibyte characters make byte and character offsets observably different.
            # 多字节字符使字节偏移和字符偏移可以被区分。
            path = Path(directory) / "long.xlsx"
            expected = "审核状态" * 58
            replace_fixture_xml(FIXTURES / "office.xlsx", path, "xl/worksheets/sheet1.xml", "Label", expected)
            first = self.result("xlsx-read-range", path, sheet="Data", range="A1")["cells"][0]
            self.assertTrue(first["value_truncated"])
            second = self.result("xlsx-read-range", path, sheet="Data", range="A1",
                                 text_offset=first["next_value_offset"])["cells"][0]
            self.assertEqual(first["value"] + second["value"], expected)
            self.assertIsNone(second["next_value_offset"])

    def test_word_continuation_recovers_full_paragraph(self) -> None:
        """Resume a long Word block without re-reading the preceding characters.
        续读较长 Word 内容块，避免重复读取前段字符。
        """
        with TemporaryDirectory() as directory:
            # Only the body fixture's first text run changes.
            # 仅替换正文样例的首个文本片段。
            path = Path(directory) / "long.docx"
            expected = "工作文档" * 280
            replace_fixture_xml(FIXTURES / "office.docx", path, "word/document.xml", "Vulcan Work", expected)
            first = self.result("docx-read-blocks", path, limit=1)["blocks"][0]
            self.assertEqual(first["style_id"], "Heading1")
            second = self.result("docx-read-blocks", path, limit=1,
                                 text_offset=first["next_text_offset"])["blocks"][0]
            self.assertEqual(first["text"] + second["text"], expected)
            self.assertIsNone(second["next_text_offset"])

    def test_powerpoint_notes_are_optional_and_can_be_resumed(self) -> None:
        """Keep speaker notes separate and paginate their text independently.
        单独返回演讲者备注，并独立继续读取备注文本。
        """
        with TemporaryDirectory() as directory:
            # The fixture's first presented slide is the one with a stored notes part.
            # 样例按放映顺序的第一页具有已保存的备注部件。
            path = Path(directory) / "notes.pptx"
            expected = "演讲提示" * 270
            replace_fixture_xml(FIXTURES / "office.pptx", path, "ppt/notesSlides/notesSlide1.xml",
                                "Speaker notes are outside slide text", expected)
            plain = self.result("pptx-extract-text", path, limit=1)["slides"][0]
            self.assertNotIn("notes", plain)
            first = self.result("pptx-extract-text", path, limit=1, include_notes=True)["slides"][0]
            self.assertEqual(first["text"], plain["text"])
            self.assertTrue(first["notes"]["text_truncated"])
            second = self.result("pptx-extract-text", path, limit=1, include_notes=True,
                                 notes_offset=first["notes"]["next_text_offset"])["slides"][0]
            self.assertEqual(first["notes"]["text"] + second["notes"]["text"], expected)
            self.assertIsNone(second["notes"]["next_text_offset"])


    def test_workspace_intermediate_is_unique_and_cleanup_requires_success_and_receipt(self):
        from work.write_pdf_xlsx import pdf_compose
        from work.pdf_forms import pdf_fill_form

        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            context = dict(workspace=str(root))
            original = FIXTURES / "office.pdf"
            args = dict(sources=[dict(path=str(original))], intermediate=True)
            final = root / "final.pdf"
            for bad in [dict(args, output_path=str(final)), dict(args, intermediate=False)]:
                with self.assertRaises(ValueError):
                    pdf_compose(bad, context)
            self.assertEqual(list(root.iterdir()), [])
            first, other = (pdf_compose(args, context) for _ in range(2))
            path, second = Path(first["output_path"]), Path(other["output_path"])
            self.assertEqual(path.parent, root)
            self.assertNotEqual(path, second)
            self.assertFalse(final.exists())
            host = dict(context, host=dict(stage_identity=first["stage_identity"]))
            fill = dict(path=str(path), fields=[dict(name="Department", value="Sales")], output_path=str(final))
            with self.assertRaises(FileExistsError):
                pdf_fill_form(dict(fill, output_path=str(second)), host)
            self.assertTrue(path.exists())
            pdf_fill_form(dict(fill, output_path=str(root / "unowned.pdf")), context)
            self.assertTrue(path.exists())
            self.assertTrue(pdf_fill_form(fill, host)["intermediate_removed"])
            self.assertFalse(path.exists())
            self.assertTrue(second.exists())
            self.assertEqual(self.result("pdf-inspect", final, include_values=True)["fields"][0]["value"], "Sales")
            host["host"]["stage_identity"] = other["stage_identity"]
            second.write_bytes(second.read_bytes() + b"\n")
            result = pdf_fill_form(dict(fill, path=str(second), output_path=str(root / "copy.pdf")), host)
            self.assertFalse(result["intermediate_removed"])
            self.assertTrue(second.exists())

    def test_cleanup_cannot_delete_a_concurrent_replacement(self):
        from unittest.mock import patch
        from work import output_files
        for collision in (False, True):
            with self.subTest(collision=collision), TemporaryDirectory() as tmp:
                path = Path(tmp) / ".vulcan-work-stage.pdf"
                path.write_bytes(b"original")
                identify = output_files.file_identity
                context = dict(workspace=tmp, host=dict(stage_identity=identify(path)))

                def replace_after_check(file):
                    snapshot = identify(file)
                    if file == path:
                        replacement = path.with_name("new.pdf")
                        replacement.write_bytes(b"replacement")
                        replacement.replace(path)
                    elif collision:
                        path.write_bytes(b"third")
                    return snapshot

                with patch.object(output_files, "file_identity", side_effect=replace_after_check):
                    result = output_files.finish_stage(dict(path=str(path)), context)
                self.assertFalse(result["intermediate_removed"])
                self.assertEqual(Path(result["recovery_path"]).read_bytes(), b"replacement")
                self.assertEqual(path.read_bytes(), b"third" if collision else b"replacement")
                if not collision:
                    self.assertEqual(list(Path(tmp).iterdir()), [path])

    def test_partial_batch_collision_rolls_back_only_unchanged_files(self):
        from work.output_files import write_new_files
        with TemporaryDirectory() as folder:
            first, second = [Path(folder, n + ".png") for n in ("first", "second")]
            def collide(stream):
                second.write_bytes(b"concurrent")
                stream.write(b"second")
            with self.assertRaises(FileExistsError):
                write_new_files([(str(first), lambda stream: stream.write(b"first")), (str(second), collide)], ".png")
            self.assertFalse(first.exists())
            self.assertEqual(second.read_bytes(), b"concurrent")
            self.assertEqual(list(Path(folder).iterdir()), [second])

    def test_preview_reopens_pdf_and_verifies_known_page_count(self):
        from work.office_render import pptx_export_preview
        from pypdf.errors import PdfReadError
        with TemporaryDirectory() as folder:
            source, target = Path(folder, "host.pdf"), Path(folder, "out.pdf")
            args = dict(path="deck.pptx", output_path=str(target))
            host = dict(format="pdf", file=str(source), missingFonts=[])
            source.write_bytes(b"%PDF-1.7\n")
            with self.assertRaises((ValueError, PdfReadError)):
                pptx_export_preview(args, dict(host=host))
            self.assertFalse(target.exists())
            host["file"] = str(FIXTURES / "office.pdf")
            host["pageCount"] = 1000
            with self.assertRaises(ValueError):
                pptx_export_preview(args, dict(host=host))
            self.assertFalse(target.exists())
            del host["pageCount"]
            pptx_export_preview(args, dict(host=host))
            self.assertEqual(target.read_bytes(), Path(host["file"]).read_bytes())

    def test_recalculation_checks_sheets_cells_and_table_definitions_before_cleanup(self):
        from openpyxl import Workbook, load_workbook
        from openpyxl.worksheet.table import Table, TableColumn, TableFormula
        from work.xlsx_recalculate import save_recalculated
        with TemporaryDirectory() as folder:
            source, converted = (Path(folder, part + ".xlsx") for part in ("source", "converted"))
            book = Workbook()
            sheet = book.active
            sheet.append(["Input", "Total"])
            sheet.append([10, "=A2+1"])
            sheet.add_table(Table(displayName="Costs", ref="A1:B2", tableColumns=[
                TableColumn(id=1, name="Input"),
                TableColumn(id=2, name="Total", calculatedColumnFormula=TableFormula(attr_text="A2+1"))]))
            book.create_sheet("Another")
            book.save(source)
            book.close()
            for case in ("unchanged", "flattened", "rewritten", "sheet", "column"):
                book = load_workbook(source)
                if case == "flattened":
                    book.active["B2"] = 11
                if case == "rewritten":
                    book.active["B2"] = "=A2+2"
                if case == "sheet":
                    del book["Another"]
                if case == "column":
                    book.active.tables["Costs"].tableColumns[1].calculatedColumnFormula = None
                book.save(converted)
                book.close()
                data = converted.read_bytes()
                if case == "unchanged":
                    with ZipFile(converted) as src, ZipFile(Path(folder, "cached.xlsx"), "w") as dest:
                        for item in src.namelist():
                            dest.writestr(item, src.read(item).replace(b"</f><v></v>", b"</f><v>11</v>"))
                    data = Path(folder, "cached.xlsx").read_bytes()
                result = save_recalculated(str(source), str(Path(folder, case + ".xlsx")), data)
                self.assertEqual(bool(result.get("formula_structure_changed")), case != "unchanged", case)

    def test_recalculation_preserves_edited_intermediate_when_array_is_flattened(self):
        from openpyxl import Workbook, load_workbook
        from openpyxl.worksheet.formula import ArrayFormula
        from work.write_pdf_xlsx import xlsx_edit
        from work.office_render import xlsx_recalculate
        with TemporaryDirectory() as tmp:
            source, converted, final = (Path(tmp) / f"{part}.xlsx" for part in ("source", "converted", "final"))
            book = Workbook()
            sheet = book.active
            sheet["A1"], sheet["A2"] = 1, 2
            sheet["B1"] = ArrayFormula(ref="B1:B2", text="=A1:A2*10")
            book.save(source)
            book.close()
            edited = xlsx_edit(dict(path=str(source), intermediate=True, sheets=[
                dict(sheet=sheet.title, cells=[dict(address="A2", value=4)])]), dict(workspace=tmp))
            path = Path(edited["output_path"])
            original = path.read_bytes()
            book = load_workbook(path)
            book.active["B1"], book.active["B2"] = 10, 40
            book.save(converted)
            book.close()
            host = dict(file=str(converted), format="xlsx", missingFonts=[])
            args = dict(path=str(path), output_path=str(final))
            context = dict(workspace=tmp, host=dict(host, stage_identity=edited["stage_identity"]))
            saved = xlsx_recalculate(args, context)
            self.assertFalse(saved["intermediate_removed"])
            self.assertEqual(saved["recovery_path"], str(path))
            self.assertEqual(path.read_bytes(), original)
            self.assertTrue(final.is_file())
            ordinary = xlsx_recalculate(dict(path=str(source), output_path=str(Path(tmp) / "other.xlsx")),
                                        dict(workspace=tmp, host=host))
            self.assertNotIn("recovery_path", ordinary)
            context["host"]["file"] = str(path)
            retry = xlsx_recalculate(dict(args, output_path=str(Path(tmp) / "retry.xlsx")), context)
            self.assertTrue(retry["intermediate_removed"])
            self.assertFalse(path.exists())

    def test_pdf_compose_copies_pages_in_requested_order(self) -> None:
        """Write a merged PDF, then read the generated pages and check the originals.
        写入合并 PDF，再读回生成的页面并核对源文件。
        """
        with TemporaryDirectory() as directory:
            # Two different synthetic PDFs make ordering observable.
            # 两份不同的合成 PDF 使页面顺序可以验证。
            folder = Path(directory)
            first = folder / "first.pdf"
            second = folder / "second.pdf"
            output = folder / "combined.pdf"
            write_pdf_fixture(first, "First page")
            write_pdf_fixture(second, "Second page")
            before = first.read_bytes(), second.read_bytes()
            result = self.invoke("pdf-compose", sources=[{"path": str(second)}, {"path": str(first), "start_page": 1}],
                                 output_path=str(output))
            self.assertEqual(result["page_count"], 2)
            pages = self.result("pdf-extract-text", output, start_page=1, end_page=2)["pages"]
            self.assertEqual([page["text"] for page in pages], ["Second page", "First page"])
            self.assertEqual((first.read_bytes(), second.read_bytes()), before)

    def test_merge_reports_only_selected_form_values_and_only_when_requested(self):
        with TemporaryDirectory() as directory:
            folder = Path(directory)
            sources = []
            for name in ["Red", "Blue"]:
                source = folder / (name + ".pdf")
                self.result("pdf-fill-form", "office.pdf", output_path=str(source),
                            fields=[dict(name="Department", value=name)])
                sources.append(dict(path=str(source)))
            first = self.invoke("pdf-compose", sources=sources, output_path=str(folder / "first.pdf"))
            self.assertTrue(all("value" not in item for item in first["field_map"]))
            self.assertNotIn("Blue", json.dumps(first))
            path = folder / "selected.pdf"
            selected = self.invoke("pdf-compose", sources=[dict(path=first["output_path"], start_page=2),
                                                           sources[0]], include_values=True, output_path=str(path))
            mapping = selected["field_map"]
            self.assertEqual([(item["source"], item["value"]) for item in mapping], [(1, "Blue"), (2, "Red")])
            actual = self.result("pdf-inspect", path, include_values=True)["fields"]
            self.assertEqual({m["to"]: m["value"] for m in mapping}, {f["name"]: f["value"] for f in actual})

    def test_pdf_compose_keeps_repeated_forms_independently_fillable(self):
        with TemporaryDirectory() as directory:
            folder = Path(directory)
            sources = []
            for value in ("Finance", "Engineering"):
                source = folder / (value + ".pdf")
                self.result("pdf-fill-form", "office.pdf", output_path=str(source),
                            fields=[dict(name="Department", value=value)])
                sources.append(dict(path=str(source), start_page=1, end_page=1))
            merged, edited = folder / "merged.pdf", folder / "edited.pdf"
            self.invoke("pdf-compose", sources=sources, output_path=str(merged))
            fields = self.result("pdf-inspect", merged, include_values=True)["fields"]
            self.assertEqual(self.result("document-inspect", merged)["field_count"], 2)
            self.assertEqual(len(fields), 2)
            names = {field["value"]: field["name"] for field in fields}
            self.assertEqual(set(names), {"Finance", "Engineering"})
            self.assertNotEqual(names["Finance"], names["Engineering"])
            self.result("pdf-fill-form", merged, output_path=str(edited),
                        fields=[dict(name=names["Finance"], value="HR")])
            updated = self.result("pdf-inspect", edited, include_values=True)["fields"]
            self.assertEqual({field["name"]: field["value"] for field in updated},
                             {names["Finance"]: "HR", names["Engineering"]: "Engineering"})
            for source in sources:
                self.assertEqual(self.result("pdf-inspect", source["path"])["field_names"], ["Department"])

    def test_pdf_compose_separates_mapping_names_that_override_parent_paths(self):
        from pypdf import PdfWriter
        from pypdf.generic import NameObject, TextStringObject

        with TemporaryDirectory() as directory:
            source, merged, updated = (Path(directory) / name for name in ("source.pdf", "merged.pdf", "updated.pdf"))
            writer = PdfWriter(clone_from=str(FIXTURES / "office.pdf"))
            field = writer.get_fields()["Department"].indirect_reference.get_object()
            field[NameObject("/TM")] = TextStringObject("dept_id")
            writer.write(str(source))
            writer.close()
            self.invoke("pdf-compose", sources=[dict(path=str(source))] * 2, output_path=str(merged))
            names = self.result("pdf-inspect", merged)["field_names"]
            self.assertEqual(len(set(names)), 2)
            self.result("pdf-fill-form", merged, output_path=str(updated),
                        fields=[dict(name=name, value=name) for name in names])
            fields = self.result("pdf-inspect", updated, include_values=True)["fields"]
            self.assertEqual({field["name"]: field["value"] for field in fields}, {name: name for name in names})

    def test_pdf_compose_preserves_uncontested_form_names(self):
        with TemporaryDirectory() as directory:
            plain, merged = Path(directory) / "plain.pdf", Path(directory) / "merged.pdf"
            write_pdf_fixture(plain, "Plain")
            self.invoke("pdf-compose", sources=[dict(path=str(plain)), dict(path=str(FIXTURES / "office.pdf"))],
                        output_path=str(merged))
            self.assertEqual(self.result("pdf-inspect", merged)["field_names"], ["Department"])

    def test_office_writers_never_replace_an_existing_output(self) -> None:
        """Verify that an existing output remains byte-for-byte unchanged.
        验证已有输出文件的字节完全不变。
        """
        with TemporaryDirectory() as directory:
            # Occupy the path with a sentinel before calling the real writer.
            # 在调用实际写入工具前用哨兵内容占用输出路径。
            output = Path(directory) / "existing.pdf"
            output.write_bytes(b"keep existing bytes")
            with self.assertRaisesRegex(FileExistsError, "already exists"):
                invoke("pdf-compose", {"sources": [{"path": str(FIXTURES / "office.pdf")}],
                                                   "output_path": str(output)})
            self.assertEqual(output.read_bytes(), b"keep existing bytes")
            self.assertEqual(list(output.parent.glob(".vulcan-work-*.tmp")), [])

    def test_excel_writer_distinguishes_literal_text_and_formulas(self) -> None:
        """Create a workbook and read literal values and explicit formulas back.
        新建工作簿并读回字面量值和显式公式。
        """
        with TemporaryDirectory() as directory:
            # A leading equals sign is ordinary text unless supplied through formula.
            # 除非通过 formula 提供，开头的等号仍是普通文本。
            output = Path(directory) / "汇总.xlsx"
            result = self.invoke("xlsx-write-cells", output_path=str(output), sheet="汇总", cells=[
                {"address": "A1", "value": "=1+1"}, {"address": "B1", "formula": "=1+1"},
                {"address": "C1", "value": True},
            ])
            self.assertEqual(result["cells_written"], 3)
            data = self.result("xlsx-read-range", output, sheet="汇总", range="A1:C1")
            literal, formula, boolean = data["cells"]
            self.assertEqual(literal["value"], "=1+1")
            self.assertEqual(formula["formula"], "=1+1")
            self.assertIsNone(formula["cached_value"])
            self.assertIs(boolean["value"], True)

    def test_excel_writer_clears_a_cell_in_a_new_copy(self) -> None:
        """Clear a cell while preserving the source file and other worksheets.
        清除一个单元格，同时保留源文件和其他工作表。
        """
        with TemporaryDirectory() as directory:
            # Use the existing workbook fixture and save to a separate path.
            # 使用现有工作簿样例并保存到独立路径。
            source = FIXTURES / "office.xlsx"
            before = source.read_bytes()
            output = Path(directory) / "edited.xlsx"
            self.invoke("xlsx-write-cells", path=str(source), output_path=str(output), sheet="Data",
                        cells=[{"address": "A1", "value": None}])
            cells = self.result("xlsx-read-range", output, sheet="Data", range="A1:B1")["cells"]
            self.assertIsNone(cells[0]["value"])
            self.assertEqual(cells[1]["value"], 6)
            self.assertEqual(self.result("xlsx-list-sheets", output)["sheet_count"], 2)
            self.assertEqual(source.read_bytes(), before)

    def test_word_writer_creates_and_appends_to_a_copy(self) -> None:
        """Create a Word document and append formatted paragraphs to its copy.
        新建 Word 文档，并向其副本追加带结构的段落。
        """
        with TemporaryDirectory() as directory:
            # Use the public tool to create the initial Word document.
            # 使用公开工具创建初始 Word 文档。
            source = Path(directory) / "new.docx"
            output = source.with_name("edited.docx")
            self.invoke("docx-append-paragraphs", output_path=str(source),
                        paragraphs=[{"text": "进展", "heading_level": 2}])
            before = source.read_bytes()
            self.invoke("docx-append-paragraphs", path=str(source), output_path=str(output),
                        paragraphs=[{"text": "第一行\n第二行\t确认为空格之外的制表符"}])
            blocks = self.result("docx-read-blocks", output)["blocks"]
            self.assertEqual(blocks[0]["style_id"], "Heading2")
            self.assertEqual(blocks[0]["outline_level"], 1)
            self.assertEqual(blocks[1]["text"], "第一行\n第二行\t确认为空格之外的制表符")
            self.assertEqual(source.read_bytes(), before)


    def test_powerpoint_writer_replaces_across_styled_runs(self) -> None:
        """Replace text spanning two runs and preserve unrelated slide content.
        替换跨两个文本片段的文字，并保留无关的幻灯片内容。
        """
        with TemporaryDirectory() as directory:
            # The first slide in presentation order is stored as slide2.xml.
            # 放映顺序的第一页存储在 slide2.xml 中。
            source = Path(directory) / "source.pptx"
            output = source.with_name("updated.pptx")
            replace_fixture_xml(FIXTURES / "office.pptx", source, "ppt/slides/slide2.xml",
                                "Grouped content", 'Grouped </a:t></a:r><a:r><a:rPr b="1"/><a:t>content')
            before = source.read_bytes()
            data = self.invoke("pptx-replace-text", path=str(source), output_path=str(output), slide=1,
                               find="Grouped content", replacement="已审核", expected_matches=1)
            self.assertEqual(data["matches_replaced"], 1)
            first, second = self.result("pptx-extract-text", output, include_notes=True)["slides"]
            self.assertEqual(first["text"].splitlines(), ["已审核", "Item", "Total"])
            self.assertTrue(first["notes"]["text"])
            self.assertEqual(second["text"], "Original first")
            self.assertEqual(source.read_bytes(), before)

    def test_powerpoint_writer_rejects_a_stale_match_count(self) -> None:
        """Reject a changed match count without publishing an output file.
        拒绝有变化的匹配数量，并且不发布输出文件。
        """
        with TemporaryDirectory() as directory:
            # Ask to replace two occurrences where the fixture has exactly one.
            # 样例只有一处匹配，故意请求替换两处。
            output = Path(directory) / "unexpected.pptx"
            with self.assertRaisesRegex(ValueError, "found 1"):
                invoke("pptx-replace-text", {
                    "path": str(FIXTURES / "office.pptx"), "output_path": str(output), "slide": 1,
                    "find": "Grouped content", "replacement": "Updated", "expected_matches": 2,
                })
            self.assertFalse(output.exists())


    def test_pdf_fills_form_values_in_a_copy(self) -> None:
        """Fill a form widget and verify its value through the read entry.
        填写一个表单部件，并通过读取入口验证其值。
        """
        with TemporaryDirectory() as directory:
            # Start from the interactive PDF stored as a synthetic fixture.
            # 从保存为合成样例的交互式 PDF 开始。
            source = FIXTURES / "office.pdf"
            original = source.read_bytes()
            output = Path(directory) / "filled.pdf"
            result = self.invoke("pdf-fill-form", path=str(source), output_path=str(output),
                                 fields=[{"name": "Department", "value": "Finance"}])
            self.assertEqual(result["fields_written"], 1)
            fields = self.result("pdf-inspect", output, include_values=True)["fields"]
            self.assertEqual(fields[0]["value"], "Finance")
            self.assertEqual(source.read_bytes(), original)

    def test_excel_writer_preserves_chart_and_drawing_parts(self) -> None:
        """Write a real chart workbook while preserving unrelated package bytes.
        写入带有实际图表的工作簿，同时保留无关的包字节。
        """
        with TemporaryDirectory() as directory:
            # Include nontrivial drawing and chart relationship parts in the input.
            # 在输入中包含非平凡的绘图和图表关系部件。
            source = FIXTURES / "chart.xlsx"
            output = Path(directory) / "edited.xlsx"
            self.invoke("xlsx-write-cells", path=str(source), output_path=str(output), sheet="Data",
                        cells=[{"address": "B2", "value": 17}, {"address": "H15", "formula": "=B2+1"}])
            with ZipFile(source) as original, ZipFile(output) as edited:
                for part in original.namelist():
                    if part.startswith(("xl/charts/", "xl/drawings/")):
                        self.assertEqual(edited.read(part), original.read(part))
            self.assertEqual(self.result("xlsx-read-range", output, sheet="Data", range="B2")["cells"][0]["value"], 17)
            self.assertEqual(self.result("xlsx-read-range", output, sheet="Data", range="H15")["cells"][0]["formula"], "=B2+1")

    def test_word_edits_existing_paragraph_and_table_cell(self) -> None:
        """Update a paragraph and cell without replacing the source document.
        更新段落和表格单元格，同时保留源文档。
        """
        with TemporaryDirectory() as directory:
            # Apply two edits to distinct copies and compare the final body structure.
            # 在不同副本上应用两次编辑，并比较最终正文结构。
            folder = Path(directory)
            first, final = folder / "paragraph.docx", folder / "table.docx"
            source = FIXTURES / "office.docx"
            original = source.read_bytes()
            self.invoke("docx-replace-text", path=str(source), output_path=str(first),
                        block=2, find="Review", replacement="Approval", expected_matches=1)
            self.invoke("docx-replace-text", path=str(first), output_path=str(final),
                        block=3, row=1, column=2, find="Total", replacement="Amount", expected_matches=1)
            result = self.result("docx-read-blocks", final)
            self.assertEqual(result["blocks"][1]["text"], "Approval\tneeded")
            self.assertEqual(result["blocks"][2]["text"], "Item\tAmount")
            self.assertEqual(self.result("docx-list-comments", final)["comment_count"], 1)
            self.assertEqual(source.read_bytes(), original)


    def test_powerpoint_appends_and_removes_slides_with_orphan_notes(self) -> None:
        """Append a slide and physically remove the old slide's orphan notes.
        追加一张幻灯片，并实际清除被删幻灯片的孤立备注。
        """
        with TemporaryDirectory() as directory:
            # The fixture's first presentation position is its second stored slide.
            # 样例按放映顺序的第一页是存储顺序的第二页。
            folder = Path(directory)
            added, removed = folder / "added.pptx", folder / "removed.pptx"
            source = FIXTURES / "office.pptx"
            self.invoke("pptx-append-slides", path=str(source), output_path=str(added),
                        slides=[{"title": "Decision", "body": ["Approved for Q4"]}])
            self.invoke("pptx-remove-slides", path=str(added), output_path=str(removed), slides=[1])
            slides = self.result("pptx-extract-text", removed)["slides"]
            self.assertEqual([slide["text"] for slide in slides], ["Original first", "Decision\nApproved for Q4"])
            with ZipFile(removed) as archive:
                self.assertNotIn("ppt/slides/slide2.xml", archive.namelist())
                self.assertNotIn("ppt/notesSlides/notesSlide1.xml", archive.namelist())

    def test_powerpoint_rejects_removing_all_slides_before_writing(self) -> None:
        """Reject a complete removal and retain both the source and the unused output path.
        拒绝删光幻灯片，保持源文件不变且不创建输出文件。
        """
        with TemporaryDirectory() as directory:
            # Derive every presentation position from the actual fixture.
            # 从样例实际结果派生全部放映位置。
            source = FIXTURES / "office.pptx"
            original = source.read_bytes()
            slide_count = self.result("pptx-extract-text", source)["slide_count"]
            output = Path(directory) / "empty.pptx"
            with self.assertRaises(ValueError):
                invoke("pptx-remove-slides", {
                    "path": str(source), "output_path": str(output),
                    "slides": list(range(1, slide_count + 1)),
                })
            self.assertFalse(output.exists())
            self.assertEqual(source.read_bytes(), original)

    def test_inventory_keeps_visibility_caches_notes_and_pagination(self):
        word = self.result("document-inspect", "office.docx", limit=1)
        self.assertEqual(word["comment_count"], 1)
        self.assertEqual(word["table_count"], 1)
        self.assertEqual(word["next_start"], 2)
        self.assertEqual(len(word["blocks"]), 1)
        slides = self.result("document-inspect", "office.pptx")
        self.assertTrue(any(slide["has_notes"] and slide["hidden"] for slide in slides["slides"]))
        self.assertTrue(self.result("document-inspect", "office.pdf")["pages"][0]["has_text"])
        self.assertFalse(self.result("document-inspect", "scan.pdf")["pages"][0]["has_text"])
        book = self.result("document-inspect", "office.xlsx")
        sheets = {s["name"]: s for s in book["sheets"]}
        self.assertEqual(sheets["Hidden"]["visibility"], "hidden")
        self.assertEqual(sheets["Data"]["formula_count"], 2)
        self.assertEqual(sheets["Data"]["cached_formula_count"], 1)

    def test_sheet_range_ignores_empty_formatted_cells(self):
        from openpyxl import Workbook
        from openpyxl.styles import Font
        with TemporaryDirectory() as directory:
            source = Path(directory) / "sparse.xlsx"
            workbook = Workbook()
            workbook.active["F25"].font = Font(bold=True)
            data = workbook.create_sheet("Sparse")
            data["F5"] = 0
            data["Z41"] = False
            data["A1"].font = Font(bold=True)
            workbook.save(source)
            empty, sparse = self.result("document-inspect", source)["sheets"]
            self.assertTrue(empty["empty"])
            self.assertIsNone(empty["used_range"])
            self.assertEqual(sparse["used_range"], "F5:Z41")

    def test_word_batch_has_one_commit_and_no_partial_output(self):
        with TemporaryDirectory() as directory:
            target = Path(directory) / "copy.docx"
            changes = [dict(block=2, find="Review", replacement="Approval", expected_matches=1),
                       dict(block=3, row=1, column=2, find="Total", replacement="Sum", expected_matches=2)]
            def batch():
                return self.result("docx-edit", "office.docx", output_path=str(target), replacements=changes,
                                   paragraphs=[{"text": "Decision", "heading_level": 2}])
            with self.assertRaisesRegex(ValueError, r"Replacement 2 .*block 3, row 1, column 2.*2 .*1"):
                batch()
            self.assertFalse(target.exists())
            changes[-1]["expected_matches"] = 1
            self.assertEqual(batch()["matches_replaced"], 2)
            blocks = self.result("docx-read-blocks", target)["blocks"]
            self.assertTrue(any("Approval" in block["text"] for block in blocks))
            self.assertTrue(any("Sum" in block["text"] for block in blocks))
            self.assertEqual(blocks[-1]["text"], "Decision")
            self.assertEqual(self.result("docx-list-comments", target)["comment_count"], 1)
            with self.assertRaises(FileExistsError):
                batch()

    def test_presentation_batch_uses_original_positions_and_preserves_hidden_notes(self):
        with TemporaryDirectory() as directory:
            target = Path(directory) / "copy.pptx"
            def batch(remove):
                return self.result("pptx-edit", "office.pptx", output_path=str(target),
                                   replacements=[dict(slide=1, find="Grouped", replacement="Edited", expected_matches=1),
                                                 dict(slide=1, find="Edited", replacement="Checked", expected_matches=1)],
                                   remove_slides=remove, append_slides=[{"title": "Conclusion"}])
            with self.assertRaises(ValueError):
                batch([1])
            self.assertFalse(target.exists())
            self.assertEqual(batch([2])["slide_count"], 2)
            first, last = self.result("pptx-extract-text", target, include_notes=True)["slides"]
            self.assertTrue(first["hidden"] and first["notes"]["text"])
            self.assertIn("Checked", first["text"])
            self.assertEqual(last["text"], "Conclusion")

    def test_workbook_batch_clears_caches_across_sheets(self):
        with TemporaryDirectory() as directory:
            target = Path(directory) / "copy.xlsx"
            sheets = [dict(sheet="Data", cells=[dict(address="A1", value=700)]),
                      dict(sheet="Missing", cells=[dict(address="C5", formula="=Data!A1+1")])]
            def batch():
                return self.result("xlsx-edit", "office.xlsx", output_path=str(target), sheets=sheets)
            with self.assertRaises(ValueError):
                batch()
            self.assertFalse(target.exists())
            sheets[-1]["sheet"] = "Hidden"
            self.assertEqual(batch()["cells_written"], 2)
            book = self.result("document-inspect", target)
            self.assertTrue(all(sheet["cached_formula_count"] == 0 for sheet in book["sheets"]))
            self.assertTrue(any(sheet["visibility"] == "hidden" for sheet in book["sheets"]))
            cell = self.result("xlsx-read-range", target, sheet="Hidden", range="C5")["cells"][0]
            self.assertEqual(cell["formula"], "=Data!A1+1")

    def test_workbook_edit_clears_grouped_results_without_removing_formulas_or_inputs(self):
        from openpyxl import Workbook, load_workbook
        from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

        with TemporaryDirectory() as directory:
            source, target = Path(directory) / "input.xlsx", Path(directory) / "copy.xlsx"
            book = Workbook()
            inputs = book.active
            inputs.title = "Inputs"
            inputs["A1"], inputs["A2"] = 1, 2
            sheet = book.create_sheet("Results")
            sheet["B1"] = ArrayFormula(ref="B1:C2", text="=Inputs!A1:B2*10")
            sheet["B2"], sheet["C1"], sheet["C2"] = 20, 0, 0
            sheet["B2"].number_format = "0.00"
            sheet["D2"] = "keep"
            sheet["F2"] = DataTableFormula(ref="F2:F3", r1="D1")
            sheet["E3"], sheet["F3"] = 5, 100
            book.save(source)
            book.close()
            with self.assertRaises(ValueError):
                self.result("xlsx-edit", source, output_path=str(target),
                            sheets=[dict(sheet="Results", cells=[dict(address="B2", value=7)])])
            self.assertFalse(target.exists())
            self.result("xlsx-edit", source, output_path=str(target),
                        sheets=[dict(sheet="Inputs", cells=[dict(address="A2", value=4)])])
            cells = {cell["address"]: cell for cell in
                     self.result("xlsx-read-range", target, sheet="Results", range="B1:F3")["cells"]}
            self.assertEqual(cells["B1"]["formula"], "=Inputs!A1:B2*10")
            self.assertEqual(cells["F2"]["formula_kind"], "data_table")
            for address in ("B2", "C1", "C2", "F3"):
                self.assertIsNone(cells[address]["value"], address)
            self.assertEqual(cells["D2"]["value"], "keep")
            self.assertEqual(cells["E3"]["value"], 5)
            saved = load_workbook(target)
            self.assertEqual(saved["Results"]["B2"].number_format, "0.00")
            self.assertEqual(saved["Results"]["B1"].value.ref, "B1:C2")
            saved.close()

    def test_styled_outputs_remain_editable(self):
        from openpyxl import load_workbook
        with TemporaryDirectory() as directory:
            doc, book, slides = (Path(directory) / ("new." + ext) for ext in ["docx", "xlsx", "pptx"])
            self.invoke("docx-append-paragraphs", output_path=str(doc), style="report",
                        paragraphs=[{"text": "Plan", "heading_level": 1}, {"text": "Details"}])
            self.assertEqual(self.result("docx-read-blocks", doc)["blocks"][-1]["text"], "Details")
            self.invoke("pptx-create", output_path=str(slides), style="report",
                        slides=[{"title": "Delivery", "body": ["Ready"]}])
            self.assertIn("Ready", self.result("pptx-extract-text", slides)["slides"][0]["text"])
            self.invoke("xlsx-edit", output_path=str(book), sheets=[
                dict(sheet="Sales", cells=[dict(address="A1", value="Amount"), dict(address="A2", value=2300),
                                           dict(address="A3", formula="=A2")],
                     style="report", header_row=1, total_row=3, column_formats={"A": "decimal"}),
                dict(sheet="Totals", cells=[dict(address="D2", formula="=Sales!A2")])])
            workbook = load_workbook(book)
            self.assertEqual(workbook["Sales"].freeze_panes, "A2")
            self.assertTrue(workbook["Sales"]["A1"].font.bold)
            self.assertTrue(workbook["Sales"]["A3"].font.bold)
            self.assertEqual(workbook["Sales"]["A2"].number_format, workbook["Sales"]["A3"].number_format)
            self.assertEqual(workbook["Totals"]["D2"].value, "=Sales!A2")
            workbook.close()

    def test_image_set_checks_collisions_and_transcodes(self):
        from PIL import Image
        from work.office_render import document_render
        with TemporaryDirectory() as directory:
            folder = Path(directory)
            image = folder / "test.jpg"
            Image.new("RGB", (8, 8), "white").save(image)
            host = dict(images=[dict(path=str(image), page=i) for i in (1, 2)], pageCount=2,
                        dpi=72, renderer="poppler", missingFonts=["Demo"])
            args = dict(path=str(folder / "report.pdf"), output_dir=directory)
            conflict = folder / "report-002.png"
            conflict.write_bytes(b"existing")
            with self.assertRaises(FileExistsError):
                document_render(args, {"host": host})
            self.assertFalse((folder / "report-001.png").exists())
            self.assertEqual(conflict.read_bytes(), b"existing")
            args["path"] = str(folder / "new.pdf")
            result = document_render(args, {"host": host})
            self.assertEqual(result["missing_fonts"], ["Demo"])
            for item in result["images"]:
                with Image.open(item["output_path"]) as saved:
                    self.assertEqual(saved.format, "PNG")
                self.assertNotIn("path", item)
            host["images"][0]["path"] = str(folder / "new-001.png")
            host["images"][1]["path"] = str(conflict)
            args["path"] = str(folder / "broken.pdf")
            with self.assertRaises(OSError):
                document_render(args, {"host": host})
            self.assertFalse((folder / "broken-001.png").exists())
            self.assertFalse(list(folder.glob(".vulcan-work-*")))
            host["images"].pop()
            document_render(args, {"host": host})
            self.assertEqual((folder / "broken-001.png").read_bytes(), (folder / "new-001.png").read_bytes())

    def test_cjk_fallback_fonts_read_in_position_order_without_touching_other_runs(self):
        from io import BytesIO
        from pypdf import PdfReader, PdfWriter
        from pypdf.generic import (ArrayObject, DecodedStreamObject, DictionaryObject,
                                   NameObject, NumberObject)
        from work.pdf_order import check_word_pdf
        from work.office_render import document_convert
        from contextlib import closing

        def fixture(x):
            with closing(PdfWriter()) as writer:
                page = writer.add_blank_page(400, 250)
                fonts = DictionaryObject()
                for key, chars in (("/F1", "核步"), ("/F2", "对骤")):
                    mapping = DecodedStreamObject()
                    pairs = "\n".join(f"<{i:02X}> <{ord(char):04X}>" for i, char in enumerate(chars, 1))
                    mapping.set_data(f"2 beginbfchar\n{pairs}\nendbfchar".encode("ascii"))
                    fonts[NameObject(key)] = DictionaryObject({
                        NameObject("/Type"): NameObject("/Font"), NameObject("/Subtype"): NameObject("/TrueType"),
                        NameObject("/BaseFont"): NameObject(key), NameObject("/FirstChar"): NumberObject(1),
                        NameObject("/LastChar"): NumberObject(2),
                        NameObject("/Widths"): ArrayObject([NumberObject(1000), NumberObject(1000)]),
                        NameObject("/ToUnicode"): writer._add_object(mapping),
                    })
                page[NameObject("/Resources")] = DictionaryObject({NameObject("/Font"): fonts})
                content = DecodedStreamObject()
                content.set_data((f"BT 10 180 Td /F1 12 Tf [<01> -1000 <02>] TJ 1 0 0 1 {x} 180 Tm "
                                  "/F2 12 Tf [<01> -1000 <02>] TJ ET\nBT 10 130 Td /F1 12 Tf <0102> Tj ET").encode())
                page[NameObject("/Contents")] = writer._add_object(content)
                stream = BytesIO()
                writer.write(stream)
                return stream.getvalue()

        with TemporaryDirectory() as folder:
            source, target = Path(folder, "native.pdf"), Path(folder, "fixed.pdf")
            data = fixture(22)
            source.write_bytes(data)
            self.assertNotIn("核对步骤", PdfReader(source).pages[0].extract_text())
            for method in ("pdf-extract-text", "document-inspect"):
                result = self.result(method, source, **({"start_page": 1, "end_page": 1} if method.startswith("pdf") else {}))
                self.assertIn("核对步骤", str(result["pages"]))
                self.assertEqual(result["text_order_normalized_pages"], [1])
                self.assertTrue(result["warnings"])
            info = document_convert(dict(path="report.docx", output_path=str(target)),
                                    dict(host=dict(file=str(source), format="pdf", missingFonts=[])))
            self.assertEqual(info["text_order_corrected_pages"], [1])
            for method in ("pdf-extract-text", "document-inspect"):
                result = self.result(method, target, **({"start_page": 1, "end_page": 1} if method.startswith("pdf") else {}))
                self.assertNotIn("text_order_normalized_pages", result)
                self.assertNotIn("warnings", result)
            self.assertEqual(PdfReader(target).pages[0].extract_text().split(), ["核对步骤", "核步"])
            self.assertEqual(source.read_bytes(), data)
            self.assertEqual(check_word_pdf(target.read_bytes())[0], target.read_bytes())
            ambiguous = fixture(190)
            self.assertEqual(check_word_pdf(ambiguous)[0], ambiguous)
            self.assertTrue(check_word_pdf(ambiguous)[1]["warnings"])
            source.write_bytes(ambiguous)
            uncertain = self.result("pdf-extract-text", source, start_page=1, end_page=1)
            self.assertEqual(uncertain["text_order_uncertain_pages"], [1])
            self.assertNotIn("text_order_normalized_pages", uncertain)
            self.assertTrue(uncertain["warnings"])
            self.assertEqual(source.read_bytes(), ambiguous)

    def test_table_roundtrip_and_protection_after_host_recalculation(self):
        from openpyxl import Workbook, load_workbook
        from openpyxl.worksheet.formula import DataTableFormula
        from work.office_render import document_recalculate
        with TemporaryDirectory() as folder:
            original, split, saved, bad = [Path(folder, name + ".xlsx") for name in ("base", "split", "saved", "bad")]
            book = Workbook()
            sheet = book.active
            sheet["C2"] = "=A1*4"
            sheet["C3"] = DataTableFormula(ref="C3:C5", r1="A1")
            sheet["C4"] = 80
            book.save(original)
            for row in range(3, 6):
                sheet[f"C{row}"] = f"=TABLE(C$2,$A$1,$B{row})"
            # openpyxl does not compute formula values. Model Office's actual cached results.
            raw = Path(folder) / "raw.xlsx"
            book.save(raw)
            with ZipFile(raw) as src, ZipFile(split, "w") as dst:
                for name in src.namelist():
                    data = src.read(name)
                    if name == "xl/worksheets/sheet1.xml":
                        for row in range(3, 6):
                            end = f"$B{row})</f><v>".encode()
                            data = data.replace(end, end + str((row - 2) * 40).encode())
                    dst.writestr(name, data)
            book.close()
            host = {"host": {"file": str(split), "format": "xlsx", "missingFonts": []}}
            def read(path):
                return self.result("xlsx-read-range", path, sheet="Sheet", range="C4")["cells"][0]
            def run():
                return document_recalculate(dict(path=str(original), output_path=str(saved)), host)
            self.assertEqual(read(original)["anchor"], "C3")
            self.assertEqual(read(split)["formula_kind"], "table_formula")
            self.assertEqual(run()["formula_changes"][0]["status"], "restored")
            self.assertEqual(read(saved)["ref"], "C3:C5")
            self.assertEqual(read(saved)["value"], 80)
            for path in (original, split, saved):
                self.assertFalse(read(path)["editable"])
                with self.assertRaisesRegex(ValueError, "Sheet.*update 2.*C4"):
                    self.result("xlsx-edit", path, output_path=str(bad),
                                sheets=[dict(sheet="Sheet", cells=[dict(address="A1", value=2),
                                                                   dict(address="C4", value=999)])])
                self.assertFalse(bad.exists())
            book = load_workbook(split)
            book.active["C5"] = "=TABLE(C$2,$D$1,$B5)"
            book.save(split)
            book.close()
            saved = bad
            self.assertTrue(run()["warnings"])
            self.assertEqual(read(saved)["formula_kind"], "table_formula")

    def test_array_member_outside_query_and_blank_cells(self):
        from openpyxl import Workbook
        from openpyxl.worksheet.formula import ArrayFormula
        with TemporaryDirectory() as folder:
            source = Path(folder) / "a.xlsx"
            book = Workbook()
            sheet = book.active
            sheet["B1"] = ArrayFormula(ref="B1:B4", text="=A1:A4*2")
            sheet.merge_cells("C1:C3")
            sheet["D2"] = '="TABLE(A1)"'
            book.save(source)
            book.close()
            data = self.result("xlsx-read-range", source, sheet="Sheet", range="B2:E2")["cells"]
            batch = self.result("xlsx-read-ranges", source, ranges=[dict(sheet="Sheet", range="B2:E2"),
                                                                    dict(sheet="Sheet", range="B2")])
            self.assertEqual(batch["ranges"][0]["cells"], data)
            self.assertFalse(batch["ranges"][1]["cells"][0]["editable"])
            cells = {c["address"]: c for c in data}
            self.assertEqual(cells["B2"]["anchor"], "B1")
            self.assertFalse(cells["B2"]["editable"])
            self.assertFalse(cells["C2"]["editable"])
            self.assertTrue(cells["D2"]["editable"])
            self.assertTrue(cells["E2"]["editable"])
            self.assertNotIn("next_value_offset", cells["E2"])

    def test_invalid_batches_identify_the_failed_item_and_leave_no_copy(self):
        with TemporaryDirectory() as folder:
            with self.assertRaisesRegex(ValueError, "Replacement 2 .*slide 1.*found 0"):
                self.result("pptx-edit", "office.pptx", output_path=str(Path(folder, "deck.pptx")), replacements=[
                    dict(slide=1, find="Grouped content", replacement="First", expected_matches=1),
                    dict(slide=1, find="Not present", replacement="Second", expected_matches=1)])
            with self.assertRaisesRegex(ValueError, "PDF field 2.*Department"):
                self.result("pdf-fill-form", "office.pdf", output_path=str(Path(folder, "form.pdf")), fields=[
                    dict(name="Department", value="Finance"), dict(name="Department", value="IT")])
            with self.assertRaisesRegex(ValueError, "Worksheet 1.*update 2.*A1"):
                self.invoke("xlsx-edit", output_path=str(Path(folder, "sheet.xlsx")), sheets=[
                    dict(sheet="Details", cells=[dict(address="A1", value=1), dict(address="A1", value=2)])])
            self.assertFalse(list(Path(folder).iterdir()))

    def test_pdf_map_survives_nested_merge_and_page_selection(self):
        with TemporaryDirectory() as folder:
            source = str(FIXTURES / "office.pdf")
            def merge(name, *sources):
                return self.invoke("pdf-compose", sources=list(sources), output_path=str(Path(folder, name)))
            first = merge("two.pdf", dict(path=source), dict(path=source))
            self.assertEqual({e["source"] for e in first["field_map"]}, {1, 2})
            second = merge("three.pdf", dict(path=first["output_path"]), dict(path=source))
            names = self.result("pdf-inspect", second["output_path"])["field_names"]
            self.assertEqual({e["to"] for e in second["field_map"]}, set(names))
            self.assertEqual({e["from"] for e in second["field_map"] if e["source"] == 1},
                             {e["to"] for e in first["field_map"]})
            one = merge("one.pdf", dict(path=first["output_path"], start_page=2))
            self.assertEqual(len(one["field_map"]), 1)
            self.assertEqual(one["field_map"][0]["from"], one["field_map"][0]["to"])

    def test_recalculation_reports_the_host_step_only_after_a_successful_save(self):
        from work.office_render import xlsx_recalculate

        with TemporaryDirectory() as tmp:
            source = FIXTURES / "office.xlsx"
            output = Path(tmp) / "saved.xlsx"
            args = dict(path=str(source), output_path=str(output))
            with self.assertRaises(ValueError):
                xlsx_recalculate(args, {})
            self.assertFalse(output.exists())
            info = xlsx_recalculate(args, dict(host=dict(file=str(source), format="xlsx", missingFonts=[])))
            self.assertEqual(info["recalculated_by"], "document_recalculate")
            self.assertTrue(info["verification_hint"])
            self.assertEqual(output.read_bytes(), source.read_bytes())

    def test_readback_measures_native_word_tables_without_including_nested_cells(self):
        from work.office_documents import table_dimensions
        with TemporaryDirectory() as folder:
            path = str(Path(folder) / "table.docx")
            self.invoke("docx_append_paragraphs", output_path=path, tables=[
                {"rows": [["Label", "ID"], ["First", "1"], ["Second", "2"]]}])
            saved = self.invoke("document_readback", files=[{"path": path}])
            table = next(b for b in saved["results"][0]["data"]["blocks"] if b["kind"] == "table")
            self.assertEqual((table["row_count"], table["grid_columns"], table["cells_per_row"]), (3, 2, 2))
        nested = ElementTree.fromstring("<tbl><tr><tc><tbl><tr><tc/></tr></tbl></tc><tc/></tr></tbl>")
        self.assertEqual(table_dimensions(nested, ""), dict(row_count=1, grid_columns=None, cells_per_row=2))
        nested.append(ElementTree.fromstring("<tr><tc/></tr>"))
        self.assertIsNone(table_dimensions(nested, "")["cells_per_row"])

    def test_word_native_tables_position_edit_and_failure(self):
        with TemporaryDirectory() as folder:
            target, final = Path(folder, "form.docx"), Path(folder, "edited.docx")
            table = dict(rows=[["部门", "数量"], ["市场", "3"]], after_paragraph=1)
            self.invoke("docx-append-paragraphs", output_path=str(target), style="report", tables=[table],
                        paragraphs=[dict(text="清单", heading_level=1), dict(text="结尾")])
            self.assertEqual([b["text"] for b in self.result("docx-read-blocks", target)["blocks"]],
                             ["清单", "部门\t数量\n市场\t3", "结尾"])
            with self.assertRaisesRegex(ValueError, "Table 1.*Row 2"):
                self.result("docx-edit", target, output_path=str(final), tables=[dict(rows=[["a"], ["a", "b"]])])
            self.assertFalse(final.exists())
            self.result("docx-edit", target, output_path=str(final), replacements=[
                dict(block=2, row=2, column=2, find="3", replacement="4", expected_matches=1)],
                tables=[dict(rows=[["new"]])])
            blocks = self.result("docx-read-blocks", final)["blocks"]
            self.assertTrue(any("市场\t4" in block["text"] for block in blocks))
            self.assertEqual(blocks[-1]["text"], "new")

    def test_sparse_page_numbers_are_used_in_render_names(self):
        from work.office_render import document_render
        from PIL import Image
        with TemporaryDirectory() as folder:
            source = str(Path(folder, "source.png"))
            Image.new("RGB", (3, 3)).save(source)
            images = [dict(path=source, page=n) for n in [1, 3, 5, 6]]
            saved = document_render(dict(output_dir=folder, path="test.pdf"),
                                    dict(host=dict(pageCount=6, images=images, missingFonts=[], dpi=72, renderer="pdf")))
            for image in saved["images"]:
                self.assertEqual(Path(image["output_path"]).stem, f"test-{image['page']:03d}")

    def test_handler_exports(self):
        for action in TOOLS.values():
            with self.subTest(action=action["id"]):
                module = load_module(action)
                self.assertTrue(callable(getattr(module, action["export"])))

    def test_create_presentation(self):
        with TemporaryDirectory() as directory:
            target = Path(directory) / "new.pptx"
            self.invoke("pptx-create", output_path=str(target), slides=[
                {"title": "Plan", "body": ["Confirm delivery"]}, {"title": "Review"}])
            data = self.result("pptx-extract-text", target)
            self.assertEqual(data["slide_count"], 2)
            self.assertIn("Confirm delivery", data["slides"][0]["text"])


if __name__ == "__main__":
    unittest.main()
