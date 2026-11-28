"""Test suite for DocSeeker. Run: python -m unittest discover -s tests -v"""

from __future__ import annotations

import io
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docseeker import (  # noqa: E402
    SafetyReport,
    UnsupportedFormatError,
    batch_convert,
    convert_bytes,
    convert_file,
)
from docseeker.cli import main  # noqa: E402
from docseeker.safety import scan_html, scan_text, scan_urls, scan_zip_members  # noqa: E402
from tests.fixtures import (  # noqa: E402
    MALICIOUS_HTML,
    SIMPLE_CSV,
    SIMPLE_HTML,
    SIMPLE_JSON_LIST,
    SIMPLE_JSON_OBJ,
    SIMPLE_XML,
    make_docx,
    make_pptx,
    make_xlsx,
    make_zip_with_exe,
)


def codes(report: SafetyReport) -> set[str]:
    return {f.code for f in report.findings}


# ---------------------------------------------------------------------------
# HTML
# ---------------------------------------------------------------------------

class TestHtml(unittest.TestCase):
    def test_headings(self):
        result = convert_bytes(SIMPLE_HTML.encode(), "page.html")
        self.assertIn("# Welcome", result.markdown)
        self.assertIn("## Section", result.markdown)

    def test_bold_italic_link(self):
        result = convert_bytes(SIMPLE_HTML.encode(), "page.html")
        self.assertIn("**bold**", result.markdown)
        self.assertIn("*italic*", result.markdown)
        self.assertIn("[link](https://example.com)", result.markdown)

    def test_lists(self):
        result = convert_bytes(SIMPLE_HTML.encode(), "page.html")
        self.assertIn("- one", result.markdown)
        self.assertIn("1. first", result.markdown)
        self.assertIn("2. second", result.markdown)

    def test_table(self):
        result = convert_bytes(SIMPLE_HTML.encode(), "page.html")
        self.assertIn("| Name | Age |", result.markdown)
        self.assertIn("| Alice | 30 |", result.markdown)

    def test_pre_block(self):
        result = convert_bytes(SIMPLE_HTML.encode(), "page.html")
        self.assertIn("```", result.markdown)
        self.assertIn("code block", result.markdown)

    def test_head_and_style_skipped(self):
        result = convert_bytes(SIMPLE_HTML.encode(), "page.html")
        self.assertNotIn("Ignored title", result.markdown)
        self.assertNotIn(".x{}", result.markdown)

    def test_format_label(self):
        result = convert_bytes(SIMPLE_HTML.encode(), "page.html")
        self.assertEqual(result.format, "html")


# ---------------------------------------------------------------------------
# CSV / JSON / XML / text
# ---------------------------------------------------------------------------

class TestStructured(unittest.TestCase):
    def test_csv_to_table(self):
        result = convert_bytes(SIMPLE_CSV.encode(), "data.csv")
        self.assertIn("| name | age | city |", result.markdown)
        self.assertIn("| Alice | 30 | Lahore |", result.markdown)
        self.assertIn("| --- | --- | --- |", result.markdown)

    def test_csv_empty(self):
        result = convert_bytes(b"", "empty.csv")
        self.assertEqual(result.markdown, "")

    def test_json_list_to_table(self):
        result = convert_bytes(SIMPLE_JSON_LIST.encode(), "data.json")
        self.assertIn("| name | age |", result.markdown)
        self.assertIn("| Alice | 30 |", result.markdown)

    def test_json_object_to_bullets(self):
        result = convert_bytes(SIMPLE_JSON_OBJ.encode(), "data.json")
        self.assertIn("- **title**: Report", result.markdown)
        self.assertIn("- **pages**: 12", result.markdown)

    def test_json_invalid_raises(self):
        with self.assertRaises(ValueError):
            convert_bytes(b"{not json", "bad.json")

    def test_xml_tree(self):
        result = convert_bytes(SIMPLE_XML.encode(), "data.xml")
        self.assertIn("# catalog", result.markdown)
        self.assertIn("Dune", result.markdown)
        self.assertIn("Neuromancer", result.markdown)

    def test_xml_invalid_raises(self):
        with self.assertRaises(ValueError):
            convert_bytes(b"<unclosed>", "bad.xml")

    def test_text_passthrough(self):
        result = convert_bytes(b"plain\ntext here\n", "notes.txt")
        self.assertIn("plain", result.markdown)
        self.assertEqual(result.format, "text")

    def test_markdown_passthrough(self):
        result = convert_bytes(b"# Hi\n\nbody\n", "notes.md")
        self.assertIn("# Hi", result.markdown)
        self.assertEqual(result.format, "markdown")


# ---------------------------------------------------------------------------
# Office formats
# ---------------------------------------------------------------------------

class TestDocx(unittest.TestCase):
    def test_heading_and_body(self):
        result = convert_bytes(make_docx(), "report.docx")
        self.assertIn("# Quarterly Report", result.markdown)
        self.assertIn("Hello world, this is the body.", result.markdown)

    def test_table(self):
        result = convert_bytes(make_docx(), "report.docx")
        self.assertIn("| Item | Price |", result.markdown)
        self.assertIn("| Widget | 42 |", result.markdown)

    def test_best_effort_label(self):
        result = convert_bytes(make_docx(), "report.docx")
        self.assertIn("Best-effort", result.markdown)

    def test_clean_docx_is_clean(self):
        result = convert_bytes(make_docx(), "report.docx")
        self.assertEqual(result.report.verdict, "clean")

    def test_macro_docm_flagged_critical(self):
        result = convert_bytes(make_docx(with_macro=True), "evil.docm")
        self.assertEqual(result.report.verdict, "dangerous")
        self.assertIn("macro.vba_project", codes(result.report))
        self.assertIn("macro.enabled_format", codes(result.report))

    def test_macro_in_docx_also_flagged(self):
        result = convert_bytes(make_docx(with_macro=True), "evil.docx")
        self.assertIn("macro.vba_project", codes(result.report))
        self.assertEqual(result.report.verdict, "dangerous")

    def test_hidden_vanish_text_flagged(self):
        result = convert_bytes(make_docx(with_hidden=True), "report.docx")
        self.assertIn("hidden.vanish", codes(result.report))
        self.assertIn("SECRET HIDDEN TEXT", result.markdown)

    def test_white_text_flagged(self):
        result = convert_bytes(make_docx(with_white_text=True), "report.docx")
        self.assertIn("hidden.white_text", codes(result.report))

    def test_external_link_flagged(self):
        result = convert_bytes(make_docx(with_external_link=True), "report.docx")
        self.assertIn("link.external", codes(result.report))

    def test_invalid_docx_raises(self):
        with self.assertRaises(ValueError):
            convert_bytes(b"not a zip at all", "bad.docx")


class TestXlsx(unittest.TestCase):
    def test_shared_strings_and_values(self):
        result = convert_bytes(make_xlsx(), "data.xlsx")
        self.assertIn("Alice", result.markdown)
        self.assertIn("95", result.markdown)

    def test_header_row(self):
        result = convert_bytes(make_xlsx(), "data.xlsx")
        self.assertIn("| Name | Score |", result.markdown)

    def test_hidden_sheet_flagged(self):
        result = convert_bytes(make_xlsx(with_hidden_sheet=True), "data.xlsx")
        self.assertIn("hidden.sheet", codes(result.report))
        self.assertEqual(result.report.verdict, "suspicious")

    def test_hidden_row_flagged(self):
        result = convert_bytes(make_xlsx(with_hidden_row=True), "data.xlsx")
        self.assertIn("hidden.row", codes(result.report))

    def test_clean_xlsx_is_clean(self):
        result = convert_bytes(make_xlsx(), "data.xlsx")
        self.assertEqual(result.report.verdict, "clean")


class TestPptx(unittest.TestCase):
    def test_slide_text(self):
        result = convert_bytes(make_pptx(), "deck.pptx")
        self.assertIn("## Slide 1", result.markdown)
        self.assertIn("Welcome to the deck", result.markdown)

    def test_hidden_slide_flagged(self):
        result = convert_bytes(make_pptx(with_hidden_slide=True), "deck.pptx")
        self.assertIn("hidden.slide", codes(result.report))

    def test_white_text_flagged(self):
        result = convert_bytes(make_pptx(with_white_text=True), "deck.pptx")
        self.assertIn("hidden.white_text", codes(result.report))


# ---------------------------------------------------------------------------
# ZIP
# ---------------------------------------------------------------------------

class TestZip(unittest.TestCase):
    def test_lists_members(self):
        result = convert_bytes(make_zip_with_exe(), "bundle.zip")
        self.assertIn("readme.txt", result.markdown)
        self.assertIn("data.csv", result.markdown)

    def test_converts_members(self):
        result = convert_bytes(make_zip_with_exe(), "bundle.zip")
        self.assertIn("hello from the archive", result.markdown)
        self.assertIn("| a | b |", result.markdown)

    def test_exe_member_flagged_critical(self):
        result = convert_bytes(make_zip_with_exe(), "bundle.zip")
        self.assertIn("zip.dangerous_member", codes(result.report))
        self.assertEqual(result.report.verdict, "dangerous")

    def test_invalid_zip_raises(self):
        with self.assertRaises(ValueError):
            convert_bytes(b"not a zip", "bad.zip")


# ---------------------------------------------------------------------------
# Safety scanner
# ---------------------------------------------------------------------------

class TestSafety(unittest.TestCase):
    def test_malicious_html_all_flags(self):
        report = SafetyReport()
        scan_html(MALICIOUS_HTML, report)
        found = codes(report)
        for expected in (
            "script.embedded", "script.event_handler", "script.javascript_url",
            "hidden.css", "hidden.white_text", "embed.iframe",
            "url.ip_host", "url.shortener", "url.executable_download",
        ):
            self.assertIn(expected, found, f"missing {expected}")

    def test_clean_text_is_clean(self):
        report = SafetyReport()
        scan_text("Hello, a perfectly ordinary paragraph.", report)
        self.assertEqual(report.verdict, "clean")
        self.assertEqual(report.risk_score, 0)

    def test_verdict_ladder(self):
        r = SafetyReport()
        r.add("warning", "x", "m")
        self.assertEqual(r.verdict, "warning")
        r.add("high", "x", "m")
        self.assertEqual(r.verdict, "suspicious")
        r.add("critical", "x", "m")
        self.assertEqual(r.verdict, "dangerous")

    def test_risk_score_weights(self):
        r = SafetyReport()
        r.add("critical", "a", "m")
        r.add("high", "b", "m")
        r.add("warning", "c", "m")
        self.assertEqual(r.risk_score, 65)

    def test_risk_score_capped(self):
        r = SafetyReport()
        for i in range(5):
            r.add("critical", f"c{i}", "m")
        self.assertEqual(r.risk_score, 100)

    def test_punycode_url(self):
        report = SafetyReport()
        scan_urls("see https://xn--pple-43d.example.com/login", report)
        self.assertIn("url.punycode", codes(report))

    def test_plain_url_is_info_only(self):
        report = SafetyReport()
        scan_urls("see https://example.com/page", report)
        self.assertIn("url.external", codes(report))
        self.assertEqual(report.verdict, "clean")

    def test_zip_member_scan(self):
        report = SafetyReport()
        scan_zip_members(["word/vbaProject.bin", "word/embeddings/oleObject1.bin", "notes.txt"], report)
        self.assertIn("macro.vba_project", codes(report))
        self.assertIn("embed.ole_object", codes(report))

    def test_report_markdown(self):
        report = SafetyReport()
        report.add("critical", "macro.vba_project", "Macros present.")
        md = report.to_markdown()
        self.assertIn("dangerous", md)
        self.assertIn("macro.vba_project", md)

    def test_report_dict(self):
        report = SafetyReport()
        report.add("warning", "link.external", "External link.", "https://example.com")
        d = report.to_dict()
        self.assertEqual(d["verdict"], "warning")
        self.assertEqual(d["findings"][0]["detail"], "https://example.com")


# ---------------------------------------------------------------------------
# Unsupported formats
# ---------------------------------------------------------------------------

class TestUnsupported(unittest.TestCase):
    def test_pdf_unsupported(self):
        with self.assertRaises(UnsupportedFormatError) as ctx:
            convert_bytes(b"%PDF-1.7 fake", "doc.pdf")
        self.assertIn("PDF", str(ctx.exception))

    def test_image_unsupported(self):
        with self.assertRaises(UnsupportedFormatError):
            convert_bytes(b"\x89PNG fake", "pic.png")

    def test_audio_unsupported(self):
        with self.assertRaises(UnsupportedFormatError):
            convert_bytes(b"ID3 fake", "song.mp3")

    def test_legacy_doc_unsupported(self):
        with self.assertRaises(UnsupportedFormatError) as ctx:
            convert_bytes(b"\xd0\xcf\x11\xe0 fake", "old.doc")
        self.assertIn(".docx", str(ctx.exception))

    def test_unknown_extension_unsupported(self):
        with self.assertRaises(UnsupportedFormatError):
            convert_bytes(b"???", "file.xyz")


# ---------------------------------------------------------------------------
# CLI + batch
# ---------------------------------------------------------------------------

class TestCliAndBatch(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.inbox = self.root / "inbox"
        self.inbox.mkdir()
        (self.inbox / "page.html").write_text(SIMPLE_HTML, encoding="utf-8")
        (self.inbox / "data.csv").write_text(SIMPLE_CSV, encoding="utf-8")
        (self.inbox / "evil.docm").write_bytes(make_docx(with_macro=True))
        (self.inbox / "doc.pdf").write_bytes(b"%PDF-1.7 fake")

    def tearDown(self):
        self.tmp.cleanup()

    def test_convert_file_on_disk(self):
        result = convert_file(self.inbox / "page.html")
        self.assertIn("# Welcome", result.markdown)

    def test_convert_missing_file(self):
        with self.assertRaises(FileNotFoundError):
            convert_file(self.inbox / "nope.html")

    def test_convert_directory_raises(self):
        with self.assertRaises(ValueError):
            convert_file(self.inbox)

    def test_cli_convert_to_stdout(self):
        rc = main(["convert", str(self.inbox / "data.csv"), "--quiet"])
        self.assertEqual(rc, 0)

    def test_cli_convert_unsupported_exit_2(self):
        rc = main(["convert", str(self.inbox / "doc.pdf"), "--quiet"])
        self.assertEqual(rc, 2)

    def test_cli_convert_missing_exit_1(self):
        rc = main(["convert", str(self.inbox / "nope.csv"), "--quiet"])
        self.assertEqual(rc, 1)

    def test_cli_formats(self):
        rc = main(["formats"])
        self.assertEqual(rc, 0)

    def test_batch_converts_and_summarises(self):
        out = self.root / "out"
        result = batch_convert(self.inbox, out)
        self.assertEqual(result.converted, 3)
        self.assertEqual(result.unsupported, 1)
        self.assertEqual(result.failed, 0)
        self.assertTrue((out / "page.md").exists())
        self.assertTrue((out / "evil.md").exists())
        self.assertTrue((out / "SAFETY-SUMMARY.md").exists())
        self.assertTrue((out / "SAFETY-SUMMARY.json").exists())
        summary = json.loads((out / "SAFETY-SUMMARY.json").read_text())
        self.assertEqual(summary["converted"], 3)
        evil_md = (out / "evil.md").read_text()
        self.assertIn("dangerous", evil_md)
        self.assertIn("macro.vba_project", evil_md)

    def test_batch_missing_dir(self):
        with self.assertRaises(ValueError):
            batch_convert(self.root / "nope", self.root / "out")

    def test_batch_same_stem_no_clobber(self):
        (self.inbox / "same.txt").write_text("text version\n", encoding="utf-8")
        (self.inbox / "same.md").write_text("# md version\n", encoding="utf-8")
        out = self.root / "out2"
        batch_convert(self.inbox, out)
        self.assertTrue((out / "same.md").exists())
        self.assertTrue((out / "same-2.md").exists())
        contents = {(out / "same.md").read_text(), (out / "same-2.md").read_text()}
        self.assertTrue(any("text version" in c for c in contents))
        self.assertTrue(any("md version" in c for c in contents))


if __name__ == "__main__":
    unittest.main()
