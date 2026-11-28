"""File-to-Markdown converters for DocSeeker (Python standard library only).

Supported (real conversion):
    .html/.htm, .csv, .json, .xml, .txt, .md, .zip,
    .docx/.xlsx/.pptx (best-effort: ZIP + XML text extraction)

Explicitly NOT supported (reported, never half-converted):
    .pdf (no real PDF parser in the stdlib), images (no OCR),
    audio/video (no transcription), .doc/.xls/.ppt (legacy binary OLE),
    .epub (could be added later), YouTube URLs (needs network + API).

Office files (.docx/.xlsx/.pptx) are ZIP archives; this module reads
their XML parts with ``zipfile`` + ``xml.etree`` and extracts the text.
That is a best-effort extraction: it recovers headings, paragraphs,
tables and slide text, but not exact layout, charts, or embedded media
content. The output says so.
"""

from __future__ import annotations

import csv
import html
import io
import json
import re
import zipfile
from html.parser import HTMLParser
from pathlib import Path
from xml.etree import ElementTree as ET

from .safety import SafetyReport, scan_html, scan_text, scan_urls, scan_zip_members

__all__ = [
    "ConversionResult",
    "UnsupportedFormatError",
    "SUPPORTED_EXTENSIONS",
    "UNSUPPORTED_EXTENSIONS",
    "convert_file",
    "convert_bytes",
    "convert_html",
    "convert_csv",
    "convert_json",
    "convert_xml",
    "convert_text",
    "convert_markdown",
    "convert_zip",
    "convert_docx",
    "convert_xlsx",
    "convert_pptx",
]

SUPPORTED_EXTENSIONS = {
    ".html", ".htm", ".csv", ".json", ".xml", ".txt", ".md", ".markdown",
    ".zip", ".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm",
}

UNSUPPORTED_EXTENSIONS = {
    ".pdf": "PDF parsing needs a real PDF parser (e.g. pypdf) — not available in the Python standard library. DocSeeker will not guess at PDF content.",
    ".png": "Images need OCR / captioning to become text — not available offline in the standard library.",
    ".jpg": "Images need OCR / captioning to become text — not available offline in the standard library.",
    ".jpeg": "Images need OCR / captioning to become text — not available offline in the standard library.",
    ".gif": "Images need OCR / captioning to become text — not available offline in the standard library.",
    ".webp": "Images need OCR / captioning to become text — not available offline in the standard library.",
    ".bmp": "Images need OCR / captioning to become text — not available offline in the standard library.",
    ".mp3": "Audio needs speech transcription — not available offline in the standard library.",
    ".wav": "Audio needs speech transcription — not available offline in the standard library.",
    ".ogg": "Audio needs speech transcription — not available offline in the standard library.",
    ".mp4": "Video needs transcription / frame OCR — not available offline in the standard library.",
    ".doc": "Legacy .doc is a binary OLE format — the stdlib cannot parse it. Save the file as .docx and retry.",
    ".xls": "Legacy .xls is a binary OLE format — the stdlib cannot parse it. Save the file as .xlsx and retry.",
    ".ppt": "Legacy .ppt is a binary OLE format — the stdlib cannot parse it. Save the file as .pptx and retry.",
    ".epub": "EPUB is not supported yet — it is a ZIP of XHTML, planned for a future version.",
}


class UnsupportedFormatError(Exception):
    """Raised when a format is known but deliberately not converted."""

    def __init__(self, extension: str, reason: str = "") -> None:
        self.extension = extension
        self.reason = reason or UNSUPPORTED_EXTENSIONS.get(
            extension, f"Format {extension!r} is not supported."
        )
        super().__init__(f"Unsupported format {extension}: {self.reason}")


class ConversionResult:
    """The result of converting one file."""

    def __init__(self, markdown: str, report: SafetyReport, source: str, fmt: str) -> None:
        self.markdown = markdown
        self.report = report
        self.source = source
        self.format = fmt

    def with_safety_section(self) -> str:
        """Markdown output with the safety report appended."""
        return self.markdown.rstrip() + "\n\n---\n\n" + self.report.to_markdown()


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------

def _esc(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", " ")


def _strip_ns(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _xml_text(element: ET.Element) -> str:
    return "".join(element.itertext())


def _read_text(data: bytes) -> str:
    for encoding in ("utf-8", "utf-16", "cp1252", "latin-1"):
        try:
            return data.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
    return data.decode("utf-8", errors="replace")


# ---------------------------------------------------------------------------
# Plain text / Markdown
# ---------------------------------------------------------------------------

def convert_text(data: bytes, name: str = "text") -> ConversionResult:
    text = _read_text(data)
    report = SafetyReport()
    scan_text(text, report)
    return ConversionResult(text.rstrip() + "\n", report, name, "text")


def convert_markdown(data: bytes, name: str = "markdown") -> ConversionResult:
    text = _read_text(data)
    report = SafetyReport()
    scan_text(text, report)
    return ConversionResult(text.rstrip() + "\n", report, name, "markdown")


# ---------------------------------------------------------------------------
# HTML
# ---------------------------------------------------------------------------

class _HtmlToMarkdown(HTMLParser):
    """Small HTML -> Markdown converter (headings, lists, tables, links...)."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.out: list[str] = []
        self._list_stack: list[str] = []  # "ul" | "ol"
        self._ol_counters: list[int] = []
        self._in_pre = False
        self._in_table = False
        self._table_rows: list[list[str]] = []
        self._current_row: list[str] | None = None
        self._current_cell = ""
        self._in_cell = False
        self._in_head = False
        self._skip = False  # inside <script>/<style>
        self._link_href = ""
        self._link_text = ""

    # -- helpers ---------------------------------------------------------
    def _emit(self, text: str) -> None:
        if self._in_cell:
            self._current_cell += text
        else:
            self.out.append(text)

    def _block(self, text: str = "") -> None:
        if self._in_cell:
            return
        # No trailing newline: the following text must continue on this line
        # (e.g. "# " + "Welcome" -> "# Welcome"). End tags add the break.
        self.out.append("\n" + text)

    # -- parser hooks ----------------------------------------------------
    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attrs_d = dict(attrs)
        if tag in ("script", "style"):
            self._skip = True
            return
        if tag == "head":
            self._in_head = True
        if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._block("#" * int(tag[1]) + " ")
        elif tag == "p":
            self._block()
        elif tag == "br":
            self._emit("\n")
        elif tag == "hr":
            self._block("---")
        elif tag in ("ul", "ol"):
            self._list_stack.append(tag)
            self._ol_counters.append(0)
        elif tag == "li":
            if self._list_stack:
                depth = len(self._list_stack) - 1
                if self._list_stack[-1] == "ol":
                    self._ol_counters[-1] += 1
                    bullet = f"{self._ol_counters[-1]}."
                else:
                    bullet = "-"
                self._block("  " * depth + bullet + " ")
            else:
                self._block("- ")
        elif tag == "a":
            self._link_href = attrs_d.get("href", "")
            self._link_text = ""
        elif tag in ("strong", "b"):
            self._emit("**")
        elif tag in ("em", "i"):
            self._emit("*")
        elif tag == "code":
            self._emit("`")
        elif tag == "pre":
            self._in_pre = True
            self._block("```")
        elif tag == "blockquote":
            self._block("> ")
        elif tag == "table":
            self._in_table = True
            self._table_rows = []
        elif tag == "tr":
            self._current_row = []
        elif tag in ("td", "th"):
            self._in_cell = True
            self._current_cell = ""

    def handle_endtag(self, tag: str) -> None:
        if tag in ("script", "style"):
            self._skip = False
            return
        if tag == "head":
            self._in_head = False
        if tag in ("h1", "h2", "h3", "h4", "h5", "h6", "p", "li", "blockquote"):
            self._block()
        elif tag in ("ul", "ol"):
            if self._list_stack:
                self._list_stack.pop()
                self._ol_counters.pop()
        elif tag == "a":
            text = self._link_text.strip()
            if self._link_href:
                self._emit(f"[{text or self._link_href}]({self._link_href})")
            elif text:
                self._emit(text)
            self._link_href = ""
            self._link_text = ""
        elif tag in ("strong", "b"):
            self._emit("**")
        elif tag in ("em", "i"):
            self._emit("*")
        elif tag == "code":
            self._emit("`")
        elif tag == "pre":
            self._in_pre = False
            self._block("```")
        elif tag == "table":
            self._in_table = False
            self._block(self._render_table())
        elif tag == "tr":
            if self._current_row is not None:
                self._table_rows.append(self._current_row)
            self._current_row = None
        elif tag in ("td", "th"):
            if self._current_row is not None:
                self._current_row.append(self._current_cell.strip())
            self._in_cell = False
            self._current_cell = ""

    def handle_data(self, data: str) -> None:
        if self._skip or self._in_head:
            return
        if self._link_href != "" or self._link_text != "":
            # inside <a>...</a> (href set until end tag); collect text
            if self._link_href:
                self._link_text += data
                return
        if not self._in_pre and data.strip() == "":
            return
        self._emit(data if self._in_pre else re.sub(r"\s+", " ", data))

    def _render_table(self) -> str:
        if not self._table_rows:
            return ""
        rows = self._table_rows
        width = max(len(r) for r in rows)
        lines = []
        for i, row in enumerate(rows):
            cells = [_esc(c) for c in row] + [""] * (width - len(row))
            lines.append("| " + " | ".join(cells) + " |")
            if i == 0:
                lines.append("| " + " | ".join("---" for _ in range(width)) + " |")
        return "\n".join(lines)

    def get_markdown(self) -> str:
        text = "".join(self.out)
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text.strip() + "\n"


def convert_html(data: bytes, name: str = "html") -> ConversionResult:
    text = _read_text(data)
    report = SafetyReport()
    scan_html(text, report)
    parser = _HtmlToMarkdown()
    parser.feed(text)
    return ConversionResult(parser.get_markdown(), report, name, "html")


# ---------------------------------------------------------------------------
# CSV / JSON / XML
# ---------------------------------------------------------------------------

def convert_csv(data: bytes, name: str = "csv") -> ConversionResult:
    text = _read_text(data)
    report = SafetyReport()
    scan_text(text, report)
    reader = csv.reader(io.StringIO(text))
    rows = [row for row in reader if row]
    if not rows:
        return ConversionResult("", report, name, "csv")
    lines = []
    width = max(len(r) for r in rows)
    for i, row in enumerate(rows):
        cells = [_esc(c.strip()) for c in row] + [""] * (width - len(row))
        lines.append("| " + " | ".join(cells) + " |")
        if i == 0:
            lines.append("| " + " | ".join("---" for _ in range(width)) + " |")
    return ConversionResult("\n".join(lines) + "\n", report, name, "csv")


def _json_to_md(value, level: int = 1) -> list[str]:
    lines: list[str] = []
    if isinstance(value, dict):
        for key, val in value.items():
            if isinstance(val, (dict, list)):
                lines.append("#" * min(level + 1, 6) + f" {key}")
                lines.extend(_json_to_md(val, level + 1))
            else:
                lines.append(f"- **{key}**: {val}")
    elif isinstance(value, list):
        if value and all(isinstance(item, dict) for item in value):
            keys: list[str] = []
            for item in value:
                for k in item:
                    if k not in keys:
                        keys.append(k)
            lines.append("| " + " | ".join(_esc(str(k)) for k in keys) + " |")
            lines.append("| " + " | ".join("---" for _ in keys) + " |")
            for item in value:
                lines.append("| " + " | ".join(_esc(str(item.get(k, ""))) for k in keys) + " |")
        else:
            for item in value:
                if isinstance(item, (dict, list)):
                    lines.extend(_json_to_md(item, level))
                else:
                    lines.append(f"- {item}")
    else:
        lines.append(str(value))
    return lines


def convert_json(data: bytes, name: str = "json") -> ConversionResult:
    text = _read_text(data)
    report = SafetyReport()
    scan_text(text, report)
    try:
        value = json.loads(text)
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid JSON in {name}: {exc}") from exc
    lines = _json_to_md(value)
    return ConversionResult("\n".join(lines).strip() + "\n", report, name, "json")


def _xml_to_md(element: ET.Element, level: int = 1) -> list[str]:
    lines: list[str] = []
    tag = _strip_ns(element.tag)
    children = list(element)
    text = (element.text or "").strip()
    attrs = " ".join(f'{k}="{v}"' for k, v in element.attrib.items())
    label = tag + (f" ({attrs})" if attrs else "")
    if not children:
        if text:
            lines.append(f"- **{label}**: {text}")
        elif attrs:
            lines.append(f"- **{label}**")
        return lines
    lines.append("#" * min(level + 1, 6) + f" {label}")
    if text:
        lines.append(text)
    for child in children:
        lines.extend(_xml_to_md(child, level + 1))
    return lines


def convert_xml(data: bytes, name: str = "xml") -> ConversionResult:
    text = _read_text(data)
    report = SafetyReport()
    scan_text(text, report)
    try:
        root = ET.fromstring(text)
    except ET.ParseError as exc:
        raise ValueError(f"Invalid XML in {name}: {exc}") from exc
    lines = [f"# {_strip_ns(root.tag)}", ""]
    lines.extend(_xml_to_md(root))
    return ConversionResult("\n".join(lines).strip() + "\n", report, name, "xml")


# ---------------------------------------------------------------------------
# ZIP
# ---------------------------------------------------------------------------

def convert_zip(data: bytes, name: str = "zip") -> ConversionResult:
    report = SafetyReport()
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise ValueError(f"Invalid ZIP file {name}: {exc}") from exc
    with zf:
        names = zf.namelist()
        scan_zip_members(names, report)
        lines = [f"# Archive: {name}", ""]
        lines.append("## Contents")
        for member in names:
            info = zf.getinfo(member)
            lines.append(f"- `{member}` ({info.file_size} bytes)")
        lines.append("")
        for member in names:
            if member.endswith("/"):
                continue
            ext = Path(member).suffix.lower()
            if ext in SUPPORTED_EXTENSIONS and ext != ".zip":
                try:
                    member_data = zf.read(member)
                except (KeyError, RuntimeError, zipfile.BadZipFile):
                    lines.append(f"## {member}\n\n*(could not be read — possibly encrypted)*\n")
                    continue
                try:
                    sub = convert_bytes(member_data, member)
                except (ValueError, UnsupportedFormatError) as exc:
                    lines.append(f"## {member}\n\n*({exc})*\n")
                    continue
                report.extend(sub.report)
                lines.append(f"## {member}")
                lines.append("")
                lines.append(sub.markdown.strip())
                lines.append("")
            elif ext in UNSUPPORTED_EXTENSIONS:
                lines.append(f"## {member}\n\n*Unsupported inside archive: {UNSUPPORTED_EXTENSIONS[ext]}*\n")
    return ConversionResult("\n".join(lines).strip() + "\n", report, name, "zip")


# ---------------------------------------------------------------------------
# Office formats — best-effort stdlib extraction
# ---------------------------------------------------------------------------

def _office_zip(data: bytes, name: str) -> zipfile.ZipFile:
    try:
        return zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise ValueError(f"{name} is not a valid Office (ZIP) file: {exc}") from exc


def _external_rels(zf: zipfile.ZipFile, rels_path: str, report: SafetyReport) -> None:
    """Flag external relationships (hyperlinks / linked objects) in a .rels part."""
    try:
        raw = zf.read(rels_path)
    except KeyError:
        return
    try:
        root = ET.fromstring(raw)
    except ET.ParseError:
        return
    for rel in root:
        target = rel.attrib.get("Target", "")
        mode = rel.attrib.get("TargetMode", "")
        if mode == "External" and target:
            report.add("warning", "link.external", "External link/relationship in the document.", target)
            scan_urls(target, report)


def _docx_hidden_and_style_checks(xml_bytes: bytes, report: SafetyReport) -> None:
    text = xml_bytes.decode("utf-8", errors="ignore")
    if "<w:vanish" in text or 'w:val="vanish"' in text or "<w:vanish/>" in text:
        report.add("high", "hidden.vanish", "Hidden text (w:vanish) found in the Word document.")
    if re.search(r'<w:color[^>]*w:val="FFFFFF"', text):
        report.add("high", "hidden.white_text", "White-coloured (FFFFFF) text found — invisible on a white page.")
    if re.search(r'<w:sz[^>]*w:val="0"', text):
        report.add("high", "hidden.zero_font", "Zero-size font run found — invisible text.")
    if "<w:object" in text or "<w:OLEObject" in text:
        report.add("warning", "embed.ole_object", "Embedded OLE object found in the Word document.")


def convert_docx(data: bytes, name: str = "docx") -> ConversionResult:
    report = SafetyReport()
    zf = _office_zip(data, name)
    with zf:
        names = zf.namelist()
        scan_zip_members(names, report)
        if Path(name).suffix.lower() in {".docm", ".dotm"}:
            report.add("critical", "macro.enabled_format", "Macro-enabled Word format (.docm/.dotm) — the file type itself can carry macros.")
        _external_rels(zf, "word/_rels/document.xml.rels", report)
        try:
            doc_xml = zf.read("word/document.xml")
        except KeyError as exc:
            raise ValueError(f"{name}: word/document.xml missing — not a valid .docx file.") from exc
        _docx_hidden_and_style_checks(doc_xml, report)
        root = ET.fromstring(doc_xml)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        lines = [f"# {Path(name).stem}", "", "*Best-effort extraction: text recovered from the .docx XML; layout, charts and embedded media are not reproduced.*", ""]
        body = root.find("w:body", ns)
        for node in body if body is not None else []:
            tag = _strip_ns(node.tag)
            if tag == "p":
                style = node.find("w:pPr/w:pStyle", ns)
                style_val = style.attrib.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "") if style is not None else ""
                text = "".join(t.text or "" for t in node.iter() if _strip_ns(t.tag) == "t")
                if not text.strip():
                    continue
                if style_val.startswith("Heading1") or style_val == "Title":
                    lines.append(f"# {text}")
                elif style_val.startswith("Heading2"):
                    lines.append(f"## {text}")
                elif style_val.startswith("Heading3"):
                    lines.append(f"### {text}")
                else:
                    lines.append(text)
                lines.append("")
            elif tag == "tbl":
                rows = []
                for tr in node.iter():
                    if _strip_ns(tr.tag) != "tr":
                        continue
                    cells = ["".join(t.text or "" for t in tc.iter() if _strip_ns(t.tag) == "t")
                             for tc in tr if _strip_ns(tc.tag) == "tc"]
                    rows.append(cells)
                if rows:
                    width = max(len(r) for r in rows)
                    for i, row in enumerate(rows):
                        cells = [_esc(c) for c in row] + [""] * (width - len(row))
                        lines.append("| " + " | ".join(cells) + " |")
                        if i == 0:
                            lines.append("| " + " | ".join("---" for _ in range(width)) + " |")
                    lines.append("")
        # Also scan the extracted text for URLs/scripts.
        scan_urls("\n".join(lines), report)
    return ConversionResult("\n".join(lines).strip() + "\n", report, name, "docx")


def convert_xlsx(data: bytes, name: str = "xlsx") -> ConversionResult:
    report = SafetyReport()
    zf = _office_zip(data, name)
    with zf:
        names = zf.namelist()
        scan_zip_members(names, report)
        if Path(name).suffix.lower() in {".xlsm", ".xltm"}:
            report.add("critical", "macro.enabled_format", "Macro-enabled Excel format (.xlsm/.xltm) — the file type itself can carry macros.")
        # Workbook: hidden sheets.
        try:
            wb = ET.fromstring(zf.read("xl/workbook.xml"))
            for sheet in wb.iter():
                if _strip_ns(sheet.tag) == "sheet":
                    state = sheet.attrib.get("state", "visible")
                    sheet_name = sheet.attrib.get("name", "?")
                    if state in ("hidden", "veryHidden"):
                        report.add("high", "hidden.sheet", f"Hidden worksheet ({state}): {sheet_name}", sheet_name)
        except KeyError:
            pass
        except ET.ParseError:
            pass
        # Shared strings.
        shared: list[str] = []
        try:
            ss = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss:
                shared.append("".join(t.text or "" for t in si.iter() if _strip_ns(t.tag) == "t"))
        except KeyError:
            pass
        except ET.ParseError:
            pass
        # External links part.
        for member in names:
            if member.startswith("xl/externalLinks/"):
                report.add("warning", "link.external", "External link part found in the workbook.", member)
        lines = [f"# {Path(name).stem}", "", "*Best-effort extraction: cell values recovered from the .xlsx XML; formulas are shown as values, charts are not reproduced.*", ""]
        sheet_files = sorted(n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        for sheet_file in sheet_files:
            sheet_no = re.search(r"sheet(\d+)", sheet_file).group(1)
            lines.append(f"## Sheet {sheet_no}")
            lines.append("")
            try:
                root = ET.fromstring(zf.read(sheet_file))
            except ET.ParseError:
                lines.append("*(sheet XML could not be parsed)*\n")
                continue
            rows_out: list[list[str]] = []
            for row in root.iter():
                if _strip_ns(row.tag) != "row":
                    continue
                if row.attrib.get("hidden") == "1":
                    report.add("high", "hidden.row", f"Hidden row in {sheet_file} (row {row.attrib.get('r', '?')}).")
                cells: list[str] = []
                for cell in row:
                    if _strip_ns(cell.tag) != "c":
                        continue
                    cell_type = cell.attrib.get("t", "")
                    value_el = None
                    inline = None
                    for child in cell:
                        child_tag = _strip_ns(child.tag)
                        if child_tag == "v":
                            value_el = child
                        elif child_tag == "is":
                            inline = child
                    if cell_type == "s" and value_el is not None and value_el.text is not None:
                        try:
                            cells.append(shared[int(value_el.text)])
                        except (ValueError, IndexError):
                            cells.append("")
                    elif inline is not None:
                        cells.append("".join(t.text or "" for t in inline.iter() if _strip_ns(t.tag) == "t"))
                    elif value_el is not None:
                        cells.append(value_el.text or "")
                    else:
                        cells.append("")
                rows_out.append(cells)
            if rows_out:
                width = max(len(r) for r in rows_out)
                for i, row in enumerate(rows_out):
                    cells = [_esc(c) for c in row] + [""] * (width - len(row))
                    lines.append("| " + " | ".join(cells) + " |")
                    if i == 0:
                        lines.append("| " + " | ".join("---" for _ in range(width)) + " |")
            lines.append("")
        scan_urls("\n".join(lines), report)
    return ConversionResult("\n".join(lines).strip() + "\n", report, name, "xlsx")


def convert_pptx(data: bytes, name: str = "pptx") -> ConversionResult:
    report = SafetyReport()
    zf = _office_zip(data, name)
    with zf:
        names = zf.namelist()
        scan_zip_members(names, report)
        if Path(name).suffix.lower() in {".pptm", ".potm"}:
            report.add("critical", "macro.enabled_format", "Macro-enabled PowerPoint format (.pptm/.potm) — the file type itself can carry macros.")
        # Hidden slides live in presentation.xml (show="0").
        try:
            pres = ET.fromstring(zf.read("ppt/presentation.xml"))
            for sld_id in pres.iter():
                if _strip_ns(sld_id.tag) == "sldId" and sld_id.attrib.get("show") == "0":
                    report.add("high", "hidden.slide", "Hidden slide found in the presentation.")
        except KeyError:
            pass
        except ET.ParseError:
            pass
        slide_files = sorted(n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n))
        lines = [f"# {Path(name).stem}", "", "*Best-effort extraction: slide text recovered from the .pptx XML; layout, animations and embedded media are not reproduced.*", ""]
        for i, slide_file in enumerate(slide_files, 1):
            lines.append(f"## Slide {i}")
            lines.append("")
            try:
                root = ET.fromstring(zf.read(slide_file))
            except ET.ParseError:
                lines.append("*(slide XML could not be parsed)*\n")
                continue
            raw = root if isinstance(root, bytes) else ET.tostring(root, encoding="unicode")
            if 'srgbClr val="FFFFFF"' in raw or "srgbClr val='FFFFFF'" in raw:
                report.add("high", "hidden.white_text", f"White-coloured text found on slide {i} — invisible on a white background.")
            for para in root.iter():
                if _strip_ns(para.tag) != "p":
                    continue
                text = "".join(t.text or "" for t in para.iter() if _strip_ns(t.tag) == "t")
                if text.strip():
                    lines.append(text)
            lines.append("")
            rels_path = slide_file.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            _external_rels(zf, rels_path, report)
        scan_urls("\n".join(lines), report)
    return ConversionResult("\n".join(lines).strip() + "\n", report, name, "pptx")


# ---------------------------------------------------------------------------
# Dispatcher
# ---------------------------------------------------------------------------

_CONVERTERS = {
    ".html": convert_html,
    ".htm": convert_html,
    ".csv": convert_csv,
    ".json": convert_json,
    ".xml": convert_xml,
    ".txt": convert_text,
    ".md": convert_markdown,
    ".markdown": convert_markdown,
    ".zip": convert_zip,
    ".docx": convert_docx,
    ".docm": convert_docx,
    ".xlsx": convert_xlsx,
    ".xlsm": convert_xlsx,
    ".pptx": convert_pptx,
    ".pptm": convert_pptx,
}


def convert_bytes(data: bytes, filename: str) -> ConversionResult:
    """Convert raw bytes, choosing the converter from the filename extension."""
    ext = Path(filename).suffix.lower()
    if ext in _CONVERTERS:
        return _CONVERTERS[ext](data, filename)
    if ext in UNSUPPORTED_EXTENSIONS:
        raise UnsupportedFormatError(ext)
    raise UnsupportedFormatError(ext, f"Format {ext or '(no extension)'} is not supported by DocSeeker.")


def convert_file(path: str | Path) -> ConversionResult:
    """Convert a file on disk."""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"No such file: {path}")
    if path.is_dir():
        raise ValueError(f"{path} is a directory — use 'batch' mode for directories.")
    data = path.read_bytes()
    return convert_bytes(data, path.name)
