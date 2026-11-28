"""Fixture builders for DocSeeker tests.

All fixtures are built in-memory with the standard library (``zipfile`` for
the Office formats). The macro-laden fixture is a real .docm: a valid
.docx structure plus a ``word/vbaProject.bin`` part, which is exactly what
a macro-carrying Word file looks like on disk.
"""

from __future__ import annotations

import io
import zipfile

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def make_docx(*, with_macro: bool = False, with_hidden: bool = False,
              with_external_link: bool = False, with_white_text: bool = False) -> bytes:
    hidden_run = ""
    if with_hidden:
        hidden_run = (
            '<w:p><w:r><w:rPr><w:vanish/></w:rPr>'
            '<w:t>SECRET HIDDEN TEXT</w:t></w:r></w:p>'
        )
    white_run = ""
    if with_white_text:
        white_run = (
            '<w:p><w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr>'
            '<w:t>white on white</w:t></w:r></w:p>'
        )
    document = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Quarterly Report</w:t></w:r></w:p>
    <w:p><w:r><w:t>Hello world, this is the body.</w:t></w:r></w:p>
    {hidden_run}{white_run}
    <w:tbl><w:tr>
      <w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc>
      <w:tc><w:p><w:r><w:t>Price</w:t></w:r></w:p></w:tc>
    </w:tr><w:tr>
      <w:tc><w:p><w:r><w:t>Widget</w:t></w:r></w:p></w:tc>
      <w:tc><w:p><w:r><w:t>42</w:t></w:r></w:p></w:tc>
    </w:tr></w:tbl>
  </w:body>
</w:document>"""
    rels = ""
    if with_external_link:
        rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
    Target="https://example.com/report" TargetMode="External"/>
</Relationships>"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        zf.writestr("word/document.xml", document)
        if rels:
            zf.writestr("word/_rels/document.xml.rels", rels)
        if with_macro:
            # Fake-but-present VBA project part: the marker DocSeeker scans for.
            zf.writestr("word/vbaProject.bin", b"\xd0\xcf\x11\xe0FAKE-VBA-PROJECT")
    return buf.getvalue()


def make_xlsx(*, with_hidden_sheet: bool = False, with_hidden_row: bool = False) -> bytes:
    sheets = '<sheet name="Data" sheetId="1" r:id="rId1"/>'
    if with_hidden_sheet:
        sheets += '<sheet name="Secrets" sheetId="2" state="veryHidden" r:id="rId2"/>'
    workbook = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>{sheets}</sheets>
</workbook>"""
    shared = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
  <si><t>Name</t></si><si><t>Score</t></si><si><t>Alice</t></si>
</sst>"""
    hidden_attr = ' hidden="1"' if with_hidden_row else ""
    sheet1 = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
    <row r="2"{hidden_attr}><c r="A2" t="s"><v>2</v></c><c r="B2"><v>95</v></c></row>
  </sheetData>
</worksheet>"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/sharedStrings.xml", shared)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1)
    return buf.getvalue()


def make_pptx(*, with_hidden_slide: bool = False, with_white_text: bool = False) -> bytes:
    show = ' show="0"' if with_hidden_slide else ""
    presentation = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
    <p:sldId id="257" r:id="rId3"{show} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
  </p:sldIdLst>
</p:presentation>"""
    white_run = ""
    if with_white_text:
        white_run = (
            '<a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'
            '<a:t>hidden white slide text</a:t></a:r></a:p>'
        )
    slide = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree>
    <p:sp><p:txBody>
      <a:p><a:r><a:t>Welcome to the deck</a:t></a:r></a:p>
      {white_run}
    </p:txBody></p:sp>
  </p:spTree></p:cSld>
</p:sld>"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml",
                    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        zf.writestr("ppt/presentation.xml", presentation)
        zf.writestr("ppt/slides/slide1.xml", slide)
        zf.writestr("ppt/slides/slide2.xml", slide)
    return buf.getvalue()


def make_zip_with_exe() -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("readme.txt", "hello from the archive\n")
        zf.writestr("data.csv", "a,b\n1,2\n")
        zf.writestr("payload.exe", b"MZ fake executable")
        zf.writestr("inner.zip", make_zip_with_exe.__doc__ or b"PK fake")
    return buf.getvalue()


SIMPLE_HTML = """<!DOCTYPE html>
<html><head><title>Ignored title</title><style>.x{}</style></head>
<body>
<h1>Welcome</h1>
<h2>Section</h2>
<p>This is a <strong>bold</strong> and <em>italic</em> paragraph with a
<a href="https://example.com">link</a>.</p>
<ul><li>one</li><li>two</li></ul>
<ol><li>first</li><li>second</li></ol>
<table><tr><th>Name</th><th>Age</th></tr>
<tr><td>Alice</td><td>30</td></tr></table>
<pre>code block</pre>
</body></html>
"""

MALICIOUS_HTML = """<html><body>
<script>alert('xss')</script>
<p onclick="steal()">click me</p>
<a href="javascript:evil()">evil link</a>
<p style="display:none">hidden text</p>
<p style="color:#ffffff">white text</p>
<iframe src="https://evil.example.com"></iframe>
<a href="http://192.168.1.1/admin">ip link</a>
<a href="https://bit.ly/abc123">short link</a>
<a href="https://example.com/setup.exe">download</a>
</body></html>
"""

SIMPLE_CSV = "name,age,city\nAlice,30,Lahore\nBob,25,Karachi\n"
SIMPLE_JSON_LIST = '[{"name": "Alice", "age": 30}, {"name": "Bob", "age": 25}]'
SIMPLE_JSON_OBJ = '{"title": "Report", "author": "Cyber", "pages": 12}'
SIMPLE_XML = """<catalog><book id="1"><title>Dune</title><author>Frank Herbert</author></book>
<book id="2"><title>Neuromancer</title><author>William Gibson</author></book></catalog>"""
