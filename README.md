# DocSeeker

A file-to-Markdown converter CLI with **safety flags** — convert documents to clean Markdown for LLM pipelines, and get a safety report for every file: macros, embedded scripts, hidden content, embedded objects, external links and suspicious URLs.

Built with the **Python standard library only** — no dependencies, fully offline.

> **Inspired by [MarkItDown](https://github.com/microsoft/markitdown)** by Microsoft — a lightweight Python utility that converts almost any file to Markdown for LLM pipelines (PDF, Word, PowerPoint, Excel, images, audio, HTML, CSV/JSON/XML, ZIP contents, YouTube URLs). MarkItDown is MIT-licensed. DocSeeker is an original, from-scratch reimplementation of that *concept* — none of MarkItDown's code is copied here — with a different angle: stdlib-only conversion plus a safety scanner. The upgrade is the safety layer: MarkItDown converts files; DocSeeker converts them **and tells you whether the file is trying to hide something**.

## What it does

| Format | Result |
| --- | --- |
| HTML / HTM | Headings, lists, tables, links → Markdown |
| CSV | → Markdown table |
| JSON | Objects → headings/bullets; list of objects → Markdown table |
| XML | Element tree → headings/bullets |
| TXT / MD | Passed through (with safety scan) |
| ZIP | Member listing + each supported member converted |
| DOCX / XLSX / PPTX | **Best-effort** text extraction — these are ZIPs, so DocSeeker reads their XML with `zipfile` + `xml.etree` (headings, paragraphs, tables, sheets, slide text) |
| DOCM / XLSM / PPTM | Converted like above **and flagged critical** — macro-enabled formats |

### Safety flags (the upgrade)

Every conversion returns a safety report with a verdict — `clean`, `warning`, `suspicious`, or `dangerous` — and a 0–100 risk score. It flags:

- **Macros** — `vbaProject.bin` inside Office files, `.docm`/`.xlsm`/`.pptm` formats
- **Embedded scripts** — `<script>` tags, `javascript:` URLs, inline event handlers (`onclick=`)
- **Hidden content** — white-on-white text, `display:none` / `visibility:hidden`, `w:vanish`, hidden sheets / rows / slides, zero-size fonts
- **Embedded objects** — OLE objects, `embeddings/` parts, iframes, `<object>`/`<embed>`
- **External links & suspicious URLs** — bare-IP hosts, punycode look-alike domains, URL shorteners, direct executable downloads
- **Dangerous ZIP members** — `.exe`, `.bat`, `.vbs`, `.ps1`, `.scr` … hidden inside an archive

### Honest limits

DocSeeker is stdlib-only, so some formats are **reported as unsupported with a clear message — never silently half-converted**:

- **PDF** — no real PDF parser exists in the stdlib
- **Images (PNG/JPG/…)** — no OCR or captioning offline
- **Audio/video** — no speech transcription offline
- **Legacy .doc/.xls/.ppt** — binary OLE formats; save as .docx/.xlsx/.pptx and retry
- **EPUB, YouTube URLs** — not supported yet

## Install

Requires Python 3.9+. No dependencies.

```bash
git clone https://github.com/CyberBoy50/DocSeeker.git
cd DocSeeker
pip install -e .        # optional — or just run it directly
```

Run without installing:

```bash
python -m docseeker --help
```

## Usage

```bash
# Convert one file to stdout
python -m docseeker convert report.docx

# Write Markdown + append the safety report
python -m docseeker convert report.docx -o report.md --safety

# Safety report as JSON (stderr) + verdict line
python -m docseeker convert invoice.html --json

# Convert a whole directory (writes .md files + SAFETY-SUMMARY.md/.json)
python -m docseeker batch ./inbox -o ./out

# Include subdirectories, skip safety sections in the .md files
python -m docseeker batch ./inbox -o ./out --recursive --no-safety

# List supported / unsupported formats
python -m docseeker formats
```

Exit codes: `0` converted, `1` error, `2` unsupported format.

### Python API

```python
from docseeker import convert_file, batch_convert

result = convert_file("report.docx")
print(result.markdown)
print(result.report.verdict, result.report.risk_score)  # e.g. "dangerous" 40
print(result.with_safety_section())  # markdown + safety report

summary = batch_convert("./inbox", "./out")
print(summary.converted, summary.unsupported, summary.failed)
```

## Examples

```bash
$ python -m docseeker convert samples/macro-doc.docm --safety
# Quarterly Report
...
---
## Safety report — verdict: **dangerous** (risk score 80/100)
- ⛔ **[critical] macro.vba_project** — VBA macro project (vbaProject.bin) is embedded in this file — macros can run code.
- ⛔ **[critical] macro.enabled_format** — Macro-enabled Word format (.docm/.dotm) — the file type itself can carry macros.

$ python -m docseeker convert notes.pdf
unsupported: Unsupported format .pdf: PDF parsing needs a real PDF parser (e.g. pypdf) — not available in the Python standard library. DocSeeker will not guess at PDF content.

$ python -m docseeker batch ./inbox -o ./out
batch done: 6 converted, 1 unsupported, 0 failed — see out/SAFETY-SUMMARY.md
warning: 1 file(s) flagged DANGEROUS — inspect before opening:
  - inbox/macro-doc.docm
```

## Safety notes

- DocSeeker **never executes** the file it converts. Findings are static labels, not sandbox verdicts — a `dangerous` report means "inspect this in a safe environment before opening it in its native app", not "this file is definitely malware".
- A clean report does **not** prove a file is safe. It only means none of the checks above found anything.
- Only convert files you are allowed to read. Do not use DocSeeker output as a substitute for antivirus software.

## Tests

```bash
python -m unittest discover -s tests -v
```

The suite builds its own fixtures (including a macro-laden `.docm` fixture with a real `vbaProject.bin` part) — no sample files are committed.

## License

MIT — see [LICENSE](LICENSE). Original concept: [MarkItDown](https://github.com/microsoft/markitdown) by Microsoft (MIT).
