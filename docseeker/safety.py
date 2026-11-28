"""Safety scanning for DocSeeker.

Every converted file gets a safety report. The scanner looks for things
that are commonly abused to hide malicious behaviour inside otherwise
ordinary-looking documents:

* macros / VBA code (``vbaProject.bin``, ``.docm``/``.xlsm``/``.pptm``)
* embedded scripts (``<script>``, ``javascript:`` URLs, event handlers)
* hidden content (white-on-white text, hidden sheets/rows/columns,
  ``display:none``, ``w:vanish``, hidden slides)
* embedded objects (OLE objects, embedded files, ``embeddings/`` parts)
* external links and suspicious URLs (IP-literal hosts, URL shorteners,
  look-alike / punycode domains, ``.exe``/``.scr`` downloads)
* dangerous payloads inside ZIP archives (``.exe``, ``.bat``, ``.vbs`` ...)

Nothing here executes the file. Findings are labels, not verdicts from a
sandbox -- treat a "dangerous" report as a reason to inspect the file
in a safe environment before opening it in its native application.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from urllib.parse import urlparse

__all__ = [
    "Finding",
    "SafetyReport",
    "scan_text",
    "scan_html",
    "scan_urls",
    "scan_zip_members",
    "SUSPICIOUS_URL_HOSTS",
    "DANGEROUS_ZIP_EXTENSIONS",
]

# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------

SEVERITIES = ("info", "warning", "high", "critical")
_SEVERITY_RANK = {"info": 0, "warning": 1, "high": 2, "critical": 3}


@dataclass
class Finding:
    """One safety observation."""

    severity: str  # info | warning | high | critical
    code: str  # machine-readable, e.g. "macro.vba_project"
    message: str
    detail: str = ""

    def __post_init__(self) -> None:
        if self.severity not in SEVERITIES:
            raise ValueError(f"unknown severity: {self.severity!r}")


@dataclass
class SafetyReport:
    """The safety report attached to one converted file."""

    findings: list[Finding] = field(default_factory=list)

    def add(self, severity: str, code: str, message: str, detail: str = "") -> None:
        self.findings.append(Finding(severity, code, message, detail))

    def extend(self, other: "SafetyReport") -> None:
        self.findings.extend(other.findings)

    @property
    def risk_score(self) -> int:
        """0-100 score: critical=40, high=20, warning=5, info=1 (capped at 100)."""
        weights = {"critical": 40, "high": 20, "warning": 5, "info": 1}
        return min(100, sum(weights[f.severity] for f in self.findings))

    @property
    def verdict(self) -> str:
        """clean | warning | suspicious | dangerous"""
        worst = max((_SEVERITY_RANK[f.severity] for f in self.findings), default=0)
        return {0: "clean", 1: "warning", 2: "suspicious", 3: "dangerous"}[worst]

    def by_severity(self, severity: str) -> list[Finding]:
        return [f for f in self.findings if f.severity == severity]

    def to_markdown(self) -> str:
        lines = [f"## Safety report — verdict: **{self.verdict}** (risk score {self.risk_score}/100)"]
        if not self.findings:
            lines.append("")
            lines.append("No safety findings. Nothing suspicious was detected.")
            return "\n".join(lines) + "\n"
        lines.append("")
        for f in self.findings:
            icon = {"info": "ℹ️", "warning": "⚠️", "high": "🔶", "critical": "⛔"}[f.severity]
            lines.append(f"- {icon} **[{f.severity}] {f.code}** — {f.message}")
            if f.detail:
                lines.append(f"  - Detail: `{f.detail}`")
        return "\n".join(lines) + "\n"

    def to_dict(self) -> dict:
        return {
            "verdict": self.verdict,
            "risk_score": self.risk_score,
            "findings": [
                {"severity": f.severity, "code": f.code, "message": f.message, "detail": f.detail}
                for f in self.findings
            ],
        }


# ---------------------------------------------------------------------------
# URL checks
# ---------------------------------------------------------------------------

URL_RE = re.compile(r"""https?://[^\s<>"'\)\]]+""", re.IGNORECASE)
SHORTENERS = {
    "bit.ly", "tinyurl.com", "goo.gl", "t.co", "ow.ly", "is.gd", "buff.ly",
    "adf.ly", "bit.do", "mcaf.ee", "su.pr", "shorte.st", "rb.gy", "cutt.ly",
    "rebrand.ly", "shorturl.at", "tiny.cc", "lnkd.in",
}
SUSPICIOUS_URL_HOSTS = SHORTENERS  # public alias used by tests/docs
EXECUTABLE_SUFFIXES = (".exe", ".scr", ".msi", ".bat", ".cmd", ".ps1", ".vbs", ".js", ".jar", ".apk")
_IP_RE = re.compile(r"^\d{1,3}(\.\d{1,3}){3}$")


def scan_urls(text: str, report: SafetyReport) -> None:
    """Scan free text for external / suspicious URLs."""
    seen: set[str] = set()
    for match in URL_RE.finditer(text or ""):
        url = match.group(0).rstrip(".,;:")
        if url in seen:
            continue
        seen.add(url)
        try:
            host = (urlparse(url).hostname or "").lower()
        except ValueError:
            report.add("high", "url.unparseable", "URL could not be parsed.", url)
            continue
        if not host:
            continue
        if _IP_RE.match(host):
            report.add("high", "url.ip_host", "URL uses a bare IP address as host — a common phishing trick.", url)
        elif host.startswith("xn--") or ".xn--" in host:
            report.add("high", "url.punycode", "URL uses a punycode (look-alike) domain.", url)
        elif host in SHORTENERS:
            report.add("warning", "url.shortener", "URL uses a link shortener, hiding the real destination.", url)
        elif url.lower().endswith(EXECUTABLE_SUFFIXES):
            report.add("high", "url.executable_download", "URL points directly at an executable download.", url)
        else:
            report.add("info", "url.external", "External link found.", url)


# ---------------------------------------------------------------------------
# Generic text / markup checks
# ---------------------------------------------------------------------------

_SCRIPT_RE = re.compile(r"<\s*script\b", re.IGNORECASE)
_EVENT_HANDLER_RE = re.compile(r"""\son\w+\s*=\s*["']""", re.IGNORECASE)
_JAVASCRIPT_URL_RE = re.compile(r"javascript\s*:", re.IGNORECASE)
_IFRAME_RE = re.compile(r"<\s*iframe\b", re.IGNORECASE)
_OBJECT_RE = re.compile(r"<\s*(object|embed)\b", re.IGNORECASE)
_HIDDEN_STYLE_RE = re.compile(r"(display\s*:\s*none|visibility\s*:\s*hidden|font-size\s*:\s*0)", re.IGNORECASE)
_WHITE_TEXT_RE = re.compile(r"color\s*:\s*(#fff(fff)?|white)\b", re.IGNORECASE)
_FORM_RE = re.compile(r"<\s*form\b", re.IGNORECASE)
_META_REFRESH_RE = re.compile(r"http-equiv\s*=\s*[\"']refresh[\"']", re.IGNORECASE)


def scan_text(text: str, report: SafetyReport) -> None:
    """Cheap generic checks that apply to any text-based content."""
    if not text:
        return
    if _SCRIPT_RE.search(text):
        report.add("critical", "script.embedded", "Embedded <script> tag found — active code inside the document.")
    if _JAVASCRIPT_URL_RE.search(text):
        report.add("high", "script.javascript_url", "A javascript: URL was found — code that runs on click.")
    if _EVENT_HANDLER_RE.search(text):
        report.add("high", "script.event_handler", "Inline event handler (e.g. onclick=) found — code that runs on interaction.")
    if _IFRAME_RE.search(text):
        report.add("warning", "embed.iframe", "An <iframe> was found — external content loaded inside the document.")
    if _OBJECT_RE.search(text):
        report.add("warning", "embed.object", "An <object>/<embed> element was found — embedded content.")
    if _FORM_RE.search(text):
        report.add("info", "form.present", "A <form> element was found — the document collects input.")
    if _META_REFRESH_RE.search(text):
        report.add("warning", "redirect.meta_refresh", "A meta-refresh redirect was found.")
    scan_urls(text, report)


def scan_html(text: str, report: SafetyReport) -> None:
    """HTML-specific hidden-content checks, on top of the generic ones."""
    scan_text(text, report)
    if _HIDDEN_STYLE_RE.search(text):
        report.add("high", "hidden.css", "Hidden content via CSS (display:none, visibility:hidden, or zero font size).")
    if _WHITE_TEXT_RE.search(text):
        report.add("high", "hidden.white_text", "White-on-white text styling found — text invisible to the reader.")
    if re.search(r"<\s*input[^>]*type\s*=\s*[\"']hidden[\"']", text, re.IGNORECASE):
        report.add("warning", "hidden.form_field", "Hidden form field found.")


# ---------------------------------------------------------------------------
# ZIP / Office container checks
# ---------------------------------------------------------------------------

DANGEROUS_ZIP_EXTENSIONS = {
    ".exe", ".scr", ".msi", ".bat", ".cmd", ".ps1", ".vbs", ".vbe", ".js",
    ".jse", ".jar", ".apk", ".com", ".pif", ".hta", ".wsf", ".lnk",
}
MACRO_EXTENSIONS = {".docm", ".xlsm", ".pptm", ".dotm", ".xltm", ".potm"}


def scan_zip_members(member_names: list[str], report: SafetyReport) -> None:
    """Flag risky members of a ZIP container (Office file or plain .zip)."""
    lowered = [n.lower() for n in member_names]
    if any("vbaproject.bin" in n for n in lowered):
        report.add(
            "critical", "macro.vba_project",
            "VBA macro project (vbaProject.bin) is embedded in this file — macros can run code.",
        )
    if any(n.endswith(".bin") and "macros" in n for n in lowered):
        report.add("critical", "macro.bin", "Macro binary part found inside the file.")
    if any("/embeddings/" in n or n.startswith("embeddings/") for n in lowered):
        emb = [n for n in member_names if "embeddings/" in n.lower()]
        report.add("warning", "embed.ole_object", "Embedded OLE object(s) found — files hidden inside the document.", ", ".join(emb))
    if any("oleobject" in n for n in lowered):
        report.add("warning", "embed.ole_object", "Embedded OLE object part found inside the file.")
    if any(n.endswith(".emf") or n.endswith(".wmf") for n in lowered):
        report.add("info", "embed.emf_wmf", "EMF/WMF vector image found — a format historically abused for exploits.")
    dangerous = [n for n in member_names if any(n.lower().endswith(ext) for ext in DANGEROUS_ZIP_EXTENSIONS)]
    for name in dangerous:
        report.add("critical", "zip.dangerous_member", f"Dangerous executable member inside the archive: {name}", name)
    if any(n.lower().endswith(".zip") for n in member_names):
        report.add("info", "zip.nested", "Nested ZIP archive found inside this file.")
