"""Batch conversion: convert a whole directory to Markdown + safety summary."""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path

from .converters import UnsupportedFormatError, convert_file
from .safety import SafetyReport

__all__ = ["BatchItem", "BatchResult", "batch_convert"]


@dataclass
class BatchItem:
    source: Path
    output: Path | None
    status: str  # converted | unsupported | failed
    verdict: str = ""
    risk_score: int = 0
    message: str = ""


@dataclass
class BatchResult:
    items: list[BatchItem] = field(default_factory=list)

    @property
    def converted(self) -> int:
        return sum(1 for i in self.items if i.status == "converted")

    @property
    def unsupported(self) -> int:
        return sum(1 for i in self.items if i.status == "unsupported")

    @property
    def failed(self) -> int:
        return sum(1 for i in self.items if i.status == "failed")

    def summary_markdown(self) -> str:
        lines = ["# DocSeeker batch safety summary", ""]
        lines.append(f"- Files processed: **{len(self.items)}**")
        lines.append(f"- Converted: **{self.converted}**")
        lines.append(f"- Unsupported: **{self.unsupported}**")
        lines.append(f"- Failed: **{self.failed}**")
        lines.append("")
        lines.append("| File | Status | Verdict | Risk | Note |")
        lines.append("| --- | --- | --- | --- | --- |")
        for item in self.items:
            lines.append(
                f"| `{item.source.name}` | {item.status} | {item.verdict or '—'} | "
                f"{item.risk_score} | {item.message} |"
            )
        lines.append("")
        worst = [i for i in self.items if i.verdict == "dangerous"]
        if worst:
            lines.append("## ⚠️ Files flagged DANGEROUS — inspect before opening")
            lines.append("")
            for item in worst:
                lines.append(f"- `{item.source}` — {item.message}")
            lines.append("")
        return "\n".join(lines)


def batch_convert(
    input_dir: str | Path,
    output_dir: str | Path,
    *,
    include_safety: bool = True,
    recursive: bool = False,
) -> BatchResult:
    """Convert every file in ``input_dir``; write ``.md`` files to ``output_dir``.

    Returns a :class:`BatchResult`. Also writes ``SAFETY-SUMMARY.md``
    (and ``SAFETY-SUMMARY.json``) into the output directory.
    """
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)
    if not input_dir.is_dir():
        raise ValueError(f"Input directory does not exist: {input_dir}")
    output_dir.mkdir(parents=True, exist_ok=True)

    pattern = "**/*" if recursive else "*"
    files = sorted(p for p in input_dir.glob(pattern) if p.is_file())
    result = BatchResult()

    for source in files:
        stem = source.stem
        out_path = output_dir / f"{stem}.md"
        # Avoid clobbering when two files share a stem (report.md vs report.html).
        n = 1
        existing_outputs = [i.output for i in result.items]
        while out_path.exists() or out_path in existing_outputs:
            n += 1
            out_path = output_dir / f"{stem}-{n}.md"
        try:
            converted = convert_file(source)
        except UnsupportedFormatError as exc:
            result.items.append(BatchItem(source, None, "unsupported", message=str(exc)))
            continue
        except (ValueError, OSError) as exc:
            result.items.append(BatchItem(source, None, "failed", message=str(exc)))
            continue
        markdown = converted.with_safety_section() if include_safety else converted.markdown
        out_path.write_text(markdown, encoding="utf-8")
        result.items.append(
            BatchItem(
                source,
                out_path,
                "converted",
                verdict=converted.report.verdict,
                risk_score=converted.report.risk_score,
                message=f"→ {out_path.name}",
            )
        )

    (output_dir / "SAFETY-SUMMARY.md").write_text(result.summary_markdown(), encoding="utf-8")
    summary_json = {
        "total": len(result.items),
        "converted": result.converted,
        "unsupported": result.unsupported,
        "failed": result.failed,
        "items": [
            {
                "source": str(i.source),
                "output": str(i.output) if i.output else None,
                "status": i.status,
                "verdict": i.verdict,
                "risk_score": i.risk_score,
                "message": i.message,
            }
            for i in result.items
        ],
    }
    (output_dir / "SAFETY-SUMMARY.json").write_text(json.dumps(summary_json, indent=2), encoding="utf-8")
    return result
