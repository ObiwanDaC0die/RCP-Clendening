#!/usr/bin/env python3
"""Local-only draft production. No network access or publication."""
import argparse
import json
import re
import shutil
import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "working_plan"
OUT = ROOT / "build"
CHAPTERS = [
    "00_front_matter.md", "01_executive_summary.md", "02_introduction.md",
    "03_existing_and_future_without_project.md",
    "04_plan_formulation_and_evaluation.md", "05_selected_plan.md",
    "06_references.md",
]

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--format", choices=["markdown", "docx", "pdf", "all"], default="markdown")
    parser.add_argument("--refresh-snapshot", action="store_true")
    parser.add_argument("--reference-doc", type=Path, help="Approved Word style template")
    parser.add_argument("--strict", action="store_true", help="Fail on any QA warning")
    args = parser.parse_args()
    paths = [SOURCE / name for name in CHAPTERS] + sorted((SOURCE / "appendices").glob("[0-9]*.md"))
    warnings, parts = [], []
    labels = {}
    for path in paths:
        if not path.is_file():
            raise SystemExit(f"Missing required source: {path}")
        content = path.read_text(encoding="utf-8").strip()
        if not content:
            raise SystemExit(f"Empty required source: {path}")
        parts.append(content)
        for n, line in enumerate(content.splitlines(), 1):
            loc = f"{path.relative_to(ROOT)}:{n}"
            if re.search(r"\b(?:TBD|TBC|TODO|PLACEHOLDER|INSERT FIGURE)\b|\[insert[^\]]*\]", line, re.I):
                warnings.append(f"{loc}: possible unresolved placeholder")
            for target in re.findall(r"!\[[^\]]*\]\(([^)]+)\)", line):
                target = target.split(' "')[0].strip("<>")
                if not re.match(r"^[a-z]+:", target, re.I) and not (path.parent / target).is_file():
                    warnings.append(f"{loc}: missing local image {target}")
            match = re.match(r"^\s*(?:\*\*)?(Table|Figure)\s+(\d+(?:[.-]\d+)*)(?=[:.\s–—])", line, re.I)
            if match:
                key = (match[1].lower(), match[2])
                labels.setdefault(key, []).append(loc)
    for key, locations in labels.items():
        if len(locations) > 1:
            warnings.append(f"Possible duplicate caption {key}: {', '.join(locations)}")
    if not any(re.match(r"^#\s+Appendix E\b", p, re.I) for p in parts):
        warnings.append("Appendix E missing; reconcile with historical source.")
    OUT.mkdir(exist_ok=True)
    header = "# Clendening Dam Risk Communication Plan — consolidated working draft\n\n**Review status:** Draft; not approved. See quality_control/INTEGRATED_QA.md for open gates. Modular Markdown is authoritative.\n\n"
    combined = header + "\n\n---\n\n".join(parts) + "\n"
    md = OUT / "clendening_rcp.md"
    md.write_text(combined, encoding="utf-8")
    (OUT / "qa_report.json").write_text(json.dumps({"sources": [str(p.relative_to(ROOT)) for p in paths], "warnings": warnings}, indent=2) + "\n", encoding="utf-8")
    for warning in warnings:
        print("WARNING:", warning)
    if args.strict and warnings:
        raise SystemExit("QA warnings present; strict build stopped.")
    if args.refresh_snapshot:
        (SOURCE / "CONSOLIDATED_REVIEW_DRAFT.md").write_text(combined, encoding="utf-8")
    formats = ["docx", "pdf"] if args.format == "all" else [args.format]
    for fmt in formats:
        if fmt == "markdown":
            continue
        if not shutil.which("pandoc"):
            raise SystemExit("Install Pandoc for Word/PDF generation.")
        command = ["pandoc", str(md), "--from=markdown", "--toc", "--toc-depth=3",
                   "--resource-path=" + str(SOURCE) + __import__("os").pathsep + str(ROOT),
                   "-o", str(OUT / f"clendening_rcp.{fmt}")]
        if fmt == "docx" and args.reference_doc:
            command += ["--reference-doc", str(args.reference_doc.resolve())]
        if fmt == "pdf":
            if not shutil.which("xelatex"):
                raise SystemExit("Install XeLaTeX for PDF generation.")
            command += ["--pdf-engine=xelatex", "-V", "geometry:margin=1in"]
        subprocess.run(command, cwd=ROOT, check=True)
    print(f"Built {len(paths)} sources; {len(warnings)} QA warnings. Outputs: {OUT}")

if __name__ == "__main__":
    main()
