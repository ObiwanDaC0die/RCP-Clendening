#!/usr/bin/env python3
"""Split a tracked-change DOCX draft into one Markdown file per Heading 1 section.

The script reads current document content: it includes ordinary and inserted text,
and excludes text marked as deleted or moved-from in Word track changes.

Examples
--------
Use the configured Windows paths:
    python split_clendening_sections.py

Override the paths when needed:
    python split_clendening_sections.py --input clendening_master_draft.docx --output sections
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterator
from xml.etree import ElementTree as ET
from zipfile import ZipFile

# User-provided default paths.  The raw strings preserve Windows backslashes.
DEFAULT_INPUT = Path(
    r"C:\Users\h1pmdjat\OneDrive - US Army Corps of Engineers\Documents\~GitHub Repositories\RCP-Clendening\draft_document\clendening_master_draft.docx"
)
DEFAULT_OUTPUT = Path(
    r"C:\Users\h1pmdjat\OneDrive - US Army Corps of Engineers\Documents\~GitHub Repositories\RCP-Clendening\sections"
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}

# This cover-page Heading 1 is not a substantive section.  Its text is retained
# in 00_front_matter.md if any body content precedes the first saved section.
NON_SECTION_HEADING_1 = {"risk communication plan"}


@dataclass
class Block:
    """A paragraph or table extracted from the DOCX body."""

    kind: str
    text: str
    style_id: str = ""
    is_list_item: bool = False
    table_rows: list[list[str]] = field(default_factory=list)


@dataclass
class Section:
    """A top-level (Heading 1) section and the body blocks that belong to it."""

    title: str
    blocks: list[Block] = field(default_factory=list)


def qn(local_name: str) -> str:
    """Return a Clark-notation XML name for a WordprocessingML tag."""
    return f"{{{W_NS}}}{local_name}"


def normalize_space(value: str) -> str:
    """Collapse Word's incidental whitespace without changing paragraph breaks."""
    return re.sub(r"\s+", " ", value).strip()


def active_text(element: ET.Element) -> str:
    """Extract visible current text, excluding deleted/moved-from revision content.

    Word stores tracked revisions in XML wrappers.  A high-level DOCX reader may
    omit inserted paragraphs entirely, so this traversal is intentionally OOXML
    based.  It keeps ordinary text, w:ins, and w:moveTo content.
    """
    excluded = {qn("del"), qn("moveFrom")}
    text_nodes = {qn("t"), qn("delText"), qn("instrText")}
    parts: list[str] = []

    def visit(node: ET.Element, hidden: bool = False) -> None:
        hidden = hidden or node.tag in excluded
        if node.tag in text_nodes:
            # w:delText only occurs in deleted revision content and is excluded.
            if not hidden and node.tag != qn("delText"):
                parts.append(node.text or "")
            return
        if node.tag == qn("tab") and not hidden:
            parts.append("\t")
        elif node.tag in {qn("br"), qn("cr")} and not hidden:
            parts.append("\n")
        for child in node:
            visit(child, hidden)

    visit(element)
    return normalize_space("".join(parts))


def paragraph_style_id(paragraph: ET.Element) -> str:
    style = paragraph.find("./w:pPr/w:pStyle", NS)
    return "" if style is None else style.get(qn("val"), "")


def is_heading_1(style_id: str) -> bool:
    """Recognize common Word style IDs for Heading 1."""
    normalized = re.sub(r"[^a-z0-9]", "", style_id.casefold())
    return normalized in {"heading1", "heading01"}


def is_heading(style_id: str) -> int | None:
    """Return a Word heading level when the paragraph uses a Heading style."""
    normalized = re.sub(r"[^a-z0-9]", "", style_id.casefold())
    match = re.fullmatch(r"heading0?([1-9])", normalized)
    return int(match.group(1)) if match else None


def is_list_paragraph(paragraph: ET.Element) -> bool:
    return paragraph.find("./w:pPr/w:numPr", NS) is not None


def extract_table(table: ET.Element) -> list[list[str]]:
    """Extract a Word table to rows of visible text.

    Vertically merged continuation cells are left blank.  This preserves table
    shape while avoiding duplicated text in Markdown output.
    """
    rows: list[list[str]] = []
    for row in table.findall("./w:tr", NS):
        cells: list[str] = []
        for cell in row.findall("./w:tc", NS):
            v_merge = cell.find("./w:tcPr/w:vMerge", NS)
            if v_merge is not None and v_merge.get(qn("val")) is None:
                cells.append("")
                continue
            paragraphs = cell.findall("./w:p", NS)
            cell_text = "<br>".join(
                text for paragraph in paragraphs if (text := active_text(paragraph))
            )
            cells.append(cell_text)
        if cells:
            rows.append(cells)
    return rows


def iter_body_blocks(document_root: ET.Element) -> Iterator[Block]:
    """Yield paragraphs and tables in the order they occur in the document body."""
    body = document_root.find("w:body", NS)
    if body is None:
        raise ValueError("The DOCX does not contain a WordprocessingML document body.")

    for child in body:
        if child.tag == qn("p"):
            text = active_text(child)
            # Keep blank paragraphs only where they do not affect Markdown; they
            # are intentionally ignored because section files use semantic blocks.
            if text:
                yield Block(
                    kind="paragraph",
                    text=text,
                    style_id=paragraph_style_id(child),
                    is_list_item=is_list_paragraph(child),
                )
        elif child.tag == qn("tbl"):
            rows = extract_table(child)
            if rows:
                yield Block(kind="table", text="", table_rows=rows)


def slugify(title: str, max_length: int = 90) -> str:
    """Create a readable lower-snake-case filename stem from a heading."""
    title = unicodedata.normalize("NFKD", title).encode("ascii", "ignore").decode()
    # Remove a leading numeric chapter prefix (for example, "1. Introduction").
    title = re.sub(r"^\s*\d+(?:\.\d+)*\.?\s*", "", title)
    title = re.sub(r"[^a-zA-Z0-9]+", "_", title.casefold()).strip("_")
    title = re.sub(r"_+", "_", title)
    return (title[:max_length].rstrip("_") or "untitled_section")


def markdown_table(rows: list[list[str]]) -> list[str]:
    """Render a rectangular Markdown table, using the first row as its header."""
    width = max(len(row) for row in rows)
    normalized_rows = [row + [""] * (width - len(row)) for row in rows]

    def escape(cell: str) -> str:
        return cell.replace("|", r"\|").replace("\n", "<br>").strip()

    header = [escape(cell) or " " for cell in normalized_rows[0]]
    lines = ["| " + " | ".join(header) + " |"]
    lines.append("| " + " | ".join("---" for _ in range(width)) + " |")
    for row in normalized_rows[1:]:
        lines.append("| " + " | ".join(escape(cell) for cell in row) + " |")
    return lines


def render_section(section: Section) -> str:
    """Convert one Heading 1 section to a GitHub-friendly Markdown document."""
    lines: list[str] = [f"# {section.title}", ""]
    previous_was_list = False

    for block in section.blocks:
        if block.kind == "table":
            if lines[-1] != "":
                lines.append("")
            lines.extend(markdown_table(block.table_rows))
            lines.append("")
            previous_was_list = False
            continue

        level = is_heading(block.style_id)
        if level and level > 1:
            if lines[-1] != "":
                lines.append("")
            # Heading 2 in Word becomes ## in a file already headed by Heading 1.
            lines.append(f"{'#' * min(level, 6)} {block.text}")
            lines.append("")
            previous_was_list = False
        elif block.is_list_item:
            if not previous_was_list and lines[-1] != "":
                lines.append("")
            lines.append(f"- {block.text}")
            previous_was_list = True
        else:
            if lines[-1] != "":
                lines.append("")
            lines.append(block.text)
            lines.append("")
            previous_was_list = False

    # End each Markdown file with exactly one final newline.
    return "\n".join(lines).rstrip() + "\n"


def split_document(input_path: Path, output_dir: Path, clean: bool = False) -> list[dict[str, str]]:
    """Read *input_path* and write one Markdown file per substantive Heading 1."""
    if not input_path.is_file():
        raise FileNotFoundError(f"Input DOCX was not found: {input_path}")

    if clean and output_dir.exists():
        shutil.rmtree(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    with ZipFile(input_path) as package:
        try:
            document_root = ET.fromstring(package.read("word/document.xml"))
        except KeyError as exc:
            raise ValueError("The input file is not a valid .docx Word package.") from exc

    sections: list[Section] = []
    front_matter: list[Block] = []
    current_section: Section | None = None

    for block in iter_body_blocks(document_root):
        if block.kind == "paragraph" and is_heading_1(block.style_id):
            normalized_title = normalize_space(block.text).casefold()
            if normalized_title in NON_SECTION_HEADING_1:
                current_section = None
                continue
            current_section = Section(title=block.text)
            sections.append(current_section)
            continue

        if current_section is None:
            front_matter.append(block)
        else:
            current_section.blocks.append(block)

    if not sections:
        raise ValueError("No Heading 1 sections were found. Check the document's heading styles.")

    manifest: list[dict[str, str]] = []
    used_stems: set[str] = set()

    # Save non-cover material before the first substantive section, if present.
    if front_matter:
        front = Section(title="Front Matter", blocks=front_matter)
        front_name = "00_front_matter.md"
        (output_dir / front_name).write_text(render_section(front), encoding="utf-8", newline="\n")
        manifest.append({"file": front_name, "title": front.title})

    for number, section in enumerate(sections, start=1):
        stem = slugify(section.title)
        unique_stem = stem
        duplicate = 2
        while unique_stem in used_stems:
            unique_stem = f"{stem}_{duplicate}"
            duplicate += 1
        used_stems.add(unique_stem)

        filename = f"{number:02d}_{unique_stem}.md"
        (output_dir / filename).write_text(
            render_section(section), encoding="utf-8", newline="\n"
        )
        manifest.append({"file": filename, "title": section.title})

    (output_dir / "sections_manifest.json").write_text(
        json.dumps(manifest, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
        newline="\n",
    )
    return manifest


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Split a tracked-change DOCX draft into GitHub-friendly Markdown sections."
    )
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT, help="Path to the source .docx file.")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="Directory for generated .md files.")
    parser.add_argument(
        "--clean",
        action="store_true",
        help="Delete the output directory before writing. Use only for a generated directory.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    manifest = split_document(args.input, args.output, clean=args.clean)
    print(f"Wrote {len(manifest)} files to: {args.output}")
    for entry in manifest:
        print(f"  {entry['file']}  <-  {entry['title']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
