#!/usr/bin/env python3
"""Markdown/plain-text -> DOCX renderer for CVs and cover letters.

Two source formats, one output format:

  cv/master.md          structured markdown   -> cv/master.docx
  letters/2026-001-x.txt  plain letter text    -> letters/2026-001-x.docx

Usage:
    python docgen.py cv/master.md
    python docgen.py letters/2026-001-acme.txt
    python docgen.py --all
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent

BODY_FONT = "Calibri"
BODY_SIZE = Pt(10)
INK = RGBColor(0x1A, 0x1A, 0x1A)
MUTED = RGBColor(0x44, 0x44, 0x44)
RULE = "8A8A8A"


# ------------------------------------------------------------------ plumbing

def new_document(margin_in: float = 0.6) -> Document:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(margin_in)
        section.bottom_margin = Inches(margin_in)
        section.left_margin = Inches(margin_in + 0.05)
        section.right_margin = Inches(margin_in + 0.05)
    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = BODY_SIZE
    normal.font.color.rgb = INK
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    pf = normal.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    return doc


def bottom_rule(paragraph, weight: int = 6) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(weight))
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), RULE)
    borders.append(bottom)
    p_pr.append(borders)


def run(paragraph, text: str, *, bold=False, italic=False, size=None,
        color=None, all_caps=False, spacing=None):
    r = paragraph.add_run(text)
    r.bold = bold
    r.italic = italic
    if size:
        r.font.size = size
    if color:
        r.font.color.rgb = color
    if all_caps:
        r.font.all_caps = True
    if spacing is not None:
        r.font._element.rPr.append(_char_spacing(spacing))
    return r


def _char_spacing(twips: int):
    el = OxmlElement("w:spacing")
    el.set(qn("w:val"), str(twips))
    return el


BOLD_RE = re.compile(r"\*\*(.+?)\*\*")


def add_rich(paragraph, text: str, *, size=None, color=None, italic=False):
    """Render **bold** spans inside a line of text."""
    pos = 0
    for match in BOLD_RE.finditer(text):
        if match.start() > pos:
            run(paragraph, text[pos:match.start()], size=size, color=color, italic=italic)
        run(paragraph, match.group(1), bold=True, size=size, color=color, italic=italic)
        pos = match.end()
    if pos < len(text):
        run(paragraph, text[pos:], size=size, color=color, italic=italic)


def para(doc, *, before=0, after=0, align=None, indent=None, hanging=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if align is not None:
        p.alignment = align
    if indent is not None:
        pf.left_indent = Inches(indent)
    if hanging is not None:
        pf.first_line_indent = Inches(-hanging)
    return p


# ------------------------------------------------------------------- CV build

def build_cv(source: Path, out: Path) -> Path:
    doc = new_document(0.55)
    lines = source.read_text(encoding="utf-8-sig").splitlines()
    i = 0
    name_seen = False
    subtitle_done = False

    while i < len(lines):
        raw = lines[i]
        line = raw.rstrip()
        stripped = line.strip()
        i += 1

        if not stripped:
            continue

        # H1 -> name header
        if stripped.startswith("# "):
            p = para(doc, after=2)
            run(p, stripped[2:].strip(), bold=True, size=Pt(22), spacing=20)
            name_seen = True
            continue

        # Document label directly under the name
        if name_seen and not subtitle_done and re.fullmatch(r"(curriculum vitae|cv|resume)", stripped, re.I):
            p = para(doc, after=5)
            run(p, stripped, size=Pt(8.5), color=MUTED, all_caps=True, spacing=60)
            subtitle_done = True
            continue

        # H2 -> section rule
        if stripped.startswith("## "):
            p = para(doc, before=7, after=4)
            run(p, stripped[3:].strip(), bold=True, size=Pt(10),
                color=MUTED, all_caps=True, spacing=30)
            bottom_rule(p)
            continue

        # H3 -> role / project line
        if stripped.startswith("### "):
            p = para(doc, before=4, after=1)
            add_rich(p, stripped[4:].strip(), size=Pt(10.5))
            for r in p.runs:
                r.bold = True
            continue

        # horizontal rule
        if set(stripped) == {"-"} and len(stripped) >= 3:
            p = para(doc, before=2, after=2)
            bottom_rule(p, weight=4)
            continue

        # bullets
        if stripped.startswith(("- ", "* ", "• ")):
            p = para(doc, after=1, indent=0.22, hanging=0.16)
            run(p, "•  ", size=BODY_SIZE, color=MUTED)
            add_rich(p, stripped[2:].strip())
            continue

        # numbered lines
        if re.match(r"^\d+\.\s", stripped):
            p = para(doc, after=1.5, indent=0.22, hanging=0.16)
            add_rich(p, stripped)
            continue

        # contact / body paragraph
        p = para(doc, after=2)
        add_rich(p, stripped, size=BODY_SIZE)

    _truncate_trailing(doc)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out)
    return out


# --------------------------------------------------------------- letter build

def build_letter(source: Path, out: Path, *, sender_block: str | None = None) -> Path:
    doc = new_document(0.85)
    text = source.read_text(encoding="utf-8-sig").strip()
    blocks = [b for b in text.split("\n\n") if b.strip()]

    for index, block in enumerate(blocks):
        lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
        is_subject = lines and re.match(r"^(re|subject|application)\b", lines[0], re.I)
        is_signature = index == len(blocks) - 1 and len(lines) <= 3

        for ln in lines:
            if is_subject:
                p = para(doc, after=8)
                run(p, ln, bold=True)
            elif is_signature:
                p = para(doc, after=0)
                add_rich(p, ln)
            else:
                p = para(doc, after=0)
                add_rich(p, ln)

        if is_signature:
            continue

        if index + 1 < len(blocks):
            gap = 10 if is_subject else 8
            para(doc, after=gap)

    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out)
    return out


# ---------------------------------------------------------------- dispatch

def _truncate_trailing(doc) -> None:
    body = doc.element.body
    for child in list(body)[::-1]:
        if child.tag.endswith("sectPr"):
            continue
        if child.tag.endswith("p") and not "".join(child.itertext()).strip():
            body.remove(child)
        else:
            break


def to_pdf(docx_path: Path) -> Path | None:
    """Convert with the installed Word engine; None if the converter is absent."""
    try:
        from docx2pdf import convert
    except ImportError:
        print("   pdf: docx2pdf not installed (pip install docx2pdf)")
        return None
    out = docx_path.with_suffix(".pdf")
    try:
        convert(str(docx_path), str(out))
    except Exception as exc:  # noqa: BLE001 - Word COM raises broadly
        print(f"   pdf: conversion failed — {exc}")
        return None
    return out if out.exists() else None


def render(path: Path, want_pdf: bool = True) -> tuple[Path, Path | None]:
    out = path.with_suffix(".docx")
    if path.suffix.lower() == ".md":
        built = build_cv(path, out)
    elif path.suffix.lower() == ".txt":
        built = build_letter(path, out)
    else:
        raise ValueError(f"unsupported source: {path}")
    return built, (to_pdf(built) if want_pdf else None)


def main() -> int:
    ap = argparse.ArgumentParser(description="Render CV/letter sources to DOCX.")
    ap.add_argument("paths", nargs="*", help="source files")
    ap.add_argument("--all", action="store_true", help="render everything in cv/ and letters/")
    ap.add_argument("--no-pdf", action="store_true", help="docx only, skip PDF export")
    args = ap.parse_args()

    targets: list[Path] = [Path(p) if Path(p).is_absolute() else (ROOT / p) for p in args.paths]
    if args.all or not targets:
        targets = sorted(
            [p for p in (ROOT / "cv").glob("*.md")]
            + [p for p in (ROOT / "letters").glob("*.txt")]
        )

    if not targets:
        print("nothing to render")
        return 0

    # Two sources with the same stem in one run would overwrite each other.
    seen: dict[Path, Path] = {}
    for src in targets:
        dest = src.with_suffix(".docx").resolve()
        if dest in seen:
            print(f"collision: {seen[dest].name} and {src.name} both map to {dest.name}")
            return 1
        seen[dest] = src

    for src in targets:
        if not src.exists():
            print(f"missing: {src}")
            continue
        dest, pdf = render(src, want_pdf=not args.no_pdf)
        words = len(src.read_text(encoding="utf-8-sig").split())
        print(f"{src.name:<40} -> {dest.name:<40} {words} words")
        if pdf:
            print(f"{'':<40} -> {pdf.name}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
