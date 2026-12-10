#!/usr/bin/env python3
"""Dump the text layer of a PDF so it can be read and restructured.

Usage:
    python pdftotext.py cv/original-cv.pdf
    python pdftotext.py certs/*.pdf --out txt/
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from pypdf import PdfReader


def extract(path: Path) -> str:
    reader = PdfReader(str(path))
    chunks: list[str] = []
    for page in reader.pages:
        chunks.append(page.extract_text() or "")
    return "\n".join(chunks)


def main() -> int:
    ap = argparse.ArgumentParser(description="Extract text from PDFs.")
    ap.add_argument("files", nargs="+")
    ap.add_argument("--out", help="directory for .txt output; default is stdout")
    args = ap.parse_args()

    out_dir = Path(args.out) if args.out else None
    if out_dir:
        out_dir.mkdir(parents=True, exist_ok=True)

    for name in args.files:
        path = Path(name)
        if not path.exists():
            print(f"missing: {path}", file=sys.stderr)
            continue
        try:
            text = extract(path)
        except Exception as exc:  # noqa: BLE001
            print(f"failed {path.name}: {exc}", file=sys.stderr)
            continue

        if out_dir:
            dest = out_dir / (path.stem + ".txt")
            dest.write_text(text, encoding="utf-8")
            print(f"{path.name} -> {dest}  ({len(text.split())} words)")
        else:
            print(f"===== {path.name} =====")
            print(text.strip())
            print()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
