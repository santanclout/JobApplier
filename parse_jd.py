#!/usr/bin/env python3
"""Pull the addressing facts out of a pasted job description.

Extracts recipient address, company, role, reference and location, then prints a
queue.json row ready to paste. Heuristics only — every field is shown so a wrong
guess is visible rather than silent.

Usage:
    python parse_jd.py jd.txt
    Get-Content jd.txt | python parse_jd.py
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")

LABELS = {
    "role": ("job title", "role", "position", "vacancy", "title", "job"),
    "company": ("company", "organisation", "organization", "employer", "firm", "client"),
    "location": ("location", "based in", "workplace", "office"),
    "job_ref": ("reference", "ref", "job id", "job reference", "req", "requisition"),
}

# Trailing punctuation and stray brackets pick up from copy-paste.
CLEAN = str.maketrans("", "", "\"'`")


def clean(value: str) -> str:
    out = value.strip().translate(CLEAN).strip(" -–—:;,.()[]")
    # Stripping an opening bracket can orphan its partner: "Remote (UK" -> "Remote (UK)"
    for open_, close in (("(", ")"), ("[", "]")):
        if out.count(open_) > out.count(close):
            out += close
    return out.strip()


def extract(text: str) -> dict:
    facts: dict[str, str] = {}
    lines = [ln.strip() for ln in text.splitlines()]

    for line in lines:
        if not line or len(line) > 160:
            continue
        match = re.match(r"^([A-Za-z][A-Za-z /]{1,20})\s*[:\-–]\s*(.+)$", line)
        if not match:
            continue
        label, value = clean(match.group(1)).lower(), clean(match.group(2))
        if not value or value.lower() in {"n/a", "tbc", "tbd"}:
            continue
        for field, keys in LABELS.items():
            if field not in facts and label in keys:
                facts[field] = value

    emails = sorted({e.lower().rstrip(".,;:") for e in EMAIL_RE.findall(text)})

    # Prefer a recruiting address over a personal one.
    priority = ("recruit", "career", "jobs", "hiring", "hr", "talent", "apply", "resume", "cv")
    ranked = sorted(emails, key=lambda e: (0 if any(p in e.split("@")[0] for p in priority) else 1, len(e)))
    facts["to"] = ranked[0] if ranked else ""
    facts["other_emails"] = ranked[1:]

    if "role" not in facts:
        for line in lines:
            if 3 < len(line) < 90 and not line.endswith(".") and not EMAIL_RE.search(line):
                facts["role"] = clean(line)
                break

    if "company" not in facts and emails:
        domain = facts["to"].split("@")[-1]
        facts["company"] = domain.split(".")[0].replace("-", " ").title()

    return facts


def main() -> int:
    if len(sys.argv) > 1:
        raw = Path(sys.argv[1]).read_text(encoding="utf-8-sig", errors="replace")
    else:
        raw = sys.stdin.read()

    if not raw.strip():
        print("no job description supplied", file=sys.stderr)
        return 2

    facts = extract(raw)
    missing = [k for k in ("to", "company", "role") if not facts.get(k)]

    print(json.dumps(facts, indent=2, ensure_ascii=False))
    if missing:
        print(f"\nneeds a human eye: {', '.join(missing)}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
