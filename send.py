#!/usr/bin/env python3
"""Send approved job-application emails from a queue.

Idempotent (never sends the same entry twice), rate-limited, dry-run by default.
Requires only the standard library.

Usage:
    python send.py --list
    python send.py --approve 2026-001,2026-004
    python send.py                 # dry run: validates and prints, sends nothing
    python send.py --live          # actually sends
"""

from __future__ import annotations

import argparse
import json
import os
import smtplib
import ssl
import sys
import time
from datetime import date, datetime, timezone
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CONFIG_PATH = ROOT / "config.json"
QUEUE_PATH = ROOT / "queue.json"
SENT_PATH = ROOT / "sent.log.jsonl"

# Populated in main(); validate() builds subjects from it.
CFG: dict = {}

# Explicit map: Windows registries are inconsistent about docx/pdf and a wrong
# maintype makes Outlook show the attachment as a bare icon.
MIME = {
    ".pdf": "application/pdf",
    ".doc": "application/msword",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".txt": "text/plain",
    ".rtf": "application/rtf",
}


# ---------------------------------------------------------------- io helpers

def load_config() -> dict:
    if not CONFIG_PATH.exists():
        sys.exit(f"missing {CONFIG_PATH.name} — copy config.example.json and fill it in")
    cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8-sig"))
    required = ["gmail_user", "sender_name", "daily_cap"]
    missing = [k for k in required if not cfg.get(k)]
    if missing:
        sys.exit(f"config.json missing keys: {', '.join(missing)}")
    # Password never lives in the repo file; env var wins.
    cfg["gmail_app_password"] = os.environ.get("GMAIL_APP_PASSWORD") or cfg.get("gmail_app_password")
    return cfg


def load_queue() -> list[dict]:
    if not QUEUE_PATH.exists():
        sys.exit(f"missing {QUEUE_PATH.name} — copy queue.example.json and add entries")
    return json.loads(QUEUE_PATH.read_text(encoding="utf-8-sig"))


def save_queue(queue: list[dict]) -> None:
    QUEUE_PATH.write_text(json.dumps(queue, indent=2, ensure_ascii=False), encoding="utf-8")


def sent_ids_today() -> tuple[set[str], int]:
    """Return all ids ever sent, plus the count sent today (UTC date)."""
    ids: set[str] = set()
    today = date.today().isoformat()
    count_today = 0
    if SENT_PATH.exists():
        for line in SENT_PATH.read_text(encoding="utf-8-sig").splitlines():
            if not line.strip():
                continue
            try:
                rec = json.loads(line)
            except json.JSONDecodeError:
                continue
            ids.add(rec.get("id", ""))
            if rec.get("sent_at", "").startswith(today):
                count_today += 1
    return ids, count_today


def log_sent(entry: dict, message_id: str) -> None:
    rec = {
        "id": entry["id"],
        "company": entry.get("company"),
        "role": entry.get("role"),
        "to": entry.get("to"),
        "message_id": message_id,
        "sent_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }
    with SENT_PATH.open("a", encoding="utf-8") as fh:
        fh.write(json.dumps(rec, ensure_ascii=False) + "\n")


# ------------------------------------------------------------- validation

def read_body(entry: dict) -> str:
    body_file = entry.get("body_file")
    if not body_file:
        raise ValueError("no body_file")
    path = (ROOT / body_file).resolve()
    if not path.exists():
        raise ValueError(f"letter file not found: {body_file}")
    return path.read_text(encoding="utf-8")


def build_subject(cfg: dict, entry: dict) -> str:
    """Explicit subject wins; otherwise a conventional, unambiguous one."""
    if entry.get("subject"):
        return entry["subject"]
    parts = ["Application", entry["role"]]
    if entry.get("job_ref"):
        parts.append(f"Ref {entry['job_ref']}")
    parts.append(cfg["sender_name"])
    return " — ".join(parts)


def resolve_attachments(cfg: dict, entry: dict) -> list[Path]:
    """Per-entry attachments plus config defaults. Glob patterns supported.

    A per-entry CV replaces cv/master.pdf rather than being attached beside it,
    so a tailored variant never arrives with the generic master next to it.
    """
    own = list(entry.get("attachments", []))
    defaults = list(cfg.get("default_attachments", []))
    if any(str(p).replace("\\", "/").startswith("cv/") for p in own):
        defaults = [d for d in defaults if not str(d).startswith("cv/")]

    out: list[Path] = []
    seen: set[Path] = set()
    for pattern in own + defaults:
        matches = sorted(ROOT.glob(pattern)) if any(c in pattern for c in "*?[") else [ROOT / pattern]
        for match in matches:
            resolved = match.resolve()
            if resolved.exists() and resolved not in seen:
                seen.add(resolved)
                out.append(resolved)
    return out


def validate(entry: dict, all_entries: list[dict]) -> list[str]:
    """Return a list of problems. Empty list means safe to send."""
    problems: list[str] = []

    for key in ("id", "to", "company", "role"):
        if not entry.get(key):
            problems.append(f"missing field: {key}")
    if problems:
        return problems  # nothing downstream is meaningful without these

    if not entry.get("approved"):
        problems.append("not approved")

    to = str(entry["to"])
    if "@" not in to or "." not in to.split("@")[-1]:
        problems.append(f"looks like a bad address: {to}")

    try:
        body = read_body(entry)
    except ValueError as exc:
        problems.append(str(exc))
        return problems

    if len(body.split()) < 120:
        problems.append(f"letter is short ({len(body.split())} words) — likely truncated")

    company = entry["company"].strip()
    subject = build_subject(CFG, entry)
    haystack = f"{subject}\n{body[:1200]}".lower()
    if company.lower() not in haystack:
        problems.append(f"company name '{company}' does not appear in subject or opening")
    if entry.get("role") and entry["role"].lower() not in haystack:
        problems.append(f"role '{entry['role']}' does not appear in subject or opening")

    # Catches the copy-paste horror: another employer named in this letter.
    for other in all_entries:
        if other is entry or not other.get("company"):
            continue
        name = other["company"].strip()
        if len(name) < 4 or name.lower() == company.lower():
            continue
        if name.lower() in body.lower():
            problems.append(f"mentions a different employer: '{name}'")

    resolved = resolve_attachments(CFG, entry)
    if not resolved:
        problems.append("no attachments resolved — CV at minimum")
    for path in resolved:
        # A rendered docx older than its markdown/txt source is a stale letter.
        for src_suffix in (".md", ".txt"):
            src = path.with_suffix(src_suffix)
            if src.exists() and src.stat().st_mtime > path.stat().st_mtime:
                problems.append(f"attachment stale: {path.name} older than {src.name}"
                                f" — run docgen.py")

    top_dirs = {p.relative_to(ROOT).parts[0] for p in resolved if ROOT in p.parents}
    if "cv" not in top_dirs:
        problems.append("no CV attached (expected something from cv/)")
    if any((ROOT / "certs").glob("*")) and "certs" not in top_dirs:
        problems.append("certs/ has files but none are attached")

    return problems


# ---------------------------------------------------------------- sending

def build_message(cfg: dict, entry: dict, body: str) -> EmailMessage:
    msg = EmailMessage()
    subject = build_subject(cfg, entry)
    msg["Subject"] = subject
    msg["From"] = f"{cfg['sender_name']} <{cfg['gmail_user']}>"
    msg["To"] = entry["to"]
    if entry.get("cc"):
        msg["Cc"] = entry["cc"]
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=cfg["gmail_user"].split("@")[-1])
    msg.set_content(body + "\n\n—\n" + cfg.get("signature", cfg["sender_name"]))
    msg.set_type("text/plain")

    for path in resolve_attachments(cfg, entry):
        maintype, _, subtype = MIME.get(path.suffix.lower(), "application/octet-stream").partition("/")
        rel = str(path.relative_to(ROOT)).replace("\\", "/")
        shown = cfg.get("attachment_names", {}).get(rel, path.name)
        msg.add_attachment(path.read_bytes(), maintype=maintype,
                           subtype=subtype, filename=shown)
    return msg


def connect(cfg: dict) -> smtplib.SMTP_SSL:
    password = cfg.get("gmail_app_password")
    if not password:
        sys.exit("no app password: set GMAIL_APP_PASSWORD or config.json:gmail_app_password")
    ctx = ssl.create_default_context()
    smtp = smtplib.SMTP_SSL(cfg.get("smtp_host", "smtp.gmail.com"),
                            int(cfg.get("smtp_port", 465)),
                            context=ctx, timeout=30)
    smtp.login(cfg["gmail_user"], password)
    return smtp


def main() -> int:
    ap = argparse.ArgumentParser(description="Send approved job applications.")
    ap.add_argument("--live", action="store_true", help="actually send (default is dry run)")
    ap.add_argument("--list", action="store_true", help="show queue state and exit")
    ap.add_argument("--test-auth", action="store_true", help="log in and quit, send nothing")
    ap.add_argument("--approve", metavar="IDS", help="comma-separated ids to approve, or 'all'")
    args = ap.parse_args()

    cfg = load_config()
    CFG.update(cfg)
    queue = load_queue()

    if args.test_auth:
        try:
            smtp = connect(cfg)
        except smtplib.SMTPAuthenticationError:
            print(f"AUTH FAILED for {cfg['gmail_user']} — code rejected")
            return 1
        except Exception as exc:  # noqa: BLE001
            print(f"CONNECT FAILED: {exc}")
            return 1
        smtp.quit()
        print(f"AUTH OK  {cfg['gmail_user']}  (nothing sent)")
        return 0

    if args.approve:
        want = {i.strip() for i in args.approve.split(",") if i.strip()}
        hit = 0
        for entry in queue:
            if "all" in want or entry.get("id") in want:
                entry["approved"] = True
                hit += 1
        save_queue(queue)
        print(f"approved {hit} entr{'y' if hit == 1 else 'ies'}")
        return 0

    if args.list:
        done, today = sent_ids_today()
        print(f"{'id':<14} {'sent':<6} {'ok':<4} {'to':<32} company")
        print("-" * 88)
        for e in queue:
            state = "yes" if e["id"] in done else "-"
            flag = "ok" if e.get("approved") else "no"
            print(f"{e.get('id',''):<14} {state:<6} {flag:<4} {e.get('to',''):<32} {e.get('company','')}")
        print(f"\nsent today: {today}/{cfg['daily_cap']}")
        return 0

    done, sent_today = sent_ids_today()
    cap = int(cfg["daily_cap"])
    remaining = max(0, cap - sent_today)
    live = args.live and cfg.get("dry_run", True) is not True

    if not args.live:
        print("[dry run] nothing will be sent. add --live to send.\n")

    batch = [e for e in queue if e["id"] not in done]
    if not batch:
        print("nothing pending")
        return 0

    smtp: smtplib.SMTP_SSL | None = None
    sent_count = 0
    for entry in batch:
        problems = validate(entry, queue)
        label = f"{entry.get('id','?')}  {entry.get('company','?')} — {entry.get('role','?')}"
        if problems:
            print(f"SKIP  {label}")
            for p in problems:
                print(f"        - {p}")
            continue

        if not live:
            print(f"READY {label}  -> {entry['to']}")
            continue

        if sent_count >= remaining:
            print(f"HOLD  {label}  (daily cap {cap} reached)")
            break

        try:
            if smtp is None:
                smtp = connect(cfg)
            body = read_body(entry)
            msg = build_message(cfg, entry, body)
            smtp.send_message(msg)
            log_sent(entry, msg["Message-ID"])
            sent_count += 1
            print(f"SENT  {label}  -> {entry['to']}")
        except smtplib.SMTPAuthenticationError:
            sys.exit("auth failed — app password rejected. regenerate it at myaccount.google.com/apppasswords")
        except (smtplib.SMTPServerDisconnected, smtplib.SMTPConnectError):
            smtp = None
            try:
                smtp = connect(cfg)
                msg = build_message(cfg, entry, read_body(entry))
                smtp.send_message(msg)
                log_sent(entry, msg["Message-ID"])
                sent_count += 1
                print(f"SENT  {label}  (after reconnect)")
            except Exception as exc:  # noqa: BLE001 - surface, keep going
                print(f"FAIL  {label}  {exc}")
        except Exception as exc:  # noqa: BLE001
            print(f"FAIL  {label}  {exc}")

        time.sleep(float(cfg.get("delay_seconds", 8)))

    if smtp is not None:
        try:
            smtp.quit()
        except Exception:  # noqa: BLE001
            pass

    print(f"\n{'sent' if live else 'ready'}: {sent_count if live else 'see above'}"
          f"   remaining today: {max(0, remaining - sent_count)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
