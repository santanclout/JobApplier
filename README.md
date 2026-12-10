# jobapp

Approved-only application sender. CVs and letters render to DOCX.

## Layout

```
cv/master.md            source CV (markdown)
cv/master.docx          rendered, attached to applications
cv/variants/*.md        per-role tailored CVs
letters/<id>-<co>.txt   letter text (also the email body)
letters/<id>-<co>.docx  rendered, attached
queue.json              one row per application
send.py                 validator + sender
docgen.py               markdown/txt -> docx
config.json             identity and limits
sent.log.jsonl          append-only send history
```

## One-time setup

1. `copy config.example.json config.json`, fill the `FILL_` fields.
2. Google account → Security → 2-Step Verification → App passwords → generate for "Mail".
3. Keep the password out of the JSON:

   ```powershell
   setx GMAIL_APP_PASSWORD "abcdefghijklmnop"
   ```

   New shell required after `setx`.

## Rendering

```powershell
python docgen.py --all              # every cv/*.md and letters/*.txt
python docgen.py cv/master.md       # one file
```

Markdown support for CVs: `#` name, `##` section, `###` role line, `-` bullets,
`**bold**`, `---` rule.

## Sending

```powershell
python send.py --list
python send.py                      # dry run, validates every pending entry
python send.py --approve 2026-001
python send.py --live
```

## What the validator blocks

- not approved / missing id, address, company, role
- malformed recipient address
- company name absent from subject and opening 1200 characters
- a *different* employer named anywhere in the letter
- letter under 120 words
- missing attachment
- attachment older than its source file
