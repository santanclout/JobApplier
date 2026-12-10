# jobapp

Turns a pasted job description into a sent application: tailored CV, tailored
cover letter, certificates, all rendered to DOCX and emailed from Gmail.

Nothing sends without passing validation first, and nothing sends twice.

## What it does

1. `parse_jd.py` pulls the recipient address, company, role and reference out of a posting.
2. You write the CV in markdown and the letter as plain text.
3. `docgen.py` renders both to `.docx`.
4. `send.py` validates every entry, then sends, logs the message id, and refuses repeats.

---

## Requirements

- **Python 3.10 or newer** (`python --version`)
- **pip**
- A **Gmail account with 2-Step Verification enabled** — app passwords do not exist without it
- **Microsoft Word** (for PDF export via its own engine) or LibreOffice
- Git, only if you want to clone rather than download

Windows, macOS and Linux all work. No other dependencies beyond one package.

## Install

```bash
git clone https://github.com/2202nellie/JobApplier.git
cd JobApplier
```

Create an isolated environment so the dependency stays out of your system Python:

```bash
# Windows (PowerShell)
python -m venv .venv
.venv\Scripts\Activate.ps1

# macOS / Linux
python3 -m venv .venv
source .venv/bin/activate
```

Install the DOCX renderer, the PDF converter and the PDF reader:

```bash
pip install python-docx docx2pdf pypdf
```

```bash
# Windows
mkdir cv, letters, certs
copy config.example.json config.json
copy queue.example.json queue.json

# macOS / Linux
mkdir -p cv letters certs
cp config.example.json config.json
cp queue.example.json queue.json
```

## Get a Gmail app password

Your real password will not work here, and should never be typed into a config file.

1. Open <https://myaccount.google.com/security>
2. Confirm **2-Step Verification** is **On**, and turn it on if not
3. Open <https://myaccount.google.com/apppasswords>
   (if that 404s, use the account settings search bar and type `app passwords`)
4. Name it `jobapp` → **Create**
5. Copy the 16-character code. It is shown once.

No "App passwords" entry usually means one of: a work or school Workspace account
where the admin disabled it, Advanced Protection Program enabled, or the second
factor is a security key only. In those cases you need OAuth instead, which this
repository does not implement.

## Store the password

Keep it in the environment, not in `config.json`:

```powershell
# Windows
setx GMAIL_APP_PASSWORD "abcdefghijklmnop"
```

```bash
# macOS / Linux — add to ~/.bashrc or ~/.zshrc to persist
export GMAIL_APP_PASSWORD="abcdefghijklmnop"
```

`setx` only affects **new** shells. Open a fresh terminal before sending.

Then edit `config.json`:

| key | what it is |
|---|---|
| `gmail_user` | the Gmail address you send from |
| `sender_name` | your full name, used in the From line and the subject |
| `signature` | appended to every email body |
| `daily_cap` | hard ceiling of sends per day, counted from the log |
| `delay_seconds` | gap between sends |
| `default_attachments` | patterns attached to every application |

## Write your first documents

Put your CV source at `cv/master.md` — see `samples/cv-sample.md` for the format.

Supported markdown:

```markdown
# Your Name
contact line | city | linkedin.com/in/you

## Section Heading
### Role — Company (2021–2026)
- bullet with **bold** emphasis
```

Put certificates in `certs/` as PDF or DOCX. They attach automatically.

Write each letter as `letters/<id>-<company>.txt`, plain text, blank line between
paragraphs. See `samples/letter-sample.txt`.

Render everything:

```bash
python docgen.py --all
```

Each source produces **two** files: `.docx` and `.pdf`. The PDF is exported through
the installed Word engine, so it carries real fonts and pagination rather than a
screenshot. `--no-pdf` skips the export.

Applications attach the **PDF** versions — recruiters' systems parse them reliably —
while the DOCX stays available for any portal that insists on an editable file.

## Send one application

Add a row to `queue.json`:

```json
[
  {
    "id": "2026-001",
    "company": "Acme Robotics",
    "role": "Senior Backend Engineer",
    "to": "careers@acmerobotics.example",
    "body_file": "letters/2026-001-acme.txt",
    "approved": true
  }
]
```

Check it, then send:

```bash
python send.py          # dry run: validates, sends nothing
python send.py --live   # sends
```

## Commands

```bash
python send.py --list             # queue state and remaining daily allowance
python send.py                    # dry run
python send.py --test-auth        # log in and quit, sends nothing
python send.py --approve 2026-001 # approve by id, or --approve all
python send.py --live             # send approved entries
python docgen.py --all            # render every source to docx + pdf
python docgen.py cv/master.md     # render one file
python docgen.py --no-pdf         # docx only
python parse_jd.py posting.txt    # extract address, company, role, reference
python pdftotext.py cv/original-cv.pdf --out txt/   # read a PDF
```

## What the validator blocks

- entry not approved, or missing id / address / company / role
- malformed recipient address
- company name absent from the subject and the opening 1200 characters
- role absent from the subject and the opening
- **a different employer named anywhere in the letter** — the copy-paste guard
- letter under 120 words
- no CV attached, or `certs/` populated but nothing attached from it
- attachment older than its `.md` / `.txt` source

## Safety properties

- `sent.log.jsonl` is the source of truth; re-running never re-sends an id
- daily cap counted from that log
- authentication failure aborts the run instead of retrying blindly
- a dropped connection retries once on a fresh connection
- dry run is the default; `--live` is required to send

## Troubleshooting

**`auth failed — app password rejected`**
2-Step Verification is off, the account is a Workspace account with app passwords
disabled, or the code was pasted with a typo. Generate a new one.

**`attachment stale`**
The docx is older than its source. Run `python docgen.py --all`.

**`no attachments resolved`**
`cv/master.docx` does not exist yet, or `default_attachments` patterns match nothing.
Run the renderer first.

**Sends stop partway through**
The daily cap was reached. The log counts what already went out; the rest stay pending
for tomorrow.

## Licence

MIT — do what you want with it.
