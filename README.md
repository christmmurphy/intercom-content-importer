# Intercom Article Importer

Imports a folder of documents into your Intercom Help Center as published articles. Subfolders become collections, zip archives are unpacked automatically, and the script picks up where it left off if anything goes wrong.

---

## What it does

- Walks through your folder and all its subfolders
- Converts each document to HTML and creates it as a published article in Intercom
- Recreates the folder structure as Help Center **collections** (i.e. folders in Intercom)
- Extracts `.zip` files and processes their contents too
- Saves progress after each article — if the run is interrupted, just run it again and it resumes automatically

**Supported file types:** `.pdf`, `.docx`, `.doc`, `.xlsx`, `.xls`, `.zip`

---

## Requirements

- macOS (the `.doc` converter uses a built-in macOS tool called `textutil`)
- Python 3.9 or later

To check if Python is installed, open Terminal and run:

```
python3 --version
```

If you see something like `Python 3.11.4` you're good. If not, download it from [python.org](https://www.python.org/downloads/).

---

## Installation (one time only)

Open **Terminal**, navigate to this folder, and run:

```
pip3 install pdfplumber requests openpyxl python-docx
```

This installs the libraries the script needs to read different file types.

---

## Setup (one time only)

Before you can import anything, the script needs your Intercom API token so it can connect to your workspace.

Run:

```
python3 import_articles.py --setup
```

The setup wizard will ask you two things:

1. **Your API token** — you can create one in Intercom:
   - Go to **Settings → Integrations → Developer Hub**
   - Create a new app (or use an existing one)
   - Copy the **Access Token** from the Authentication tab

2. **Which admin to use** — the script will look up all the admins in your workspace and let you pick yourself from a list.

Your token and admin ID are saved to a file called `config.json` in this folder. You won't need to do this again unless you change workspaces or rotate your token.

---

## How to run

1. Put your documents (PDFs, Word files, spreadsheets, etc.) into this folder, organised into subfolders however you'd like them to appear in Intercom.

2. Open Terminal, navigate to this folder, and run:

```
python3 import_articles.py .
```

The `.` means "use the current folder". You can also point it at a different folder:

```
python3 import_articles.py /path/to/my/documents
```

### What you'll see

The script prints a line for each file it processes:

```
11:32:59  INFO      Creating collection: 'Getting Started' (parent=root)
11:32:59  INFO      Converting introduction.pdf
11:32:59  INFO      Creating article: 'introduction' (collection=12345)
11:32:59  INFO      Done. success=12  failed=0  retried=0  already-done=0
```

When it finishes, it prints a summary showing how many articles were created, how many failed, and how many were skipped because they were already imported.

---

## Folder structure → Intercom structure

The folder layout is mirrored in Intercom:

```
my-docs/
  overview.pdf              → Article at the top level
  getting-started/
    introduction.pdf        → Article inside "Getting Started" collection
    quick-start.pdf         → Article inside "Getting Started" collection
  advanced/
    api-reference.pdf       → Article inside "Advanced" collection
  archive.zip
    └── legal/
        └── terms.docx      → Article inside "archive → legal" collection
```

---

## Resuming after a failure

If the import is interrupted (network error, you close the terminal, etc.), just run the same command again:

```
python3 import_articles.py .
```

The script reads `.intercom_import_progress.json` (saved automatically in your documents folder) and skips everything that was already successfully imported. Collections that were already created in Intercom are reused — no duplicates.

To start completely fresh and re-import everything:

```
python3 import_articles.py . --reset
```

---

## Useful options

| Option | What it does |
|---|---|
| `--setup` | Re-run the setup wizard (e.g. to update your token) |
| `--reset` | Clear saved progress and re-import everything from scratch |
| `--dry-run` | Simulate the import without making any changes in Intercom |
| `--debug` | Print extra detail useful for troubleshooting |

Example — check what would be imported without actually doing it:

```
python3 import_articles.py . --dry-run
```

---

## Config file

After setup, a `config.json` file is created in this folder:

```json
{
  "token": "your-api-token",
  "author_id": "273930"
}
```

You can edit this file directly if you ever need to change the token or author. You can also optionally add a `collection_id` to nest all imported articles under an existing Intercom collection:

```json
{
  "token": "your-api-token",
  "author_id": "273930",
  "collection_id": "98765"
}
```

---

## Troubleshooting

**"No API token found"** — Run `python3 import_articles.py --setup` to configure your token.

**"Could not fetch admins"** — Your token may be incorrect or expired. Run `--setup` again with a fresh token.

**Articles are imported but have no text** — The PDF may be image-only (scanned). The script can only extract selectable text from PDFs, not text in images.

**"textutil" error on a `.doc` file** — This only works on macOS. If you're on another operating system, convert the `.doc` files to `.docx` first using Microsoft Word.

**The script stops partway through** — Just run it again. It will resume from where it left off.
