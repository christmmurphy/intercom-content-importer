#!/usr/bin/env python3
"""
Intercom Article Importer

Walks the directory tree from the current folder, converts supported files to
HTML, recreates the folder structure as Intercom Help Center collections, and
creates a published Article for each file. Zip archives are extracted and
iterated. Failed requests are retried automatically.

Progress is saved to .intercom_import_progress.json in the scanned directory
after every successful article and collection. Re-running the script resumes
from where it left off: already-created collections are reused (no duplicates)
and completed files are skipped.  Pass --reset to clear saved progress and
start fresh.

Supported file types:
  .pdf   – extracted via pdfplumber
  .docx  – extracted via python-docx
  .doc   – converted via macOS textutil (macOS only)
  .xlsx  – rendered as HTML tables via openpyxl
  .xls   – rendered as HTML tables via openpyxl (via xlrd if needed)
  .zip   – extracted to a temp dir and iterated recursively

Required environment variables:
  INTERCOM_ACCESS_TOKEN  – your Intercom API bearer token
  INTERCOM_AUTHOR_ID     – numeric admin ID to attribute articles to

Optional:
  INTERCOM_COLLECTION_ID – existing top-level collection ID to nest everything
                           under (leave unset to create at root)
  DRY_RUN=1              – print what would happen without calling the API
"""

import os
import sys
import time
import html
import json
import shutil
import logging
import argparse
import textwrap
import tempfile
import zipfile
import subprocess
from pathlib import Path
from typing import Optional, List, Dict

import requests
import pdfplumber
import openpyxl
import docx  # python-docx

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

BASE_URL = "https://api.intercom.io"
INTERCOM_VERSION = "2.11"
MAX_RETRIES = 3
RETRY_BACKOFF = 2.0  # seconds; doubled on each retry
REQUEST_TIMEOUT = 30

SUPPORTED_EXTENSIONS = {".pdf", ".doc", ".docx", ".xlsx", ".xls"}
PROGRESS_FILENAME = ".intercom_import_progress.json"
CONFIG_FILENAME = "config.json"

# Intercom Help Center supports at most 2 levels of collection nesting
# (a top-level Collection containing a Section). Folders deeper than this
# will have their articles placed in the deepest collection we were able
# to create, rather than failing.
MAX_COLLECTION_DEPTH = 2

# Location of config.json — same directory as this script
SCRIPT_DIR = Path(__file__).parent

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Progress tracker  (resume support)
# ---------------------------------------------------------------------------

class ProgressTracker:
    """
    Persists import state to a JSON file so interrupted runs can resume.

    State schema:
      {
        "collections": { "<folder-key>": "<intercom-collection-id>", ... },
        "completed":   [ "<relative-file-path>", ... ]
      }

    The folder key is the slash-joined path of folder names from the scan
    root downward (e.g. "docs/legal"), making it stable across runs even
    when zip extraction lands in different temp dirs.
    """

    def __init__(self, state_path: Path, dry_run: bool = False):
        self.state_path = state_path
        self.dry_run = dry_run
        self._collections: Dict[str, str] = {}   # folder_key → collection_id
        self._completed: set = set()             # relative file keys

    def load(self) -> None:
        if not self.state_path.exists():
            return
        try:
            data = json.loads(self.state_path.read_text())
            self._collections = data.get("collections", {})
            self._completed = set(data.get("completed", []))
            log.info(
                "Resuming: %d collection(s) and %d file(s) already done",
                len(self._collections), len(self._completed),
            )
        except Exception as exc:
            log.warning("Could not read progress file (%s) – starting fresh", exc)

    def _save(self) -> None:
        if self.dry_run:
            return
        data = {
            "collections": self._collections,
            "completed": sorted(self._completed),
        }
        self.state_path.write_text(json.dumps(data, indent=2))

    def reset(self) -> None:
        self._collections = {}
        self._completed = set()
        if self.state_path.exists():
            self.state_path.unlink()
            log.info("Progress file removed – starting fresh")

    # -- collections --

    def get_collection_id(self, folder_key: str) -> Optional[str]:
        return self._collections.get(folder_key)

    def set_collection_id(self, folder_key: str, collection_id: str) -> None:
        self._collections[folder_key] = collection_id
        self._save()

    # -- files --

    def is_done(self, file_key: str) -> bool:
        return file_key in self._completed

    def mark_done(self, file_key: str) -> None:
        self._completed.add(file_key)
        self._save()


# ---------------------------------------------------------------------------
# Intercom client
# ---------------------------------------------------------------------------

class IntercomClient:
    def __init__(self, token: str, dry_run: bool = False):
        self.dry_run = dry_run
        self.session = requests.Session()
        self.session.headers.update({
            "Authorization": f"Bearer {token}",
            "Accept": "application/json",
            "Content-Type": "application/json",
            "Intercom-Version": INTERCOM_VERSION,
        })
        self.stats = {"success": 0, "failed": 0, "retried": 0, "skipped": 0}

    def _request(self, method: str, path: str, **kwargs) -> requests.Response:
        url = f"{BASE_URL}{path}"
        last_exc = None

        for attempt in range(1, MAX_RETRIES + 1):
            try:
                resp = self.session.request(method, url, timeout=REQUEST_TIMEOUT, **kwargs)

                if resp.status_code == 429:
                    retry_after = float(resp.headers.get("Retry-After", 60))
                    log.warning(
                        "Rate limited (429). Waiting %.0fs before retry %d/%d",
                        retry_after, attempt, MAX_RETRIES,
                    )
                    time.sleep(retry_after)
                    self.stats["retried"] += 1
                    continue

                if resp.status_code >= 500:
                    wait = RETRY_BACKOFF * (2 ** (attempt - 1))
                    log.warning(
                        "Server error %d on %s %s. Waiting %.1fs (attempt %d/%d)",
                        resp.status_code, method, path, wait, attempt, MAX_RETRIES,
                    )
                    if attempt < MAX_RETRIES:
                        self.stats["retried"] += 1
                        time.sleep(wait)
                        continue

                return resp

            except requests.RequestException as exc:
                last_exc = exc
                wait = RETRY_BACKOFF * (2 ** (attempt - 1))
                log.warning(
                    "Request error on attempt %d/%d: %s. Waiting %.1fs",
                    attempt, MAX_RETRIES, exc, wait,
                )
                if attempt < MAX_RETRIES:
                    self.stats["retried"] += 1
                    time.sleep(wait)

        raise RuntimeError(
            f"All {MAX_RETRIES} attempts failed for {method} {path}"
        ) from last_exc

    def post(self, path: str, payload: dict):
        if self.dry_run:
            log.info("[DRY RUN] POST %s  payload keys: %s", path, list(payload.keys()))
            return {"id": f"dry_run_{path.split('/')[-1]}", "_dry_run": True}
        resp = self._request("POST", path, json=payload)
        log.debug("POST %s → %d", path, resp.status_code)
        if resp.ok:
            self.stats["success"] += 1
            return resp.json()
        else:
            self.stats["failed"] += 1
            log.error("POST %s failed – HTTP %d: %s", path, resp.status_code, resp.text[:300])
            return None

    def get(self, path: str):
        resp = self._request("GET", path)
        if resp.ok:
            return resp.json()
        log.error("GET %s failed – HTTP %d: %s", path, resp.status_code, resp.text[:300])
        return None


# ---------------------------------------------------------------------------
# File → HTML converters
# ---------------------------------------------------------------------------

def _text_blocks_to_html(text: str, source_name: str) -> str:
    """Convert plain text with paragraph breaks into simple HTML."""
    if not text or not text.strip():
        return f"<p>[No text content extracted from {html.escape(source_name)}]</p>"
    blocks = [b.strip() for b in text.split("\n\n") if b.strip()]
    parts = []
    for block in blocks:
        escaped = html.escape(block).replace("\n", "<br>\n")
        parts.append(f"<p>{escaped}</p>")
    return "\n".join(parts)


def pdf_to_html(path: Path) -> str:
    paragraphs = []
    try:
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                text = page.extract_text(x_tolerance=2, y_tolerance=2)
                if text:
                    paragraphs.append(text)
    except Exception as exc:
        log.warning("Could not extract text from %s: %s", path.name, exc)
    return _text_blocks_to_html("\n\n".join(paragraphs), path.name)


def docx_to_html(path: Path) -> str:
    parts = []
    try:
        document = docx.Document(str(path))
        for para in document.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            style = para.style.name if para.style else ""
            escaped = html.escape(text)
            if style.startswith("Heading 1"):
                parts.append(f"<h1>{escaped}</h1>")
            elif style.startswith("Heading 2"):
                parts.append(f"<h2>{escaped}</h2>")
            elif style.startswith("Heading 3"):
                parts.append(f"<h3>{escaped}</h3>")
            else:
                parts.append(f"<p>{escaped}</p>")
        # Also extract tables
        for table in document.tables:
            parts.append("<table>")
            for row in table.rows:
                parts.append("<tr>")
                for cell in row.cells:
                    cell_text = html.escape(cell.text.strip())
                    parts.append(f"<td>{cell_text}</td>")
                parts.append("</tr>")
            parts.append("</table>")
    except Exception as exc:
        log.warning("Could not extract text from %s: %s", path.name, exc)
    if not parts:
        return f"<p>[No text content extracted from {html.escape(path.name)}]</p>"
    return "\n".join(parts)


def doc_to_html(path: Path) -> str:
    """Convert legacy .doc via macOS textutil."""
    try:
        result = subprocess.run(
            ["textutil", "-convert", "txt", "-stdout", str(path)],
            capture_output=True, text=True, timeout=30,
        )
        if result.returncode == 0 and result.stdout.strip():
            return _text_blocks_to_html(result.stdout, path.name)
        log.warning("textutil failed for %s: %s", path.name, result.stderr.strip())
    except (FileNotFoundError, subprocess.TimeoutExpired) as exc:
        log.warning("Could not convert %s with textutil: %s", path.name, exc)
    return f"<p>[Could not extract text from {html.escape(path.name)}]</p>"


def xlsx_to_html(path: Path) -> str:
    parts = []
    try:
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            parts.append(f"<h2>{html.escape(sheet_name)}</h2>")
            parts.append("<table>")
            has_rows = False
            for row in ws.iter_rows():
                cells = [c.value for c in row]
                # Skip entirely empty rows
                if all(v is None for v in cells):
                    continue
                has_rows = True
                parts.append("<tr>")
                for val in cells:
                    cell_text = html.escape(str(val)) if val is not None else ""
                    parts.append(f"<td>{cell_text}</td>")
                parts.append("</tr>")
            parts.append("</table>")
            if not has_rows:
                parts.append("<p>[Empty sheet]</p>")
        wb.close()
    except Exception as exc:
        log.warning("Could not read %s: %s", path.name, exc)
    if not parts:
        return f"<p>[No content extracted from {html.escape(path.name)}]</p>"
    return "\n".join(parts)


def file_to_html(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".pdf":
        return pdf_to_html(path)
    if ext == ".docx":
        return docx_to_html(path)
    if ext == ".doc":
        return doc_to_html(path)
    if ext in (".xlsx", ".xls"):
        return xlsx_to_html(path)
    return f"<p>[Unsupported file type: {html.escape(path.name)}]</p>"


# ---------------------------------------------------------------------------
# Zip extraction
# ---------------------------------------------------------------------------

def extract_zip(zip_path: Path, dest_dir: Path) -> None:
    """Extract a zip archive, skipping macOS metadata entries."""
    with zipfile.ZipFile(zip_path) as zf:
        for member in zf.infolist():
            # Skip macOS __MACOSX metadata and hidden files
            parts = Path(member.filename).parts
            if any(p.startswith("__MACOSX") or p.startswith(".") for p in parts):
                continue
            zf.extract(member, dest_dir)


# ---------------------------------------------------------------------------
# Directory tree builder
# ---------------------------------------------------------------------------

def collect_file_tree(root: Path, _temp_dirs: Optional[List[Path]] = None) -> dict:
    """
    Walk the directory tree and return a nested dict:
      { "files": [Path, ...], "children": { subdir_name: <node> } }

    Zip files are extracted to a temp directory and treated as a child node
    named after the zip (without extension). Temp dirs are appended to
    _temp_dirs so the caller can clean them up.
    """
    if _temp_dirs is None:
        _temp_dirs = []

    def walk(path: Path) -> dict:
        node = {"files": [], "children": {}}
        for entry in sorted(path.iterdir()):
            if entry.name.startswith("."):
                continue
            if entry.is_file():
                ext = entry.suffix.lower()
                if ext in SUPPORTED_EXTENSIONS:
                    node["files"].append(entry)
                elif ext == ".zip":
                    tmp = Path(tempfile.mkdtemp(prefix="intercom_zip_"))
                    _temp_dirs.append(tmp)
                    log.info("Extracting zip: %s → %s", entry.name, tmp)
                    try:
                        extract_zip(entry, tmp)
                        node["children"][entry.stem] = walk(tmp)
                    except Exception as exc:
                        log.warning("Failed to extract %s: %s", entry.name, exc)
            elif entry.is_dir():
                node["children"][entry.name] = walk(entry)
        return node

    return walk(root), _temp_dirs


def count_files(node: dict) -> int:
    return len(node["files"]) + sum(count_files(c) for c in node["children"].values())


# ---------------------------------------------------------------------------
# Intercom collection + article helpers
# ---------------------------------------------------------------------------

def get_or_create_collection(
    client: IntercomClient,
    tracker: ProgressTracker,
    folder_key: str,
    name: str,
    parent_id: Optional[str] = None,
) -> Optional[str]:
    """Return an existing collection ID from the tracker, or create a new one."""
    existing = tracker.get_collection_id(folder_key)
    if existing:
        log.info("Reusing collection: %r → %s", name, existing)
        return existing

    payload = {
        "name": name,
        "translated_content": {
            "type": "group_translated_content",
            "en": {"type": "group_content", "name": name},
        },
    }
    if parent_id:
        payload["parent_id"] = int(parent_id) if parent_id.isdigit() else parent_id

    log.info("Creating collection: %r (parent=%s)", name, parent_id or "root")
    result = client.post("/help_center/collections", payload)

    if result and not result.get("_dry_run"):
        cid = str(result["id"])
        tracker.set_collection_id(folder_key, cid)
        return cid
    if result and result.get("_dry_run"):
        cid = result["id"]
        tracker.set_collection_id(folder_key, cid)
        return cid
    return None


def create_article(
    client: IntercomClient,
    tracker: ProgressTracker,
    file_key: str,
    title: str,
    body_html: str,
    author_id: int,
    parent_id: Optional[str] = None,
) -> Optional[str]:
    payload = {
        "title": title,
        "body": body_html,
        "author_id": author_id,
        "state": "published",
    }
    if parent_id:
        payload["parent_id"] = int(parent_id) if parent_id.isdigit() else parent_id
        payload["parent_type"] = "collection"

    log.info("Creating article: %r (collection=%s)", title, parent_id or "none")
    result = client.post("/articles", payload)
    if result:
        tracker.mark_done(file_key)
        return str(result.get("id", ""))
    return None


# ---------------------------------------------------------------------------
# Recursive import
# ---------------------------------------------------------------------------

def import_tree(
    client: IntercomClient,
    tracker: ProgressTracker,
    node: dict,
    author_id: int,
    parent_collection_id: Optional[str],
    folder_name: Optional[str],
    folder_key: str = "",
    depth: int = 0,
    collection_depth: int = 0,
) -> None:
    """
    Recursively import a directory node.

    collection_depth tracks how many Intercom collections deep we are. When
    it reaches MAX_COLLECTION_DEPTH we stop creating sub-collections and
    place all remaining files (and files from deeper folders) into the
    deepest collection we successfully created.
    """
    indent = "  " * depth

    collection_id = parent_collection_id
    at_max_depth = collection_depth >= MAX_COLLECTION_DEPTH

    if folder_name is not None:
        if at_max_depth:
            # Intercom won't allow nesting any deeper — reuse the parent
            # collection and warn once so the user knows what happened.
            log.warning(
                "%sFolder %r exceeds Intercom's max nesting depth (%d). "
                "Its files will be placed in the parent collection instead.",
                indent, folder_name, MAX_COLLECTION_DEPTH,
            )
            # collection_id stays as parent_collection_id; don't increment depth
        else:
            collection_id = get_or_create_collection(
                client, tracker, folder_key, folder_name, parent_collection_id
            )
            if collection_id is None:
                log.error(
                    "%sFailed to create collection %r – skipping subtree",
                    indent, folder_name,
                )
                client.stats["skipped"] += count_files(node)
                return
            collection_depth += 1

    for file_path in node["files"]:
        file_key = f"{folder_key}/{file_path.name}" if folder_key else file_path.name

        if tracker.is_done(file_key):
            log.info("%sSkipping (already imported): %s", indent, file_path.name)
            client.stats["skipped"] += 1
            continue

        title = file_path.stem.replace("_", " ").replace("-", " ")
        log.info("%sConverting %s", indent, file_path.name)
        body_html = file_to_html(file_path)
        article_id = create_article(
            client, tracker, file_key, title, body_html, author_id, collection_id
        )
        if article_id is None:
            client.stats["failed"] += 1

    for child_name, child_node in node["children"].items():
        child_key = f"{folder_key}/{child_name}" if folder_key else child_name
        import_tree(
            client, tracker, child_node, author_id,
            collection_id, child_name, child_key,
            depth + 1, collection_depth,
        )


# ---------------------------------------------------------------------------
# Config file + interactive setup
# ---------------------------------------------------------------------------

def load_config() -> dict:
    """Load config.json from the script directory. Returns {} if not found."""
    config_path = SCRIPT_DIR / CONFIG_FILENAME
    if config_path.exists():
        try:
            return json.loads(config_path.read_text())
        except Exception as exc:
            log.warning("Could not read %s: %s", config_path, exc)
    return {}


def save_config(config: dict) -> None:
    config_path = SCRIPT_DIR / CONFIG_FILENAME
    config_path.write_text(json.dumps(config, indent=2))
    log.info("Config saved to %s", config_path)


def _hr(char: str = "─", width: int = 60) -> str:
    return char * width


def _ping_token(token: str) -> tuple:
    """
    Validate the token by calling /me.
    Returns (ok: bool, workspace_name: str | None, error_hint: str | None).
    """
    try:
        resp = requests.get(
            f"{BASE_URL}/me",
            headers={
                "Authorization": f"Bearer {token}",
                "Accept": "application/json",
                "Intercom-Version": INTERCOM_VERSION,
            },
            timeout=REQUEST_TIMEOUT,
        )
        if resp.status_code == 200:
            data = resp.json()
            app = data.get("app", {})
            workspace = app.get("name") or app.get("id_code") or "your workspace"
            return True, workspace, None
        if resp.status_code == 401:
            return False, None, "Token was rejected (401 Unauthorized). Double-check you copied it in full."
        if resp.status_code == 403:
            return False, None, "Token is valid but lacks permissions (403 Forbidden). See the permissions list above."
        return False, None, f"Unexpected response: HTTP {resp.status_code}."
    except requests.RequestException as exc:
        return False, None, f"Network error: {exc}"


def _fetch_admins(token: str) -> Optional[list]:
    """Return list of admin dicts, or None on error."""
    try:
        resp = requests.get(
            f"{BASE_URL}/admins",
            headers={
                "Authorization": f"Bearer {token}",
                "Accept": "application/json",
                "Intercom-Version": INTERCOM_VERSION,
            },
            timeout=REQUEST_TIMEOUT,
        )
        if resp.ok:
            return resp.json().get("admins", [])
        print(f"\n  Could not fetch admins (HTTP {resp.status_code}).")
        return None
    except requests.RequestException as exc:
        print(f"\n  Network error while fetching admins: {exc}")
        return None


def _pick_admin(admins: list) -> Optional[str]:
    """Present admin list and return the chosen admin's ID."""
    if not admins:
        print("  No admins found in this workspace.")
        return None

    if len(admins) == 1:
        a = admins[0]
        print(f"  Only one admin found: {a['name']} ({a['email']})")
        print(f"  Automatically selected — ID {a['id']}")
        return str(a["id"])

    print()
    print("  Admins in your workspace:")
    print()
    for i, a in enumerate(admins, 1):
        print(f"    [{i}]  {a['name']}  ({a['email']})")
    print()
    while True:
        choice = input("  Enter the number next to your name: ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(admins):
            a = admins[int(choice) - 1]
            print(f"\n  ✓ Author set to: {a['name']} ({a['email']})")
            return str(a["id"])
        print(f"  Please enter a number between 1 and {len(admins)}.")


def run_setup() -> dict:
    """
    Interactive first-run wizard. Explains required permissions, asks for the
    token, validates it, looks up admins, and saves config.json.
    """
    print()
    print(_hr("═"))
    print("  Intercom Article Importer — Setup")
    print(_hr("═"))
    print()
    print("  You only need to do this once. Your settings will be saved")
    print(f"  to '{CONFIG_FILENAME}' in this folder.")

    # ------------------------------------------------------------------
    # Step 1 — explain permissions and how to create a token
    # ------------------------------------------------------------------
    print()
    print(_hr())
    print("  STEP 1 OF 2 — Create an API Token")
    print(_hr())
    print()
    print("  Your token must have the following permissions enabled:")
    print()
    print("    • Read and Write access to Articles")
    print("    • Read and Write access to Help Center Collections")
    print("    • Read access to Admins")
    print()
    print("  How to create a token:")
    print()
    print("  1. Go to:  https://app.intercom.com/a/apps/_/settings/integrations/developer-hub")
    print("  2. Click 'New app' (or open an existing one you've made for this)")
    print("  3. Give it any name, e.g. 'Article Importer'")
    print("  4. Go to the 'Authentication' tab")
    print("  5. Under 'Access token', click 'Generate a token'")
    print("  6. Make sure these permission boxes are checked:")
    print("       ☑  Articles — Read, Write")
    print("       ☑  Help Center — Read, Write")
    print("       ☑  Admins — Read")
    print("  7. Copy the token and paste it below")
    print()
    print("  Official Intercom guide:")
    print("  https://developers.intercom.com/docs/build-an-integration/getting-started/")
    print("  authentication/access-tokens/")
    print()

    # Ask for token, validate immediately
    token = ""
    workspace_name = None
    while True:
        token = input("  Paste your API token here and press Enter: ").strip()
        if not token:
            print("  Token cannot be empty — please try again.")
            continue

        print()
        print("  Checking token…")
        ok, workspace_name, error = _ping_token(token)
        if ok:
            print(f"  ✓ Token accepted — connected to workspace: {workspace_name}")
            break
        else:
            print(f"  ✗ {error}")
            print()
            retry = input("  Try a different token? [Y/n]: ").strip().lower()
            if retry in ("n", "no"):
                print("  Exiting setup. Re-run with --setup when you have a valid token.")
                sys.exit(0)
            print()

    # ------------------------------------------------------------------
    # Step 2 — pick which admin should be the article author
    # ------------------------------------------------------------------
    print()
    print(_hr())
    print("  STEP 2 OF 2 — Choose the Article Author")
    print(_hr())
    print()
    print("  Articles in Intercom must be attributed to an admin.")
    print("  Fetching the list of admins from your workspace…")

    admins = _fetch_admins(token)
    author_id = None

    if admins is not None:
        author_id = _pick_admin(admins)

    if not author_id:
        print()
        print("  Could not fetch admins automatically.")
        print("  You can find your admin ID in Intercom under:")
        print("  Settings → Teammates → click your name → check the URL")
        print()
        author_id = input("  Enter your numeric admin ID manually: ").strip()

    # ------------------------------------------------------------------
    # Save and confirm
    # ------------------------------------------------------------------
    config = {"token": token, "author_id": author_id}
    save_config(config)

    print()
    print(_hr("═"))
    print("  Setup complete!")
    print()
    print("  Workspace : " + (workspace_name or "unknown"))
    print("  Author ID : " + str(author_id))
    print(f"  Config    : {SCRIPT_DIR / CONFIG_FILENAME}")
    print()
    print("  You can now run the importer:")
    print("    python3 import_articles.py .")
    print(_hr("═"))
    print()
    return config


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Import documents as Intercom Help Center articles.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=textwrap.dedent("""\
            Supported file types: .pdf, .docx, .doc, .xlsx, .xls, .zip

            Environment variables:
              INTERCOM_ACCESS_TOKEN   (required) Bearer token
              INTERCOM_AUTHOR_ID      (required) Admin ID to attribute articles to
              INTERCOM_COLLECTION_ID  (optional) Root collection to nest everything under
              DRY_RUN=1               (optional) Simulate without API calls
        """),
    )
    parser.add_argument(
        "directory",
        nargs="?",
        default=".",
        help="Root directory to scan (default: current directory)",
    )
    parser.add_argument("--dry-run", action="store_true", help="Simulate without API calls")
    parser.add_argument("--reset", action="store_true", help="Clear saved progress and start fresh")
    parser.add_argument("--setup", action="store_true", help="Re-run the setup wizard")
    parser.add_argument("--debug", action="store_true", help="Verbose logging")
    args = parser.parse_args()

    if args.debug:
        log.setLevel(logging.DEBUG)

    dry_run = args.dry_run or os.environ.get("DRY_RUN", "").lower() in ("1", "true", "yes")

    # Load credentials: config.json → env vars → interactive setup wizard
    cfg = load_config()

    if args.setup or (not dry_run and not cfg.get("token") and not os.environ.get("INTERCOM_ACCESS_TOKEN")):
        cfg = run_setup()

    token = (
        os.environ.get("INTERCOM_ACCESS_TOKEN")   # env var takes priority
        or cfg.get("token")
        or ("dry_run_token" if dry_run else None)
    )
    if not token:
        log.error("No API token found. Run with --setup to configure, or set INTERCOM_ACCESS_TOKEN.")
        sys.exit(1)

    author_id_str = (
        os.environ.get("INTERCOM_AUTHOR_ID")
        or str(cfg.get("author_id", ""))
    )
    if not author_id_str and not dry_run:
        log.error("No author ID found. Run with --setup to configure, or set INTERCOM_AUTHOR_ID.")
        sys.exit(1)
    try:
        author_id = int(author_id_str) if author_id_str else 0
    except ValueError:
        log.error("Author ID must be numeric, got: %r", author_id_str)
        sys.exit(1)

    root_collection_id = os.environ.get("INTERCOM_COLLECTION_ID") or cfg.get("collection_id")

    root_dir = Path(args.directory).resolve()
    if not root_dir.is_dir():
        log.error("Not a directory: %s", root_dir)
        sys.exit(1)

    # Progress tracker
    progress_path = root_dir / PROGRESS_FILENAME
    tracker = ProgressTracker(progress_path, dry_run=dry_run)
    if args.reset:
        tracker.reset()
    else:
        tracker.load()

    log.info("Scanning %s", root_dir)
    tree, temp_dirs = collect_file_tree(root_dir)

    total = count_files(tree)
    log.info(
        "Found %d file(s) across all folders  (supported: %s)",
        total, ", ".join(sorted(SUPPORTED_EXTENSIONS)),
    )

    if total == 0:
        log.warning("No supported files found under %s – nothing to import.", root_dir)
        sys.exit(0)

    client = IntercomClient(token, dry_run=dry_run)

    try:
        import_tree(
            client=client,
            tracker=tracker,
            node=tree,
            author_id=author_id,
            parent_collection_id=root_collection_id,
            folder_name=None,
        )
    finally:
        for tmp in temp_dirs:
            shutil.rmtree(tmp, ignore_errors=True)

    resumed = client.stats["skipped"]
    log.info(
        "Done. success=%d  failed=%d  retried=%d  already-done=%d",
        client.stats["success"],
        client.stats["failed"],
        client.stats["retried"],
        resumed,
    )
    if client.stats["failed"]:
        log.warning("Some articles failed. Re-run the script to retry them.")
        sys.exit(1)


if __name__ == "__main__":
    main()
