"""
Seafile Grade Monitor
=====================
Scans a Seafile results library and notifies you when new grades are uploaded.
- First run: records all existing files silently (no spam).
- Subsequent runs: extracts your grades from new/updated PDF, Excel, or CSV
  files and notifies you locally (desktop toast + terminal, or optional webhook).

Requirements:
    pip install -r requirements.txt
"""

import argparse
import csv
import getpass
import hashlib
import json
import logging
import os
import re
import sys
import time
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional

import requests

# ─────────────────────────────────────────────
#  CONFIG — edit here OR use environment vars / .env
#  (Env vars override these defaults so you don't commit your password.)
# ─────────────────────────────────────────────
CONFIG = {
    "seafile_url":    "https://seafile.unistra.fr",
    "username":       "",
    "password":       "",
    "library_name":   "",
    "results_path":   "/",
    "student_number": "",
    "state_file":     "seafile_monitor_state.json",
    "webhook_url":    "",
}
# ─────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger(__name__)


def load_dotenv_file(env_path: Path = Path(".env")) -> None:
    """Minimal zero-dependency .env loader (does not overwrite existing env vars)."""
    if not env_path.is_file():
        return
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


def resolve_config(base_config: Optional[Dict[str, str]] = None) -> Dict[str, str]:
    """Merges CONFIG defaults with SEAFILE_* environment variables."""
    cfg = dict(base_config or CONFIG)
    env_map = {
        "seafile_url":    "SEAFILE_URL",
        "username":       "SEAFILE_USERNAME",
        "password":       "SEAFILE_PASSWORD",
        "library_name":   "SEAFILE_LIBRARY_NAME",
        "results_path":   "SEAFILE_RESULTS_PATH",
        "student_number": "SEAFILE_STUDENT_NUMBER",
        "state_file":     "SEAFILE_STATE_FILE",
        "webhook_url":    "SEAFILE_WEBHOOK_URL",
    }
    for cfg_key, env_key in env_map.items():
        val = os.environ.get(env_key)
        if val is not None and val.strip() != "":
            cfg[cfg_key] = val.strip()
    if not cfg.get("results_path"):
        cfg["results_path"] = "/"
    return cfg


def normalize_cell(value: object) -> str:
    """Normalizes Excel/CSV/PDF cell values (handles Excel float IDs like 22401234.0)."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


class SeafileClient:
    def __init__(self, url: str, username: str, password: str):
        self.base = url.rstrip("/")
        self.session = requests.Session()
        self._login(username, password)

    def _login(self, username: str, password: str) -> None:
        log.info("Logging in to Seafile ...")
        r = self.session.post(
            f"{self.base}/api2/auth-token/",
            data={"username": username, "password": password},
            timeout=15,
        )
        r.raise_for_status()
        self.session.headers.update({"Authorization": f"Token {r.json()['token']}"})
        log.info("Login successful.")

    def list_libraries(self) -> List[dict]:
        seen_ids = set()
        libs: List[dict] = []
        for endpoint in ("/api2/beshared-repos/", "/api2/repos/"):
            r = self.session.get(f"{self.base}{endpoint}", timeout=15)
            r.raise_for_status()
            for lib in r.json():
                lib_id = lib.get("id")
                if lib_id and lib_id not in seen_ids:
                    seen_ids.add(lib_id)
                    libs.append(lib)
        return libs

    def find_library(self, name: str) -> Optional[dict]:
        target = name.strip().lower()
        for lib in self.list_libraries():
            if lib.get("name", "").strip().lower() == target:
                return lib
        return None

    def list_dir(self, repo_id: str, path: str = "/") -> List[dict]:
        r = self.session.get(
            f"{self.base}/api2/repos/{repo_id}/dir/",
            params={"p": path},
            timeout=15,
        )
        r.raise_for_status()
        return r.json()

    def download_file(self, repo_id: str, path: str) -> bytes:
        r = self.session.get(
            f"{self.base}/api2/repos/{repo_id}/file/",
            params={"p": path, "reuse": 1},
            timeout=15,
        )
        r.raise_for_status()
        dl = self.session.get(r.json(), timeout=60)
        dl.raise_for_status()
        return dl.content

    def list_all_files(self, repo_id: str, path: str = "/") -> List[dict]:
        files: List[dict] = []
        try:
            entries = self.list_dir(repo_id, path)
        except Exception as e:
            log.warning(f"Could not list {path}: {e}")
            return files
        base_path = path.rstrip("/")
        for entry in entries:
            full_path = f"{base_path}/{entry['name']}"
            if entry["type"] == "file":
                entry["full_path"] = full_path
                files.append(entry)
            elif entry["type"] == "dir":
                files.extend(self.list_all_files(repo_id, full_path))
        return files


def extract_grades_from_excel(data: bytes, student_number: str) -> Dict[str, str]:
    import openpyxl

    grades: Dict[str, str] = {}
    target_id = normalize_cell(student_number)
    wb = openpyxl.load_workbook(BytesIO(data), data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        student_col = student_row_idx = None
        for r_idx, row in enumerate(rows):
            for c_idx, cell in enumerate(row):
                if cell is not None and normalize_cell(cell) == target_id:
                    student_col, student_row_idx = c_idx, r_idx
                    break
            if student_col is not None:
                break
        if student_row_idx is None:
            continue
        header_row = None
        for h in range(max(0, student_row_idx - 5), student_row_idx):
            if sum(1 for c in rows[h] if c is not None) >= 2:
                header_row = rows[h]
                break
        for c_idx, value in enumerate(rows[student_row_idx]):
            if value is None or c_idx == student_col:
                continue
            label = f"Col {c_idx + 1}"
            if header_row and c_idx < len(header_row) and header_row[c_idx]:
                label = normalize_cell(header_row[c_idx])
            key = f"{sheet_name} — {label}"
            grades[key] = normalize_cell(value)
    return grades


def extract_grades_from_pdf(data: bytes, student_number: str) -> Dict[str, str]:
    import pdfplumber

    grades: Dict[str, str] = {}
    target_id = normalize_cell(student_number)
    with pdfplumber.open(BytesIO(data)) as pdf:
        for page_num, page in enumerate(pdf.pages, 1):
            # Try structured table extraction first
            tables = page.extract_tables() or []
            for table in tables:
                if not table:
                    continue
                header = table[0]
                for row in table[1:]:
                    if row and any(normalize_cell(cell) == target_id for cell in row if cell):
                        for c_idx, cell in enumerate(row):
                            val = normalize_cell(cell)
                            if val and val != target_id:
                                label = (
                                    normalize_cell(header[c_idx])
                                    if c_idx < len(header) and header[c_idx]
                                    else f"Col {c_idx + 1}"
                                )
                                grades[f"P{page_num} — {label}"] = val
            # Fallback: raw text scan on the matching line
            if not grades:
                text = page.extract_text() or ""
                for line in text.splitlines():
                    if target_id in line:
                        # Decimal-first so 15.5 / 15,5 is captured whole
                        numbers = re.findall(r"\b(\d{1,2}[.,]\d{1,2}|\d{1,2})\b", line)
                        grade_numbers = [
                            n for n in numbers
                            if 0 <= float(n.replace(",", ".")) <= 20
                            and n != target_id
                        ]
                        if grade_numbers:
                            grades[f"P{page_num} — Grade"] = ", ".join(grade_numbers)
    return grades


def extract_grades_from_csv(data: bytes, student_number: str) -> Dict[str, str]:
    grades: Dict[str, str] = {}
    target_id = normalize_cell(student_number)
    text = data.decode("utf-8-sig", errors="replace")
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if not lines:
        return grades

    # Support both French Excel semicolon ';' and standard comma ',' delimiters
    delimiter = ","
    try:
        dialect = csv.Sniffer().sniff("\n".join(lines[:5]), delimiters=";,|\t")
        delimiter = dialect.delimiter
    except csv.Error:
        if lines[0].count(";") > lines[0].count(","):
            delimiter = ";"

    reader = csv.DictReader(lines, delimiter=delimiter)
    for row in reader:
        if any(normalize_cell(v) == target_id for v in row.values()):
            for k, v in row.items():
                val = normalize_cell(v)
                if k and val and val != target_id:
                    grades[k.strip()] = val
            break
    return grades


def extract_grades(filename: str, data: bytes, student_number: str) -> Dict[str, str]:
    ext = Path(filename).suffix.lower()
    try:
        if ext in (".xlsx", ".xls", ".ods"):
            return extract_grades_from_excel(data, student_number)
        if ext == ".pdf":
            return extract_grades_from_pdf(data, student_number)
        if ext == ".csv":
            return extract_grades_from_csv(data, student_number)
        log.info(f"Skipping unsupported file type: {filename}")
        return {}
    except Exception as e:
        log.error(f"Error parsing {filename}: {e}")
        return {}


def send_webhook_notification(webhook_url: str, title: str, body: str) -> None:
    """Sends a notification to a Discord webhook or ntfy.sh topic."""
    if not webhook_url:
        return
    try:
        if "discord.com/api/webhooks" in webhook_url or "discordapp.com/api/webhooks" in webhook_url:
            r = requests.post(webhook_url, json={"content": f"**{title}**\n```\n{body}\n```"}, timeout=10)
        else:
            r = requests.post(
                webhook_url,
                data=body.encode("utf-8"),
                headers={"Title": title},
                timeout=10,
            )
        r.raise_for_status()
    except Exception as e:
        log.warning(f"Webhook notification failed: {e}")


def send_notification(subject: str, filename: str, grades: Dict[str, str], webhook_url: str = "") -> None:
    title = f"New grades: {subject}"
    lines = [f"File: {filename}", f"Subject: {subject}", ""]
    for label, value in grades.items():
        lines.append(f"  • {label}: {value}")
    body = "\n".join(lines)

    notified = False
    try:
        from plyer import notification
        notification.notify(title=title, message=body, app_name="Seafile Grade Monitor", timeout=10)
        notified = True
    except Exception:
        pass
    if not notified:
        try:
            from win10toast import ToastNotifier
            ToastNotifier().show_toast(title, body, duration=8, threaded=True)
        except Exception:
            log.info("Desktop toast unavailable (install plyer for native notifications).")

    if webhook_url:
        send_webhook_notification(webhook_url, title, body)

    border = "=" * 60
    print(f"\n{border}")
    print(f"  NEW GRADE: {title}")
    print(border)
    print(body)
    print(f"{border}\n")


def load_state(state_file: str) -> dict:
    if os.path.exists(state_file):
        with open(state_file, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"seen_files": {}, "first_run": True}


def save_state(state: dict, state_file: str) -> None:
    with open(state_file, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2, ensure_ascii=False)


def file_hash(entry: dict) -> str:
    key = f"{entry.get('full_path', '')}-{entry.get('mtime', '')}-{entry.get('size', '')}"
    return hashlib.sha256(key.encode()).hexdigest()[:16]


def run_check(
    client: SeafileClient,
    cfg: Dict[str, str],
    check_all: bool = False,
    dry_run: bool = False,
) -> int:
    state_file = cfg["state_file"]
    state = load_state(state_file)
    seen = state.get("seen_files", {})
    first_run = state.get("first_run", True) and not check_all

    repo = client.find_library(cfg["library_name"])
    if not repo:
        log.error(f"Library '{cfg['library_name']}' not found. Run with --list-libs to see exact names.")
        sys.exit(1)
    log.info(f"Found library: {repo['name']}")

    files = client.list_all_files(repo["id"], cfg["results_path"])

    if first_run:
        for entry in files:
            seen[file_hash(entry)] = {"path": entry["full_path"], "skipped_on_first_run": True}
        state["seen_files"] = seen
        state["first_run"] = False
        if not dry_run:
            save_state(state, state_file)
        print(f"\n  First run complete — {len(files)} existing file(s) recorded, no notifications sent.")
        print("  Run the script again after new grades are uploaded (or pass --check-all).\n")
        return 0

    new_count = 0
    for entry in files:
        fhash = file_hash(entry)
        if not check_all and fhash in seen:
            continue

        filename = entry["name"]
        full_path = entry["full_path"]
        log.info(f"Checking file: {full_path}")

        try:
            data = client.download_file(repo["id"], full_path)
        except Exception as e:
            # Leave failed downloads unmarked so the next run retries them cleanly
            log.error(f"Could not download {full_path} (will retry next run): {e}")
            continue

        grades = extract_grades(filename, data, cfg["student_number"])

        if grades:
            parts = full_path.strip("/").split("/")
            subject = parts[-2] if len(parts) >= 2 else filename
            if dry_run:
                print(f"[DRY RUN] Would notify for {subject} ({filename}): {grades}")
            else:
                send_notification(subject, filename, grades, webhook_url=cfg.get("webhook_url", ""))
            new_count += 1
        else:
            log.info(f"Student {cfg['student_number']} not found in {filename}")

        seen[fhash] = {
            "path": full_path,
            "processed": True,
            "grades_found": bool(grades),
            "checked_at": datetime.now().isoformat(),
        }

    if not dry_run:
        state["seen_files"] = seen
        state["first_run"] = False
        save_state(state, state_file)

    if new_count == 0:
        print("\n  No new grades since last check.\n")
    else:
        print(f"\n  Done — {new_count} grade file(s) matched.\n")
    return new_count


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Monitor a Seafile results library and notify when new grades are uploaded."
    )
    parser.add_argument("--list-libs", action="store_true", help="List available Seafile libraries and exit")
    parser.add_argument("--check-all", action="store_true", help="Scan all files regardless of prior state")
    parser.add_argument("--dry-run", action="store_true", help="Do not update state or send notifications")
    parser.add_argument("--watch", type=int, metavar="MINUTES", help="Keep checking every N minutes")
    parser.add_argument("--test-file", metavar="PATH", help="Test local PDF/XLSX/CSV grade extraction offline")
    parser.add_argument("--student", metavar="ID", help="Override student_number for this run")
    return parser


def main(argv: Optional[List[str]] = None) -> None:
    load_dotenv_file()
    args = build_arg_parser().parse_args(argv)
    cfg = resolve_config()
    if args.student:
        cfg["student_number"] = args.student.strip()

    print("=" * 60)
    print("  Seafile Grade Monitor")
    print("=" * 60)

    # Offline local parser test mode (no Seafile login required)
    if args.test_file:
        if not cfg["student_number"]:
            print("\n  Pass --student <id> or set SEAFILE_STUDENT_NUMBER to test extraction.\n")
            sys.exit(1)
        p = Path(args.test_file)
        if not p.is_file():
            log.error(f"File not found: {args.test_file}")
            sys.exit(1)
        grades = extract_grades(p.name, p.read_bytes(), cfg["student_number"])
        if grades:
            print(f"\nFound grades in {p.name}:")
            for k, v in grades.items():
                print(f"  • {k}: {v}")
        else:
            print(f"\nNo grades found for student {cfg['student_number']} in {p.name}.")
        return

    if not cfg["username"] or "your.email" in cfg["username"]:
        print("\n  Configure .env (see .env.example) or edit CONFIG at the top of gradetracker.py first.\n")
        sys.exit(1)
    if not cfg["password"]:
        cfg["password"] = getpass.getpass("Seafile password: ")

    client = SeafileClient(cfg["seafile_url"], cfg["username"], cfg["password"])

    if args.list_libs:
        libs = client.list_libraries()
        print(f"\nAvailable Seafile libraries ({len(libs)}):")
        for lib in libs:
            print(f"  - {lib.get('name')} (id: {lib.get('id')})")
        return

    missing = [k for k in ("library_name", "student_number") if not cfg.get(k)]
    if missing:
        print(f"\n  Missing required config field(s): {', '.join(missing)}\n")
        sys.exit(1)

    if args.watch and args.watch > 0:
        log.info(f"Watching every {args.watch} minute(s). Press Ctrl+C to stop.")
        try:
            while True:
                try:
                    run_check(client, cfg, check_all=args.check_all, dry_run=args.dry_run)
                except requests.RequestException as e:
                    log.warning(f"Temporary network error (will retry next cycle): {e}")
                time.sleep(args.watch * 60)
        except KeyboardInterrupt:
            print("\nStopped watching.")
    else:
        run_check(client, cfg, check_all=args.check_all, dry_run=args.dry_run)


if __name__ == "__main__":
    main()
