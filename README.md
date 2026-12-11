# SeaFile Grade Tracker

[![CI](https://github.com/Anas-Jayed/SeaFile-Grade-Tracker/actions/workflows/ci.yml/badge.svg)](https://github.com/Anas-Jayed/SeaFile-Grade-Tracker/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

Python utility built for university students (defaulted to `seafile.unistra.fr`, works with any Seafile server) that monitors a Seafile results library, extracts your grades by student number from newly uploaded **PDF**, **Excel (`.xlsx`)**, or **CSV** (`,` or French `;`) files, and sends a notification.

- **First run:** silently records existing files so you don't get spammed with old results.
- **Next runs:** downloads only new/modified files, parses your row, and notifies you via desktop toast (`plyer`), terminal output, or an optional Discord / `ntfy.sh` webhook.

---

## Setup

```bash
git clone https://github.com/Anas-Jayed/SeaFile-Grade-Tracker.git
cd SeaFile-Grade-Tracker
pip install -r requirements.txt
cp .env.example .env
```

Edit `.env` (git-ignored so your university password stays strictly local) or edit `CONFIG` at the top of `gradetracker.py`.

---

## Usage

```bash
# Find the exact name of your Seafile library
python gradetracker.py --list-libs

# Run a single check (records existing files on first run, notifies on new ones after)
python gradetracker.py

# Watch automatically every 30 minutes
python gradetracker.py --watch 30

# Re-scan all files without wiping state (or preview with --dry-run)
python gradetracker.py --check-all --dry-run

# Test grade extraction locally on a PDF, Excel, or CSV file (no Seafile login needed)
python gradetracker.py --test-file notes_cc1.csv --student 22401234
```

---

## Running tests

```bash
python -m unittest discover -s tests -v
```

---

## License

[MIT](./LICENSE)
