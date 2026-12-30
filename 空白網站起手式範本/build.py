#!/usr/bin/env python3
"""Lean modular builder: assembles src/ into a standalone offline dist/index.html."""
import shutil
import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "src"
DIST = ROOT / "dist"
DIST.mkdir(exist_ok=True)

html = (
    (SRC / "index.template.html").read_text(encoding="utf-8")
    .replace("/*__INJECT_CSS__*/", (SRC / "styles.css").read_text(encoding="utf-8"))
    .replace("/*__INJECT_JS__*/", (SRC / "app.js").read_text(encoding="utf-8"))
)

out_file = DIST / "index.html"
out_file.write_text(html, encoding="utf-8")
print(f"Built {out_file} ({len(html.encode('utf-8')):,} bytes)")

# Run QA gate automatically after build
qa_script = ROOT / "qa_check.py"
if qa_script.exists():
    res = subprocess.run(["python3", str(qa_script), str(out_file)])
    raise SystemExit(res.returncode)
