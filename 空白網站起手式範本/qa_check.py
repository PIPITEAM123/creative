#!/usr/bin/env python3
"""Zero-dependency Automated QA Gate (static + Node.js syntax & smoke test)."""
import re
import shutil
import subprocess
import sys
from collections import Counter
from pathlib import Path


def run_qa(html_path: Path) -> None:
    errors = []
    if not html_path.exists():
        print(f"[FAIL] File not found: {html_path}")
        sys.exit(1)

    html = html_path.read_text(encoding="utf-8")
    body_only = re.sub(r"<script[\s\S]*?</script>", "", html)

    # 1. Zero duplicate static HTML IDs
    ids = re.findall(r'\bid="([^"]+)"', body_only)
    dups = {k: v for k, v in Counter(ids).items() if v > 1}
    if dups:
        errors.append(f"Duplicate static HTML IDs: {dups}")
    else:
        print("  [PASS] Zero duplicate static HTML IDs")

    # 2. Zero unsafe single-quoted '${esc(...)}'
    bad_esc = re.findall(r"'\$\{esc\([^)]+\)\}'", html)
    if bad_esc:
        errors.append(f"Found {len(bad_esc)} unsafe single-quoted esc() patterns (use escJs or data-action)")
    else:
        print("  [PASS] Zero unsafe single-quoted esc() patterns")

    # 3. Privacy check: no leaked mobile phone numbers
    no_b64 = re.sub(r"data:image/[a-zA-Z0-9+/=;,-]+", "", html)
    phones = re.findall(r"(?<!\d)09\d{2}-?\d{3}-?\d{3}(?!\d)", no_b64)
    if phones:
        errors.append(f"Potential phone numbers leaked: {phones[:5]}")
    else:
        print("  [PASS] Privacy check: 0 leaked mobile phone numbers")

    # 4. Node.js syntax verification
    node_bin = shutil.which("node")
    if node_bin:
        scripts = re.findall(r"<script>([\s\S]*?)</script>", html)
        for idx, js in enumerate(scripts, 1):
            cmd = [node_bin, "-e", "let s='';process.stdin.on('data',d=>s+=d);process.stdin.on('end',()=>{new Function(s);});"]
            res = subprocess.run(cmd, input=js.encode("utf-8"), capture_output=True)
            if res.returncode != 0:
                errors.append(f"JS syntax error in <script> #{idx}: {res.stderr.decode('utf-8', 'replace')[:300]}")
        if not any("JS syntax error" in e for e in errors):
            print(f"  [PASS] Node.js JS syntax verified ({len(scripts)} block(s))")
    else:
        print("  [WARN] node not found; skipped JS syntax check")

    if errors:
        print("\n=== QA GATE FAILED ===")
        for e in errors:
            print(f"  [FAIL] {e}")
        sys.exit(1)

    print("\n=== QA GATE PASSED ===")


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent / "dist" / "index.html"
    run_qa(target)
