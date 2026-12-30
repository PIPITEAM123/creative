#!/usr/bin/env python3
"""Automated QA quality gate for 活動組資料庫 (local & GitHub Actions)."""
import json
import re
import shutil
import subprocess
import sys
from collections import Counter
from pathlib import Path

EXPECTED_GAMES = 152
EXPECTED_PROPS = 156
REQUIRED_HUBS = ["outdoor", "bigday", "escape", "archives", "props", "calendar", "meetings"]
DEAD_PACKING_FNS = [
    "getActivePackingKey", "ensurePackingItems", "renderPackingCheckModal",
    "addPackingItem", "updatePackingBox", "togglePackingFlag",
    "deletePackingItem", "copyPackingMissingText",
]


def _collect_assets(html: str, base_dir: Path) -> tuple[str, list[str], list[str], list[str]]:
    """Collect inline + local external CSS and JS assets referenced by html."""
    css_parts = re.findall(r"<style>([\s\S]*?)</style>", html)
    ext_css_refs = re.findall(r'<link\s+[^>]*rel="stylesheet"[^>]*href="([^"]+)"', html)
    for ref in ext_css_refs:
        if not ref.startswith(("http://", "https://", "//")):
            p = (base_dir / ref.lstrip("./")).resolve()
            if p.exists():
                css_parts.append(p.read_text(encoding="utf-8"))

    js_parts = re.findall(r"<script>([\s\S]*?)</script>", html)
    ext_js_refs = re.findall(r'<script\s+[^>]*src="([^"]+)"[^>]*>\s*</script>', html)
    for ref in ext_js_refs:
        if not ref.startswith(("http://", "https://", "//")):
            p = (base_dir / ref.lstrip("./")).resolve()
            if p.exists():
                js_parts.append(p.read_text(encoding="utf-8"))

    return "\n".join(css_parts), js_parts, ext_css_refs, ext_js_refs


def run_qa(html_path: Path, check_pwa: bool = False) -> None:
    errors: list[str] = []

    if not html_path.exists():
        print(f"[FAIL] HTML file not found: {html_path}")
        sys.exit(1)

    html = html_path.read_text(encoding="utf-8")
    css_blocks, js_parts, ext_css_refs, ext_js_refs = _collect_assets(html, html_path.parent)
    js_joined = "\n".join(js_parts)
    full_surface = html + "\n" + css_blocks + "\n" + js_joined

    print(f"Checking: {html_path} ({len(html.encode('utf-8')):,} bytes)")

    # 1. Master games count (supports both raw JSON and terser-minified JS via data/games.json)
    m_games = re.search(r"const BASE_GAMES\s*=\s*(\[.*?\]);", js_joined, re.S)
    games_json_fallback = html_path.parent / "data" / "games.json"
    games = None
    if m_games:
        try:
            games = json.loads(m_games.group(1).replace("<\\/", "</"))
        except json.JSONDecodeError:
            if games_json_fallback.exists():
                games = json.loads(games_json_fallback.read_text(encoding="utf-8"))
    if games is None:
        errors.append("Missing or unparseable BASE_GAMES dataset")
    elif len(games) != EXPECTED_GAMES:
        errors.append(f"Expected {EXPECTED_GAMES} games, found {len(games)}")
    else:
        print(f"  [PASS] Master games: {len(games)}")

    # 2. Warehouse props count & zero '其他'
    m_props = re.search(r"const DEFAULT_PROP_VAULT_ITEMS\s*=\s*(\[.*?\]);", js_joined, re.S)
    props_json_fallback = html_path.parent / "data" / "props.json"
    props = None
    if m_props:
        try:
            props = json.loads(m_props.group(1).replace("<\\/", "</"))
        except json.JSONDecodeError:
            if props_json_fallback.exists():
                props = json.loads(props_json_fallback.read_text(encoding="utf-8"))
    if props is None:
        errors.append("Missing or unparseable DEFAULT_PROP_VAULT_ITEMS dataset")
    elif len(props) < EXPECTED_PROPS:
        errors.append(f"Expected >= {EXPECTED_PROPS} warehouse props, found {len(props)}")
    else:
        others = [p for p in props if p.get("category") == "其他"]
        if others:
            errors.append(f"Found {len(others)} warehouse props categorized as '其他'")
        else:
            print(f"  [PASS] Warehouse props: {len(props)} items (0 in '其他')")

    # 3. Zero duplicate static HTML IDs & zero duplicate tbMoreToolsWrap
    body_only = re.sub(r"<script[\s\S]*?</script>", "", html)
    static_ids = re.findall(r'\bid="([^"]+)"', body_only)
    dups = {k: v for k, v in Counter(static_ids).items() if v > 1}
    if dups:
        errors.append(f"Duplicate static HTML IDs found: {dups}")
    tb_dups = len(re.findall(r'id="tbMoreToolsWrap"', full_surface))
    if tb_dups:
        errors.append(f"Found {tb_dups} legacy id='tbMoreToolsWrap' occurrences")
    if not dups and not tb_dups:
        print("  [PASS] Static HTML IDs unique (0 duplicates)")

    # 4. Zero unsafe single-quoted '${esc(...)}'
    bad_esc = re.findall(r"'\$\{esc\([^)]+\)\}'", full_surface)
    if bad_esc:
        errors.append(f"Found {len(bad_esc)} unsafe single-quoted '${{esc(...)}}' patterns (use escJs)")
    else:
        print("  [PASS] Zero unsafe single-quoted esc() patterns")

    # 5. Zero dead legacy packing modal functions
    dead_found = [fn for fn in DEAD_PACKING_FNS if re.search(rf"\bfunction\s+{fn}\b", js_joined)]
    if dead_found:
        errors.append(f"Dead legacy packing functions still present: {dead_found}")
    else:
        print("  [PASS] Zero legacy packing modal dead code")

    # 6. All 7 hubs wired
    missing_hubs = [h for h in REQUIRED_HUBS if f'"{h}"' not in full_surface]
    if missing_hubs:
        errors.append(f"Missing hub keys: {missing_hubs}")
    else:
        print(f"  [PASS] All {len(REQUIRED_HUBS)} hubs present")

    # 7. Privacy check: no leaked Taiwan mobile numbers
    surface_no_b64 = re.sub(r"data:image/[a-zA-Z0-9+/=;,-]+", "", full_surface)
    phone_hits = re.findall(r"(?<!\d)09\d{2}-?\d{3}-?\d{3}(?!\d)", surface_no_b64)
    phone_hits = [p for p in phone_hits if p != "0952388847"]
    if phone_hits:
        errors.append(f"Potential personal phone numbers leaked: {phone_hits[:5]}")
    else:
        print("  [PASS] Privacy check: 0 leaked mobile phone numbers")

    # 8. JS syntax verification & VM runtime smoke test via Node.js
    node_bin = shutil.which("node")
    if node_bin:
        for idx, js in enumerate(js_parts, 1):
            cmd = [node_bin, "-e", "let s='';process.stdin.on('data',d=>s+=d);process.stdin.on('end',()=>{new Function(s);});"]
            res = subprocess.run(cmd, input=js.encode("utf-8"), capture_output=True)
            if res.returncode != 0:
                errors.append(f"JS syntax error in script #{idx}: {res.stderr.decode('utf-8', 'replace')[:300]}")
        if not any("JS syntax error" in e for e in errors):
            print(f"  [PASS] Node.js JS syntax verified ({len(js_parts)} script bundle(s))")
            smoke_js = r'''
const vm = require("vm");
let code = "";
process.stdin.on("data", d => { code += d; });
process.stdin.on("end", () => {
  const store = { activity_projects_v3: "[]", activity_vault_dacang_v2: "1" };
  const ls = {
    getItem: k => Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null,
    setItem: (k, v) => { store[k] = String(v); },
    removeItem: k => { delete store[k]; },
    key: i => Object.keys(store)[i] || null,
    get length() { return Object.keys(store).length; }
  };
  const elMap = {};
  const makeEl = id => ({
    id, innerHTML: "", textContent: "", value: "", style: {}, dataset: {},
    classList: { _s: new Set(), add(c){this._s.add(c);}, remove(c){this._s.delete(c);}, toggle(c,f){f===undefined?(this._s.has(c)?this._s.delete(c):this._s.add(c)):(f?this._s.add(c):this._s.delete(c));}, contains(c){return this._s.has(c);} },
    querySelector: () => null, querySelectorAll: () => [], addEventListener: () => {},
    setAttribute: () => {}, getAttribute: () => "", focus: () => {}, click: () => {}, contains: () => false
  });
  const sb = {
    window: {}, scrollTo: () => {}, addEventListener: () => {},
    document: {
      body: makeEl("body"), documentElement: makeEl("html"),
      getElementById: id => (elMap[id] || (elMap[id] = makeEl(id))),
      querySelector: () => null, querySelectorAll: () => [], createElement: makeEl, addEventListener: () => {}
    },
    localStorage: ls,
    location: { href: "https://a0952388847-spec.github.io/creative/", search: "", hash: "", origin: "https://a0952388847-spec.github.io", pathname: "/creative/" },
    navigator: { clipboard: { writeText: async () => {} }, serviceWorker: null },
    URL: { createObjectURL: () => "blob:mock" }, Blob: function(p){ this.parts = p; },
    console, setTimeout: () => 1, clearTimeout: () => {},
    Date, Math, JSON, Object, Array, String, Number, Boolean, Set, Map, RegExp, Error, parseInt, parseFloat, isNaN, encodeURIComponent, decodeURIComponent
  };
  sb.window = sb; sb.self = sb; sb.globalThis = sb;
  const ctx = vm.createContext(sb);
  vm.runInContext(code, ctx);
  const res = vm.runInContext(`(() => {
    const p = buildTeamBackupPayload();
    return {
      baseGames: BASE_GAMES.length, totalGames: GAMES.length,
      props: propVault.length,
      payloadVer: p.version,
      schemaVer: p.schemaVersion,
      hasTripAndArcs: Boolean(p.propTrip && p.customArchives && p.archivePatches),
      legacyPruned: localStorage.getItem("activity_projects_v3") === null && localStorage.getItem("activity_vault_dacang_v2") === null,
      hasCloudSync: typeof cloudPushSnapshot === "function" && typeof cloudPullSnapshot === "function",
      safeHrefBlocksJs: safeHref("javascript:alert(1)") === "#" && safeHref("https://example.com") === "https://example.com",
      safeSetNoFalseQuota: (() => { safeSet("_qa_test_k", "1"); safeRemove("_qa_test_k"); return !String(document.getElementById("toast").textContent || "").includes("儲存空間已滿"); })()
    };
  })()`, ctx);
  if (res.baseGames !== 152 || res.totalGames < 169 || res.props < 156 || res.payloadVer !== 5 || !res.hasTripAndArcs || !res.legacyPruned || !res.hasCloudSync || !res.safeHrefBlocksJs || !res.safeSetNoFalseQuota) {
    console.error("Smoke test failed:", JSON.stringify(res));
    process.exit(1);
  }
  console.log(JSON.stringify(res));
});
'''
            smoke = subprocess.run([node_bin, "-e", smoke_js], input=js_joined, capture_output=True, text=True)
            if smoke.returncode != 0:
                errors.append(f"Node.js runtime smoke test failed: {(smoke.stderr or smoke.stdout)[:300]}")
            else:
                print(f"  [PASS] Node.js runtime smoke test OK: {smoke.stdout.strip()}")
    else:
        print("  [WARN] node not found; skipped JS syntax check")

    # 8b. CSS & JS Hygiene Guardrails
    dm_legacy = len(re.findall(r"body\.dark-mode", css_blocks))
    if dm_legacy > 0:
        errors.append(f"Found {dm_legacy} split-brain body.dark-mode selectors (use body[data-theme='dark'] only)")
    else:
        print("  [PASS] Zero split-brain body.dark-mode selectors")

    rogue_bp = re.findall(r"@media\s*\([^)]*(?:640px|820px)[^)]*\)", css_blocks)
    if rogue_bp:
        errors.append(f"Found {len(rogue_bp)} rogue @media breakpoints (use 3-tier 720px/959px/960px only)")
    else:
        print("  [PASS] Clean 3-tier @media breakpoints verified (0 rogue 640px/820px)")

    raw_z = re.findall(r"z-index:\s*(\d+)\b", css_blocks)
    if raw_z:
        errors.append(f"Found {len(raw_z)} hardcoded numeric z-index values: {sorted(set(raw_z))}")
    else:
        print("  [PASS] Zero hardcoded numeric z-index values")

    native_dlgs = re.findall(r"\b(?:alert|confirm|prompt)\s*\(", js_joined)
    if native_dlgs:
        errors.append(f"Found {len(native_dlgs)} native alert/confirm/prompt calls")
    else:
        print("  [PASS] Zero native alert/confirm/prompt calls")

    size_bytes = len(html.encode("utf-8"))
    max_budget = 100_000 if (check_pwa and ext_js_refs) else (1_400_000 if check_pwa else 1_800_000)
    if size_bytes > max_budget:
        errors.append(f"HTML size {size_bytes:,} bytes exceeds budget ({max_budget:,} bytes)")
    else:
        print(f"  [PASS] HTML size within budget ({size_bytes:,} / {max_budget:,} bytes)")

    # 8c. v100 Security & UX hardening checks
    if 'name="referrer" content="no-referrer"' not in html:
        errors.append('Missing <meta name="referrer" content="no-referrer" />')
    else:
        print("  [PASS] Referrer-Policy no-referrer meta present")

    if 'http-equiv="Content-Security-Policy"' not in html:
        errors.append("Missing Content-Security-Policy meta tag")
    else:
        print("  [PASS] Content-Security-Policy meta present")

    theme_metas = re.findall(r'<meta\s+name="theme-color"[^>]*>', html, flags=re.IGNORECASE)
    if len(theme_metas) != 1:
        errors.append(f"Expected exactly 1 theme-color meta tag, found {len(theme_metas)}")
    else:
        print("  [PASS] Single theme-color meta tag verified")

    if 'id="toast"' not in html or 'aria-live="polite"' not in html:
        errors.append('Missing aria-live="polite" on #toast')
    else:
        print("  [PASS] Toast aria-live polite region present")

    if 'id="bootSkeleton"' not in html:
        errors.append("Missing #bootSkeleton first-paint skeleton in HTML")
    else:
        print("  [PASS] First-paint #bootSkeleton present")

    if "AbortController" not in js_joined or "function fetchWithTimeout(" not in js_joined:
        errors.append("Missing fetchWithTimeout() with AbortController")
    else:
        print("  [PASS] fetchWithTimeout() AbortController resilience verified")

    if "function safeHref(" not in js_joined:
        errors.append("Missing safeHref() URL protocol sanitizer in JS")
    else:
        print("  [PASS] safeHref() URL protocol sanitizer verified")

    # 9. Optional PWA bundle check
    if check_pwa:
        pub_dir = html_path.parent
        for req in ["manifest.json", "sw.js", "robots.txt", ".nojekyll"]:
            if not (pub_dir / req).exists():
                errors.append(f"Missing PWA/Pages file: {pub_dir / req}")
        sw_text = (pub_dir / "sw.js").read_text(encoding="utf-8") if (pub_dir / "sw.js").exists() else ""
        for ref in ext_css_refs + ext_js_refs:
            p = (pub_dir / ref.lstrip("./")).resolve()
            if not p.exists():
                errors.append(f"Missing external hashed asset: {ref}")
            elif ref not in sw_text:
                errors.append(f"External asset not precached in sw.js: {ref}")
        if ext_css_refs and ext_js_refs:
            print(f"  [PASS] External hashed assets verified & precached ({', '.join(ext_css_refs + ext_js_refs)})")
        if "isImmutable" not in sw_text or "self.location.origin" not in sw_text:
            errors.append("sw.js missing Cache-First immutable split or cross-origin bypass")
        else:
            print("  [PASS] sw.js Cache-First immutable strategy & cross-origin bypass verified")
        mf = pub_dir / "manifest.json"
        if mf.exists():
            try:
                json.loads(mf.read_text(encoding="utf-8"))
                print("  [PASS] PWA bundle files & manifest.json valid")
            except Exception as exc:
                errors.append(f"Invalid manifest.json: {exc}")
        arc_mf = pub_dir / "data" / "archives" / "manifest.json"
        if arc_mf.exists():
            try:
                am = json.loads(arc_mf.read_text(encoding="utf-8"))
                arc_files = am.get("files", [])
                missing_arc = [f for f in arc_files if not (arc_mf.parent / f).exists()]
                if missing_arc:
                    errors.append(f"Missing yearly archive JSON files: {missing_arc}")
                else:
                    print(f"  [PASS] External yearly archives verified ({len(arc_files)} files)")
            except Exception as exc:
                errors.append(f"Invalid data/archives/manifest.json: {exc}")

    if errors:
        print("\n=== QA GATE FAILED ===")
        for e in errors:
            print(f"  [FAIL] {e}")
        sys.exit(1)

    print("\n=== QA GATE PASSED (ALL CHECKS GREEN) ===")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        target = Path(sys.argv[1])
        run_qa(target, check_pwa="--pwa" in sys.argv)
    else:
        repo_target = Path(__file__).resolve().parent.parent / "上線預覽包" / "index.html"
        local_target = Path(__file__).resolve().parent.parent / "output" / "活動組遊戲速查工具.html"
        if repo_target.exists():
            run_qa(repo_target, check_pwa=True)
        else:
            run_qa(local_target, check_pwa=False)
