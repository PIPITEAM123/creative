// --- v23 Global Minimalist Vector SVG Icon System (replaces all UI emojis) ---
const _svg = (body, cls = "") =>
  `<span class="ui-ic${cls ? " " + cls : ""}" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${body}</svg></span>`;
const _dot = (cls) => `<span class="ui-dot ${cls}" aria-hidden="true"></span>`;

const UI_ICON_MAP = {
  // Status dots & checkmarks
  "🟢": _dot("dot-green"),
  "🟡": _dot("dot-amber"),
  "🔴": _dot("dot-red"),
  "✅": _svg('<circle cx="12" cy="12" r="9" fill="currentColor" fill-opacity="0.14"/><path d="M8.5 12.5l2.3 2.3 4.7-5.3"/>', "ic-green"),
  "⚠️": _svg('<path d="M10.3 3.8L1.8 18.5A2 2 0 0 0 3.5 21.5h17a2 2 0 0 0 1.7-3L13.7 3.8a2 2 0 0 0-3.4 0z" fill="currentColor" fill-opacity="0.14"/><path d="M12 9v4"/><circle cx="12" cy="17" r="0.6" fill="currentColor"/>', "ic-amber"),
  "⚠":  _svg('<path d="M10.3 3.8L1.8 18.5A2 2 0 0 0 3.5 21.5h17a2 2 0 0 0 1.7-3L13.7 3.8a2 2 0 0 0-3.4 0z" fill="currentColor" fill-opacity="0.14"/><path d="M12 9v4"/><circle cx="12" cy="17" r="0.6" fill="currentColor"/>', "ic-amber"),
  "⏳": _svg('<path d="M6 2h12"/><path d="M6 22h12"/><path d="M7 2v4.5a5 5 0 0 0 5 5 5 5 0 0 0 5-5V2"/><path d="M7 22v-4.5a5 5 0 0 1 5-5 5 5 0 0 1 5 5V22"/>', "ic-amber"),

  // Hubs & pillars
  "🌳": _svg('<path d="M12 3L4 19h16L12 3z" fill="currentColor" fill-opacity="0.15"/><path d="M12 3v16"/><path d="M2 19h20"/>', "ic-green"),
  "🔥": _svg('<path d="M12 3c.5 4-3 6-3 10a5 5 0 0 0 10 0c0-3-2-5-3-7-1 1.5-2 2-2 2s.5-2.5-2-5z" fill="currentColor" fill-opacity="0.16"/>', "ic-rose"),
  "🎤": _svg('<rect x="9" y="3" width="6" height="11" rx="3" fill="currentColor" fill-opacity="0.16"/><path d="M5 11a7 7 0 0 0 14 0"/><path d="M12 18v3"/><path d="M8.5 21h7"/>', "ic-rose"),
  "🔐": _svg('<circle cx="8.5" cy="14.5" r="4.5" fill="currentColor" fill-opacity="0.15"/><path d="M12 11l7.5-7.5"/><path d="M16.5 6.5l2.5 2.5"/><path d="M14 9l2 2"/>', "ic-violet"),
  "🔑": _svg('<circle cx="8.5" cy="14.5" r="4.5" fill="currentColor" fill-opacity="0.15"/><path d="M12 11l7.5-7.5"/><path d="M16.5 6.5l2.5 2.5"/>', "ic-violet"),
  "🧰": _svg('<rect x="3" y="7" width="18" height="13" rx="2.5" fill="currentColor" fill-opacity="0.15"/><path d="M8 7V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><path d="M3 12h18"/><path d="M10 12v2h4v-2"/>', "ic-amber"),
  "🎒": _svg('<rect x="5" y="6" width="14" height="15" rx="3" fill="currentColor" fill-opacity="0.14"/><path d="M9 6V4a3 3 0 0 1 6 0v2"/><path d="M5 13h14"/>', "ic-amber"),
  "📅": _svg('<rect x="3" y="4.5" width="18" height="16.5" rx="2.5" fill="currentColor" fill-opacity="0.14"/><path d="M3 9.5h18"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/>', "ic-blue"),
  "🗓️": _svg('<rect x="3" y="4.5" width="18" height="16.5" rx="2.5" fill="currentColor" fill-opacity="0.14"/><path d="M3 9.5h18"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/>', "ic-blue"),
  "🗓": _svg('<rect x="3" y="4.5" width="18" height="16.5" rx="2.5" fill="currentColor" fill-opacity="0.14"/><path d="M3 9.5h18"/><path d="M8 2.5v4"/><path d="M16 2.5v4"/>', "ic-blue"),

  // Core UI actions & navigation
  "✨": _svg('<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8L12 3z" fill="currentColor" fill-opacity="0.16"/>', "ic-amber"),
  "📚": _svg('<path d="M4 5.5A2.5 2.5 0 0 1 6.5 3H20v17H6.5A2.5 2.5 0 0 1 4 17.5v-12z" fill="currentColor" fill-opacity="0.13"/><path d="M4 17.5A2.5 2.5 0 0 1 6.5 15H20"/>'),
  "🎯": _svg('<circle cx="12" cy="12" r="9" fill="currentColor" fill-opacity="0.12"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.5" fill="currentColor"/>'),
  "📋": _svg('<rect x="5" y="4" width="14" height="17" rx="2" fill="currentColor" fill-opacity="0.12"/><path d="M9 4V3a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v1"/><path d="M9 10h6"/><path d="M9 14h6"/>'),
  "📝": _svg('<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z" fill="currentColor" fill-opacity="0.12"/><path d="M14 3v6h6"/><path d="M8 13h8"/><path d="M8 17h5"/>'),
  "📄": _svg('<path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z" fill="currentColor" fill-opacity="0.12"/><path d="M14 3v6h6"/>'),
  "📂": _svg('<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z" fill="currentColor" fill-opacity="0.14"/>'),
  "📊": _svg('<path d="M4 20h16"/><rect x="6" y="11" width="3" height="9" rx="1" fill="currentColor" fill-opacity="0.2"/><rect x="10.5" y="6" width="3" height="14" rx="1" fill="currentColor" fill-opacity="0.2"/><rect x="15" y="13" width="3" height="7" rx="1" fill="currentColor" fill-opacity="0.2"/>'),
  "🃏": _svg('<rect x="4" y="4" width="16" height="16" rx="2.5" fill="currentColor" fill-opacity="0.12"/><path d="M4 10h16"/><path d="M10 10v10"/>'),
  "💡": _svg('<path d="M9 18h6"/><path d="M10 21h4"/><path d="M12 3a6 6 0 0 0-3.5 10.9c.7.5 1 1.2 1 2.1h5c0-.9.3-1.6 1-2.1A6 6 0 0 0 12 3z" fill="currentColor" fill-opacity="0.16"/>', "ic-amber"),
  "✏️": _svg('<path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4 11.5-11.5z" fill="currentColor" fill-opacity="0.14"/>'),
  "✏":  _svg('<path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4 11.5-11.5z" fill="currentColor" fill-opacity="0.14"/>'),
  "⬆️": _svg('<path d="M12 19V5"/><path d="M6 11l6-6 6 6"/>'),
  "⬆":  _svg('<path d="M12 19V5"/><path d="M6 11l6-6 6 6"/>'),
  "⬇️": _svg('<path d="M12 5v14"/><path d="M18 13l-6 6-6-6"/>'),
  "📡": _svg('<line x1="2" y1="2" x2="22" y2="22"/><path d="M8.5 16.5a5 5 0 0 1 7 0"/><path d="M5 13a10 10 0 0 1 5.24-2.76"/><line x1="12" y1="20" x2="12.01" y2="20"/>'),
  "🌐": _svg('<circle cx="12" cy="12" r="9"/><path d="M3 12h18"/><path d="M12 3a13 13 0 0 1 0 18"/><path d="M12 3a13 13 0 0 0 0 18"/>'),
  "⬇":  _svg('<path d="M12 5v14"/><path d="M18 13l-6 6-6-6"/>'),
  "📥": _svg('<path d="M12 3v12"/><path d="M7 10l5 5 5-5"/><path d="M4 19h16"/>'),
  "📤": _svg('<path d="M12 15V3"/><path d="M7 8l5-5 5 5"/><path d="M4 19h16"/>'),
  "💾": _svg('<path d="M5 4h11l3 3v13H5V4z" fill="currentColor" fill-opacity="0.12"/><path d="M8 4v5h7V4"/><rect x="8" y="13" width="8" height="7"/>'),
  "🔍": _svg('<circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/>'),
  "🔄": _svg('<path d="M20 11a8 8 0 0 0-14.5-4.5"/><path d="M4 4v4h4"/><path d="M4 13a8 8 0 0 0 14.5 4.5"/><path d="M20 20v-4h-4"/>'),
  "🔀": _svg('<path d="M16 3h5v5"/><path d="M4 20L21 3"/><path d="M21 16v5h-5"/><path d="M15 15l6 6"/><path d="M4 4l5 5"/>'),
  "🔗": _svg('<path d="M10 13a5 5 0 0 0 7.5.5l2-2a5 5 0 0 0-7-7l-1.5 1.5"/><path d="M14 11a5 5 0 0 0-7.5-.5l-2 2a5 5 0 0 0 7 7l1.5-1.5"/>'),

  // Attributes & metadata
  "💧": _svg('<path d="M12 3s-6 6.8-6 11a6 6 0 0 0 12 0c0-4.2-6-11-6-11z" fill="currentColor" fill-opacity="0.2"/>', "ic-sky"),
  "👤": _svg('<circle cx="12" cy="8" r="4" fill="currentColor" fill-opacity="0.15"/><path d="M4.5 20a7.5 7.5 0 0 1 15 0"/>'),
  "👥": _svg('<circle cx="9" cy="8" r="3.5" fill="currentColor" fill-opacity="0.15"/><path d="M2.5 19.5a6.5 6.5 0 0 1 13 0"/><circle cx="17" cy="9" r="2.5"/><path d="M17.5 14a5 5 0 0 1 4 5"/>'),
  "🤝": _svg('<path d="M16 11l3-3a2.5 2.5 0 0 0-3.5-3.5L13 7"/><path d="M8 11L5 8a2.5 2.5 0 0 1 3.5-3.5L12 8"/><path d="M7 13l4 4a2 2 0 0 0 2.8 0l4.2-4.2"/>'),
  "📍": _svg('<path d="M12 21s-6.5-5.6-6.5-11a6.5 6.5 0 1 1 13 0c0 5.4-6.5 11-6.5 11z" fill="currentColor" fill-opacity="0.16"/><circle cx="12" cy="10" r="2.2"/>', "ic-rose"),
  "🗺️": _svg('<path d="M3 6l6-2 6 2 6-2v14l-6 2-6-2-6 2V6z" fill="currentColor" fill-opacity="0.12"/><path d="M9 4v14"/><path d="M15 6v14"/>'),
  "🗺": _svg('<path d="M3 6l6-2 6 2 6-2v14l-6 2-6-2-6 2V6z" fill="currentColor" fill-opacity="0.12"/><path d="M9 4v14"/><path d="M15 6v14"/>'),
  "🏷️": _svg('<path d="M3 10V4a1 1 0 0 1 1-1h6l10 10-7 7L3 10z" fill="currentColor" fill-opacity="0.14"/><circle cx="7.5" cy="7.5" r="1.2" fill="currentColor"/>'),
  "🏷": _svg('<path d="M3 10V4a1 1 0 0 1 1-1h6l10 10-7 7L3 10z" fill="currentColor" fill-opacity="0.14"/><circle cx="7.5" cy="7.5" r="1.2" fill="currentColor"/>'),
  "🎭": _svg('<circle cx="12" cy="12" r="9" fill="currentColor" fill-opacity="0.12"/><path d="M8.5 14.5s1.2 2 3.5 2 3.5-2 3.5-2"/><circle cx="9" cy="10" r="1" fill="currentColor"/><circle cx="15" cy="10" r="1" fill="currentColor"/>'),
  "🎬": _svg('<rect x="3" y="6" width="18" height="14" rx="2" fill="currentColor" fill-opacity="0.14"/><path d="M3 10h18"/><path d="M7 6l2 4"/><path d="M13 6l2 4"/>'),
  "📸": _svg('<rect x="3" y="6" width="18" height="14" rx="2.5" fill="currentColor" fill-opacity="0.14"/><path d="M8 6l1.5-2h5L16 6"/><circle cx="12" cy="13" r="3.2"/>'),
  "🛠️": _svg('<path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L4 17l3 3 5.3-5.3a4 4 0 0 0 5.4-5.4l-2.2 2.2-2.2-2.2 1.4-3z" fill="currentColor" fill-opacity="0.14"/>'),
  "🛠": _svg('<path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L4 17l3 3 5.3-5.3a4 4 0 0 0 5.4-5.4l-2.2 2.2-2.2-2.2 1.4-3z" fill="currentColor" fill-opacity="0.14"/>'),
  "⚡": _svg('<path d="M13 2L4 14h7l-1 8 9-12h-7l1-8z" fill="currentColor" fill-opacity="0.18"/>', "ic-amber"),
  "🕒": _svg('<circle cx="12" cy="12" r="9" fill="currentColor" fill-opacity="0.12"/><path d="M12 7v5l3 2"/>'),
  "⛰️": _svg('<path d="M3 19l6-11 4 7 3-4 5 8H3z" fill="currentColor" fill-opacity="0.14"/>'),
  "⛰": _svg('<path d="M3 19l6-11 4 7 3-4 5 8H3z" fill="currentColor" fill-opacity="0.14"/>'),
  "🕊️": _svg('<path d="M12 3l2.2 6.2L20 11l-5.8 2L12 19l-2.2-6L4 11l5.8-1.8L12 3z" fill="currentColor" fill-opacity="0.16"/>', "ic-amber"),
  "🎄": _svg('<path d="M12 3l6 10H6l6-10z" fill="currentColor" fill-opacity="0.16"/><path d="M5 18l7-7 7 7H5z" fill="currentColor" fill-opacity="0.16"/><path d="M12 18v3"/>', "ic-green"),
  "📌": _svg('<path d="M12 17v5"/><path d="M7 4h10l-1 5 2 3H6l2-3-1-5z" fill="currentColor" fill-opacity="0.15"/>', "ic-rose"),
  "🎉": _svg('<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8L12 3z" fill="currentColor" fill-opacity="0.16"/>', "ic-rose"),
  "💬": _svg('<path d="M21 11.5a8.5 8.5 0 0 1-12.3 7.6L4 20l1.1-4.3A8.5 8.5 0 1 1 21 11.5z" fill="currentColor" fill-opacity="0.14"/>')
,
  "🗑️": _svg('<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>'),
  "🗑": _svg('<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>'),
  "🎚️": _svg('<line x1="4" y1="21" x2="4" y2="14"/><line x1="4" y1="10" x2="4" y2="3"/><line x1="12" y1="21" x2="12" y2="12"/><line x1="12" y1="8" x2="12" y2="3"/><line x1="20" y1="21" x2="20" y2="16"/><line x1="20" y1="12" x2="20" y2="3"/><line x1="1" y1="14" x2="7" y2="14"/><line x1="9" y1="8" x2="15" y2="8"/><line x1="17" y1="16" x2="23" y2="16"/>'),
  "🎚": _svg('<line x1="4" y1="21" x2="4" y2="14"/><line x1="4" y1="10" x2="4" y2="3"/><line x1="12" y1="21" x2="12" y2="12"/><line x1="12" y1="8" x2="12" y2="3"/><line x1="20" y1="21" x2="20" y2="16"/><line x1="20" y1="12" x2="20" y2="3"/><line x1="1" y1="14" x2="7" y2="14"/><line x1="9" y1="8" x2="15" y2="8"/><line x1="17" y1="16" x2="23" y2="16"/>'),
  "📱": _svg('<rect x="5" y="2" width="14" height="20" rx="2" ry="2"/><line x1="12" y1="18" x2="12.01" y2="18"/>'),
  "🧩": _svg('<path d="M19.439 7.85c-.049.322.059.648.289.878l1.568 1.568c.47.47.706 1.087.706 1.704s-.235 1.233-.706 1.704l-1.611 1.611a.98.98 0 0 1-.837.276c-.47-.07-.802-.48-.968-.925a2.501 2.501 0 1 0-3.214 3.214c.446.166.855.497.925.968a.979.979 0 0 1-.276.837l-1.61 1.61a2.404 2.404 0 0 1-1.705.707 2.402 2.402 0 0 1-1.704-.706l-1.568-1.568a1.026 1.026 0 0 0-.877-.29c-.493.074-.84.504-1.02.968a2.5 2.5 0 1 1-3.237-3.237c.464-.18.894-.527.967-1.02a1.026 1.026 0 0 0-.289-.877l-1.568-1.568A2.402 2.402 0 0 1 1.998 12c0-.617.236-1.234.706-1.704L4.23 8.77c.24-.24.581-.353.917-.303.515.077.877.528 1.073 1.01a2.5 2.5 0 1 0 3.259-3.259c-.482-.196-.933-.558-1.01-1.073-.05-.336.062-.676.303-.917l1.525-1.525A2.402 2.402 0 0 1 12 1.998c.617 0 1.234.236 1.704.706l1.568 1.568c.23.23.556.338.877.29.493-.074.84-.504 1.02-.968a2.5 2.5 0 1 1 3.237 3.237c-.464.18-.894.527-.967 1.02Z"/>')
};

const _UI_EMOJI_KEYS = Object.keys(UI_ICON_MAP).sort((a, b) => b.length - a.length);
const _UI_EMOJI_RE = new RegExp(_UI_EMOJI_KEYS.map(k => k.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|"), "g");
const _SKIP_EMOJI_TAGS = new Set(["SCRIPT", "STYLE", "TEXTAREA", "INPUT", "SELECT", "OPTION", "SVG", "CODE", "PRE"]);

let _emojiUpgradeLock = false;
function upgradeEmojisInDOM(root) {
  if (_emojiUpgradeLock || typeof document === "undefined" || typeof document.createTreeWalker !== "function") return;
  _emojiUpgradeLock = true;
  try {
    const target = root || document.body;
    if (!target) return;
    const walker = document.createTreeWalker(target, 4 /* NodeFilter.SHOW_TEXT */);
    const nodes = [];
    let n;
    while ((n = walker.nextNode())) {
      if (!n.nodeValue || !_UI_EMOJI_RE.test(n.nodeValue)) continue;
      _UI_EMOJI_RE.lastIndex = 0;
      let p = n.parentNode;
      let skip = false;
      while (p && p.nodeType === 1) {
        if (_SKIP_EMOJI_TAGS.has(p.tagName) || (p.getAttribute && p.getAttribute("contenteditable") === "true") || (p.classList && p.classList.contains("ui-ic"))) { skip = true; break; }
        p = p.parentNode;
      }
      if (!skip) nodes.push(n);
    }
    nodes.forEach(textNode => {
      const text = textNode.nodeValue;
      if (!text) return;
      const frag = document.createDocumentFragment();
      let last = 0;
      _UI_EMOJI_RE.lastIndex = 0;
      let match;
      while ((match = _UI_EMOJI_RE.exec(text)) !== null) {
        if (match.index > last) frag.appendChild(document.createTextNode(text.slice(last, match.index)));
        const wrap = document.createElement("span");
        wrap.innerHTML = UI_ICON_MAP[match[0]] || match[0];
        while (wrap.firstChild) frag.appendChild(wrap.firstChild);
        last = match.index + match[0].length;
      }
      if (last < text.length) frag.appendChild(document.createTextNode(text.slice(last)));
      if (textNode.parentNode) textNode.parentNode.replaceChild(frag, textNode);
    });
  } finally {
    _emojiUpgradeLock = false;
  }
}


// === v99 A11Y MODAL FOCUS TRAP & RESTORATION ===
let _lastModalTriggerEl = null;
function _getModalFocusables(modalEl) {
  if (!modalEl) return [];
  return Array.from(modalEl.querySelectorAll(
    'a[href], button:not([disabled]), input:not([disabled]):not([type="hidden"]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])'
  )).filter(el => el.offsetParent !== null);
}
function initModalFocusTrap() {
  if (typeof document === "undefined" || typeof MutationObserver === "undefined") return;
  const obs = new MutationObserver(muts => {
    muts.forEach(m => {
      if (m.type !== "attributes" || m.attributeName !== "class") return;
      const el = m.target;
      if (!el.classList || !el.classList.contains("modal-backdrop")) return;
      if (el.classList.contains("open")) {
        if (document.activeElement && !el.contains(document.activeElement)) {
          _lastModalTriggerEl = document.activeElement;
        }
        setTimeout(() => {
          const focusables = _getModalFocusables(el);
          if (focusables.length) focusables[0].focus();
        }, 30);
      } else {
        const anyOpen = document.querySelector(".modal-backdrop.open");
        if (!anyOpen && _lastModalTriggerEl && typeof _lastModalTriggerEl.focus === "function") {
          try { _lastModalTriggerEl.focus(); } catch (e) { console.warn("[activity-db]", e); }
          _lastModalTriggerEl = null;
        }
      }
    });
  });
  document.querySelectorAll(".modal-backdrop").forEach(bd => {
    obs.observe(bd, { attributes: true, attributeFilter: ["class"] });
  });
  document.addEventListener("keydown", ev => {
    if (ev.key !== "Tab") return;
    const openModals = Array.from(document.querySelectorAll(".modal-backdrop.open"));
    if (!openModals.length) return;
    const topModal = openModals[openModals.length - 1];
    const focusables = _getModalFocusables(topModal);
    if (!focusables.length) return;
    const first = focusables[0];
    const last = focusables[focusables.length - 1];
    if (ev.shiftKey && document.activeElement === first) {
      ev.preventDefault();
      last.focus();
    } else if (!ev.shiftKey && document.activeElement === last) {
      ev.preventDefault();
      first.focus();
    }
  });
}

function initEmojiIconObserver() {
  upgradeEmojisInDOM(document.body);
  if (typeof MutationObserver === "undefined" || !document.body) return;
  let rafPending = false;
  const obs = new MutationObserver(() => {
    if (_emojiUpgradeLock || rafPending) return;
    rafPending = true;
    setTimeout(() => {
      rafPending = false;
      upgradeEmojisInDOM(document.body);
    }, 0);
  });
  obs.observe(document.body, { childList: true, subtree: true, characterData: true });
}

/* === v28: Centralized Meeting Notes Archive (會議記錄庫) === */
const MEETING_ARCHIVE_KEY = "activity_meetings_archive_v1";
const MEETING_CATS = ["全部", "嘉年華", "HOORAY", "BIG DAY", "密室逃脫", "組務例會"];

const DEFAULT_MEETING_ARCHIVE = [
  {
    id: "ma_seed_hfy_0503",
    title: "2. 0503 HFY大地遊戲會議記錄",
    date: "2026-05-03",
    category: "HOORAY",
    projectId: "",
    projectName: "HOORAY 營會（HFY 大地遊戲）",
    nextMeeting: "6/22",
    attendees: "活動組（感謝琪提案）",
    formUrl: "https://pse.is/7mra69",
    sourceMeetingId: "",
    summary: `【開場設定】
開場角色：史蒂芬

【五大村莊】
雪地（白）、叢林（綠）、平原（藍）、莽原（紅）、沙漠（黃）

【大對抗規則】
・限時 20 分鐘內；時段：2:45 / 3:15 / 3:45 / 4:15 / 4:45
・名次獎勵：第一名 3 顆終界之眼、第二名 2 顆、第三名 1 顆、第四五名 2 顆綠寶石
・陣亡機制：輸家回重生點領取 HP 魔鬼氈，並大喊「ＸＸ村莊，重生！」

【15 關闖關】
・贏 5 顆綠寶石、輸 2 顆綠寶石

【商店＆特殊機制】
・福音鞋 15 金幣、護心鏡 6 金幣、皇冠 99 金幣（限量 5 個）、一番賞
・流浪商人直播特價

【回家作業（5 項）＆道具清單（8 項）】
・依分組完成關卡規則微調與道具盤點，下次開會（6/22）前填寫表單：https://pse.is/7mra69`
  },
  {
    id: "ma_seed_bigday_0907",
    title: "09/07 開學 BIG DAY【腦筋急轉彎－開學版】會議記錄",
    date: "2026-09-07",
    category: "BIG DAY",
    projectId: "",
    projectName: "09/07 開學 BIG DAY【腦筋急轉彎－開學版】",
    nextMeeting: "",
    attendees: "活動組・BIG DAY 企劃團隊",
    formUrl: "https://docs.google.com/document/d/1y1qktQpyZEY2qnoD30Ujlh7iFmxsnVigYsZNFRn4MhE/edit?usp=sharing",
    sourceMeetingId: "",
    summary: `【主題】腦筋急轉彎－開學版
【原始會議文件】https://docs.google.com/document/d/1y1qktQpyZEY2qnoD30Ujlh7iFmxsnVigYsZNFRn4MhE/edit?usp=sharing

【重點備忘】
・完整節目企劃與分組分工收錄於「BIG DAY 館」原格式企劃書。
・後續開學 BIG DAY 檢討或延續討論可直接補充於此篇紀錄。`
  }
];

let meetingArchive = (() => {
  try {
    const raw = safeGet(MEETING_ARCHIVE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length) return parsed;
    }
  } catch (e) { console.warn("[activity-db]", e); }
  return JSON.parse(JSON.stringify(DEFAULT_MEETING_ARCHIVE));
})();

let maFilterCat = "全部";
let maSearchQuery = "";
let activeArchiveMeetingId = meetingArchive[0] ? meetingArchive[0].id : "";

function saveMeetingArchive() {
  safeSet(MEETING_ARCHIVE_KEY, JSON.stringify(meetingArchive));
  if (typeof markWorkspaceEdited === "function") markWorkspaceEdited();
}

function normalizeMeetingDate(dStr) {
  if (!dStr) return new Date().toISOString().slice(0, 10);
  const s = String(dStr).trim().replace(/\//g, "-");
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if (/^\d{2}-\d{2}$/.test(s)) return new Date().getFullYear() + "-" + s;
  return new Date().toISOString().slice(0, 10);
}

function meetingObjToPlainText(m) {
  if (!m) return "";
  if (Array.isArray(m.sections) && m.sections.length) {
    return m.sections
      .filter(s => (s.body || "").trim())
      .map(s => `【${s.title}】\n${s.body.trim()}`)
      .join("\n\n");
  }
  return (m.body || m.summary || "").trim();
}

function guessMeetingCategory(proj) {
  if (!proj) return "組務例會";
  if (proj.eventType === "hooray" || /HOORAY|HFY/i.test(proj.name || "")) return "HOORAY";
  if (proj.eventType === "carnival" || /嘉年華|音樂公園/i.test(proj.name || "")) return "嘉年華";
  if (proj.hub === "bigday" || proj.eventType === "bigday") return "BIG DAY";
  if (proj.hub === "escape" || proj.eventType === "escape") return "密室逃脫";
  return "組務例會";
}

function syncMeetingToArchive(proj, m) {
  if (!m || !m.id) return;
  const rHtml = getMeetingRichHtml(m);
  const text = m.richHtml ? richHtmlToPlainText(m.richHtml) : meetingObjToPlainText(m);
  const existing = meetingArchive.find(x => x.sourceMeetingId === m.id || x.id === ("ma_" + m.id));
  const payload = {
    id: existing ? existing.id : ("ma_" + m.id),
    title: m.title || "未命名會議記錄",
    date: normalizeMeetingDate(m.date),
    category: existing ? existing.category : guessMeetingCategory(proj),
    projectId: proj ? proj.id : "",
    projectName: proj ? proj.name : "",
    nextMeeting: m.nextMeeting || "",
    attendees: m.attendees || (proj && proj.lead) || "",
    formUrl: m.formUrl || "",
    sourceMeetingId: m.id,
    richHtml: rHtml,
    parkingLot: Array.isArray(m.parkingLot) ? m.parkingLot : (existing && Array.isArray(existing.parkingLot) ? existing.parkingLot : []),
    summary: text,
    updatedAt: new Date().toISOString()
  };
  if (existing) {
    Object.assign(existing, payload);
  } else {
    meetingArchive.unshift(payload);
  }
  saveMeetingArchive();
}

function getFilteredArchiveMeetings() {
  const q = (maSearchQuery || "").trim().toLowerCase();
  return meetingArchive
    .filter(m => {
      if (maFilterCat !== "全部" && m.category !== maFilterCat) return false;
      if (!q) return true;
      const hay = `${m.title} ${m.category} ${m.projectName} ${m.attendees} ${m.nextMeeting} ${m.summary}`.toLowerCase();
      return hay.includes(q);
    })
    .sort((a, b) => String(b.date || "").localeCompare(String(a.date || "")));
}

/* === v67: STANDALONE HISTORICAL ARCHIVES HUB (2017-2026) === */
const CUSTOM_ARCHIVES_KEY = "activity_custom_archives_v1";
const ARCHIVE_PATCHES_KEY = "activity_archive_patches_v1";
let arcCategoryFilter = "all";
let arcSearchQuery = "";
let arcWaterOnly = false;
let arcSelectedId = "";
let arcSearchTimer = null;
const arcExpandedUids = new Set();

function loadCustomArchives() {
  try {
    const raw = safeGet(CUSTOM_ARCHIVES_KEY);
    const parsed = raw ? JSON.parse(raw) : [];
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) { return []; }
}
function saveCustomArchives(list) {
  safeSet(CUSTOM_ARCHIVES_KEY, JSON.stringify(list));
  invalidateArcMatchCache();
}
function loadArchivePatches() {
  try {
    const raw = safeGet(ARCHIVE_PATCHES_KEY);
    const parsed = raw ? JSON.parse(raw) : {};
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch (e) { return {}; }
}
function saveArchivePatches(map) {
  safeSet(ARCHIVE_PATCHES_KEY, JSON.stringify(map));
  invalidateArcMatchCache();
}
function applyArchivePatchToEvent(ev, patch) {
  if (!patch) return ev;
  const copy = JSON.parse(JSON.stringify(ev));
  if (patch.driveUrl) copy.driveUrl = patch.driveUrl;
  if (patch.sourceFile) copy.sourceFile = patch.sourceFile;
  if (patch.theme) copy.theme = patch.theme;
  if (Array.isArray(patch.extraItems) && patch.extraItems.length) {
    if (!Array.isArray(copy.items)) copy.items = [];
    patch.extraItems.forEach(ext => {
      const extKey = normGameKey(ext.themeTitle || ext.sourceName);
      const existing = extKey.length >= 2
        ? copy.items.find(it => normGameKey(it.themeTitle || it.sourceName) === extKey)
        : null;
      if (existing) {
        ["hostTitle", "host", "cohost", "ideaOwner", "mode", "duration", "briefRule", "steps", "script", "props", "notes"].forEach(k => {
          if (ext[k] && (!existing[k] || String(existing[k]).trim() === "" || String(existing[k]).includes("未填寫"))) {
            existing[k] = ext[k];
          }
        });
        if (ext.water) existing.water = true;
      } else {
        copy.items.push(ext);
      }
    });
  }
  copy._hasSupplement = true;
  return copy;
}
function buildBridgedBigDayAndEscapeArchives() {
  const builtInHistEscape = [
    { id: "proj_escape_2025", eventType: "escape", name: "密室逃脫總檔案（破譯）", archiveDate: "2025-06-14", eventDate: "2025/06/14", theme: "破譯（齊譯國 vs 欸勒密）", eventTag: "2025", venue: "教會教室（破譯室）", escSheets: ESCAPE_2025_SHEETS, driveUrl: ESCAPE_2025_URL },
    { id: "proj_escape_2024", eventType: "escape", name: "密室逃脫總檔案（Willson 的夢境）", archiveDate: "2024-06-15", eventDate: "2024/06/15", theme: "Willson 的夢境", eventTag: "2024", venue: "教會（Willson的房間／黑玻璃區）", escSheets: ESCAPE_2024_SHEETS, driveUrl: ESCAPE_2024_URL },
    { id: "proj_escape_2023", eventType: "escape", name: "密室逃脫（案610：郝襄虹偵探推理案）", archiveDate: "2023-06-17", eventDate: "2023/06/17", theme: "案610：女星命案偵探推理", eventTag: "2023", venue: "教會教室（命案現場）", escSheets: ESCAPE_2023_SHEETS, driveUrl: ESCAPE_2023_URL },
    { id: "proj_escape_2019", eventType: "escape", name: "密室逃脫-愛情鐘點戰 宅の戀", archiveDate: "2019-06-15", eventDate: "2019/06/15", theme: "愛情鐘點戰 宅の戀", eventTag: "2019", venue: "教會牧師辦公室（宅宅房間）", escWb: defaultEscape2019Workbook(), driveUrl: ESCAPE_2019_URL }
  ];
  const liveBd = ((typeof projects !== "undefined" && Array.isArray(projects) && projects.length)
    ? projects : (typeof defaultProjects === "function" ? defaultProjects() : []))
    .filter(p => p && p.eventType === "bigday");
  const srcProjs = [...liveBd, ...builtInHistEscape];
  const out = [];
  srcProjs.forEach(p => {
    if (!p || (p.eventType !== "bigday" && p.eventType !== "escape")) return;
    const yrMatch = String(p.eventDate || p.archiveDate || p.eventTag || p.name || "").match(/(20\d{2})/);
    const yr = yrMatch ? yrMatch[1] : "歷屆";
    let driveUrl = p.driveUrl || "";
    let sourceFile = p.sourceFile || "";
    const items = [];
    if (p.eventType === "bigday") {
      if (!driveUrl && p.id === "proj_bigday_2024_pigeon") {
        driveUrl = "https://docs.google.com/spreadsheets/d/1mSkd8FyYzo-tVql11Xpp83ntHc7FMUETMI9OGiGtjsU/edit?usp=sharing";
      }
      if (!sourceFile) {
        sourceFile = p.id === "proj_bigday_2024_pigeon" ? "2024 金鴿獎入圍台詞試算表 & 企劃書" : `${p.name || "BIG DAY"} 企劃原檔`;
      }
      const doc = p.bdDoc || {};
      const bdList = (Array.isArray(doc.activities) && doc.activities.length) ? doc.activities : (Array.isArray(doc.sections) ? doc.sections : []);
      if (bdList.length) {
        bdList.forEach((sec, idx) => {
          const secBody = sec.content || sec.body || "";
          items.push({
            uid: `br_bd_${p.id}_s${idx}`,
            spot: String(idx + 1),
            themeTitle: sec.label || `段落 ${idx + 1}`,
            sourceName: sec.label || `段落 ${idx + 1}`,
            mode: "節目橋段",
            ideaOwner: p.lead || doc.team || "",
            briefRule: String(secBody).slice(0, 120),
            steps: String(secBody),
            props: "",
            notes: idx === 0 && doc.flowSummary ? `流程總覽：${doc.flowSummary}` : "",
            water: false
          });
        });
      }
      if (!items.length && (doc.flowSummary || doc.hostRule || doc.goal)) {
        items.push({
          uid: `br_bd_${p.id}_overview`,
          spot: "1",
          themeTitle: "活動流程與主持重點",
          sourceName: "活動流程與主持重點",
          mode: "流程總覽",
          ideaOwner: p.lead || doc.team || "",
          briefRule: doc.flowSummary || doc.goal || "",
          steps: [doc.goal ? `目標：${doc.goal}` : "", doc.flowSummary ? `流程：${doc.flowSummary}` : "", doc.hostRule ? `主持規則：${doc.hostRule}` : "", doc.afterAward ? `頒獎／收尾：${doc.afterAward}` : ""].filter(Boolean).join("\n"),
          props: Array.isArray(doc.budget) && doc.budget.length ? doc.budget.map(b => `${b.item || b.name || ""}${b.cost ? `（${b.cost}）` : ""}`).filter(Boolean).join("、") : "",
          notes: doc.vibe || "",
          water: false
        });
      }
      if (Array.isArray(doc.questions) && doc.questions.length) {
        items.push({
          uid: `br_bd_${p.id}_qs`,
          spot: String(items.length + 1),
          themeTitle: doc.questionsNote ? `題庫／入圍清單（${doc.questionsNote.slice(0, 24)}）` : "互動題庫與頒獎名單",
          sourceName: "互動題庫與頒獎名單",
          mode: "題庫名單",
          briefRule: doc.questions.slice(0, 3).join("\n"),
          steps: doc.questions.join("\n"),
          props: "",
          notes: doc.hostRule || "",
          water: false
        });
      }
      if (Array.isArray(p.items) && p.items.length) {
        p.items.forEach((it, idx) => {
          items.push({
            ...JSON.parse(JSON.stringify(it)),
            uid: it.uid || `br_bd_${p.id}_i${idx}`,
            spot: it.spot || String(items.length + 1)
          });
        });
      }
    } else if (p.eventType === "escape") {
      if (!driveUrl && p.escWb && p.escWb.driveUrl) driveUrl = p.escWb.driveUrl;
      if (!sourceFile) {
        sourceFile = p.id === "proj_escape_2023" ? "2023 案610 雲端原檔資料夾" : `${p.name || "密室逃脫"} 雲端總檔案`;
      }
      if (Array.isArray(p.escSheets) && p.escSheets.length) {
        p.escSheets.forEach((sh, idx) => {
          const cols = Array.isArray(sh.cols) ? sh.cols : [];
          const rows = Array.isArray(sh.rows) ? sh.rows : [];
          const previewLines = rows.slice(0, 12).map(r =>
            cols.length
              ? cols.map((c, ci) => r[ci] ? `${c}：${r[ci]}` : "").filter(Boolean).join("｜")
              : (Array.isArray(r) ? r.filter(Boolean).join("｜") : String(r || ""))
          ).filter(Boolean);
          items.push({
            uid: `br_esc_${p.id}_${sh.id || idx}`,
            spot: String(idx + 1),
            themeTitle: sh.name || `分頁 ${idx + 1}`,
            sourceName: sh.name || `分頁 ${idx + 1}`,
            mode: "密室分頁",
            briefRule: previewLines.slice(0, 3).join("\n"),
            steps: previewLines.join("\n") + (rows.length > 12 ? `\n…（完整 ${rows.length} 列可至密室逃脫館或原檔查看）` : ""),
            props: "",
            notes: `原始工作表共 ${rows.length} 列`,
            water: false
          });
        });
      } else if (p.escWb && Array.isArray(p.escWb.clues)) {
        const wb = p.escWb;
        wb.clues.forEach((cl, idx) => {
          const stepList = [cl.s1, cl.s2, cl.s3, cl.s4, cl.s5, cl.s6, cl.s7, cl.s8].filter(Boolean).map((s, si) => `${si + 1}. ${s}`);
          const pr = (wb.propsList || []).find(x => x.id === `pr_${idx + 1}` || (x.clue && cl.clue && x.clue.includes(cl.clue.slice(0, 4))));
          const ans = (wb.answers || [])[idx];
          items.push({
            uid: `br_esc_${p.id}_${cl.id || idx}`,
            spot: String(idx + 1),
            themeTitle: cl.clue || `線索 ${idx + 1}`,
            sourceName: cl.clue || `線索 ${idx + 1}`,
            mode: "主支線解謎",
            ideaOwner: cl.owner || "",
            briefRule: stepList.slice(0, 3).join("\n"),
            steps: stepList.join("\n"),
            script: cl.letterClue ? `信件線索關鍵字：${cl.letterClue}` : "",
            props: pr ? (pr.total || "") : "",
            notes: [ans ? `正解：${ans.a}${ans.n1 ? `（${ans.n1}）` : ""}` : "", cl.note || ""].filter(Boolean).join("｜"),
            water: false
          });
        });
      }
    }
    out.push({
      id: "arc_bridge_" + p.id,
      sourceProjectId: p.id,
      eventType: p.eventType,
      name: `${yr !== "歷屆" && !String(p.name || "").includes(yr) ? yr + " " : ""}${p.name || p.theme || "歷屆活動"}`,
      archiveDate: p.archiveDate || p.eventDate || (yr !== "歷屆" ? `${yr}-01-01` : ""),
      eventDate: p.eventDate || yr,
      theme: p.theme || p.name || "",
      eventTag: yr,
      venue: p.venue || (p.eventType === "bigday" ? "教會主會堂" : "教會教室"),
      sourceFile,
      driveUrl,
      isBridgedArchive: true,
      items
    });
  });
  return out;
}
function getAllArchivedEvents() {
  const builtIn = (typeof ARCHIVED_OUTDOOR_PROJECTS !== "undefined" && Array.isArray(ARCHIVED_OUTDOOR_PROJECTS))
    ? ARCHIVED_OUTDOOR_PROJECTS : [];
  const bridged = buildBridgedBigDayAndEscapeArchives();
  const custom = loadCustomArchives();
  const patches = loadArchivePatches();
  const merged = [...custom, ...builtIn, ...bridged].map(ev => patches[ev.id] ? applyArchivePatchToEvent(ev, patches[ev.id]) : ev);
  return merged.sort((a, b) => {
    const da = String(a.archiveDate || a.eventTag || "");
    const db = String(b.archiveDate || b.eventTag || "");
    if (db !== da) return db.localeCompare(da);
    return String(b.name || "").localeCompare(String(a.name || ""), "zh-Hant");
  });
}
function arcTypeLabel(et) {
  if (et === "hooray") return "HOORAY";
  if (et === "spring_carnival") return "春日嘉年華";
  if (et === "autumn_carnival") return "秋日嘉年華";
  if (et === "bigday") return "BIG DAY";
  if (et === "escape") return "密室逃脫";
  return "歷屆活動";
}
function jumpToSourceHubProject(eventType, projId) {
  const targetHub = eventType === "bigday" ? "bigday" : (eventType === "escape" ? "escape" : "outdoor");
  activeProjectId = projId;
  safeSet("activity_active_project_v10", activeProjectId);
  switchHub(targetHub);
  activeProjectId = projId;
  if (typeof switchTab === "function") switchTab("plan");
  if (typeof renderPlanView === "function") renderPlanView();
}
function setArcCategory(cat) {
  arcCategoryFilter = cat;
  renderArchivesHub();
}
function toggleArcWaterOnly() {
  arcWaterOnly = !arcWaterOnly;
  renderArchivesHub();
}
function selectArcEvent(id) {
  arcSelectedId = id;
  renderArchivesHub();
}
function onArcSearchInput(val) {
  arcSearchQuery = val || "";
  if (arcSearchTimer) clearTimeout(arcSearchTimer);
  arcSearchTimer = setTimeout(() => {
    renderArchivesHub(true);
  }, 160);
}
function clearArcSearch() {
  arcSearchQuery = "";
  renderArchivesHub();
  const inp = document.getElementById("arcSearchInput");
  if (inp) inp.focus();
}
function toggleArcExpand(uid) {
  if (arcExpandedUids.has(uid)) arcExpandedUids.delete(uid);
  else arcExpandedUids.add(uid);
  renderArchivesHub();
}
function copyArchivedStationToActive(evId, uid) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const st = (ev.items || []).find(it => it.uid === uid);
  if (!st) return;
  const outProjs = getHubProjects("outdoor");
  let target = outProjs.find(p => p.id === activeProjectId) || outProjs[0];
  if (!target) {
    showToast("找不到可加入的嘉年華／HOORAY 企劃");
    return;
  }
  if (typeof pushUndoSnapshot === "function") pushUndoSnapshot(`加入歷屆關卡：${st.themeTitle || st.sourceName}`);
  const cloned = JSON.parse(JSON.stringify(st));
  cloned.uid = "item_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6);
  cloned.spot = String((target.items || []).length + 1);
  cloned.notes = (cloned.notes ? cloned.notes + "\n" : "") + `來源：${ev.name}`;
  if (!Array.isArray(target.items)) target.items = [];
  target.items.push(cloned);
  saveProjects();
  showToast(`已將「${st.themeTitle || st.sourceName}」加入「${target.name}」第 ${cloned.spot} 關`);
}
function getFixedOutdoorSlotId(eventType) {
  if (eventType === "hooray") return "proj_hooray";
  if (eventType === "spring_carnival") return "proj_spring_carnival";
  return "proj_autumn_carnival";
}
async function cloneArchivedEventToPlan(evId) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const slotId = getFixedOutdoorSlotId(ev.eventType);
  const slot = projects.find(p => p.id === slotId);
  if (!slot) { showToast("找不到對應的年度工作區"); return; }
  const existingCnt = (slot.items || []).length;
  const slotLabel = arcTypeLabel(ev.eventType);
  if (existingCnt > 0) {
    const ok = await uiConfirm(`「${slotLabel}」工作區目前已有 ${existingCnt} 關。\n按「確定」會將「${ev.name}」的 ${(ev.items||[]).length} 關附加在後方（不會覆蓋原本的關卡）。`);
    if (!ok) return;
  }
  if (typeof pushUndoSnapshot === "function") pushUndoSnapshot(`從歷屆帶入：${ev.name}`);
  const baseIdx = (slot.items || []).length;
  const clonedItems = (ev.items || []).map((it, idx) => ({
    ...JSON.parse(JSON.stringify(it)),
    uid: "item_" + Date.now() + "_" + idx + "_" + Math.random().toString(36).slice(2, 5),
    spot: String(baseIdx + idx + 1),
    notes: (it.notes ? it.notes + "\n" : "") + `來源：${ev.name}`
  }));
  if (!Array.isArray(slot.items)) slot.items = [];
  slot.items.push(...clonedItems);
  activeProjectId = slot.id;
  saveProjects();
  safeSet("activity_active_project_v10", activeProjectId);
  switchHub("outdoor");
  activeProjectId = slot.id;
  renderPlanView();
  showToast(`已將「${ev.name}」共 ${clonedItems.length} 關帶入「${slotLabel}」工作區`);
}

/* === v68: ARCHIVE <-> MASTER LIBRARY SMART LINKING & ARCHIVING WORKFLOW === */
let _arcMatchCache = null;
function invalidateArcMatchCache() { _arcMatchCache = null; }
function normGameKey(str) {
  return String(str || "")
    .toLowerCase()
    .replace(/[（(][^）)]*[）)]/g, "")
    .replace(/[\s\-—_・·.。!！?？:：「」『』【】\[\],，、/／'"*＊]+/g, "")
    .trim();
}
function findMasterMatchForArchived(st) {
  if (!st || !Array.isArray(GAMES)) return null;
  if (st.sourceId) {
    const byId = GAMES.find(g => g.id === st.sourceId);
    if (byId) return byId;
  }
  const k1 = normGameKey(st.themeTitle);
  const k2 = normGameKey(st.sourceName);
  const keys = [k1, k2].filter(k => k.length >= 2);
  if (!keys.length) return null;
  for (const g of GAMES) {
    if (getHubOfGame(g) !== "outdoor") continue;
    const gKeys = [normGameKey(g.name)];
    String(g.aliases || "").split(/[,，、/／|｜]+/).forEach(a => {
      const ak = normGameKey(a);
      if (ak.length >= 2) gKeys.push(ak);
    });
    for (const k of keys) {
      if (gKeys.some(gk => gk && (gk === k || (k.length >= 3 && gk.length >= 3 && (gk.includes(k) || k.includes(gk)))))) {
        return g;
      }
    }
  }
  return null;
}
function buildArcMatchCache() {
  const map = new Map();
  const events = getAllArchivedEvents();
  events.forEach(ev => {
    (ev.items || []).forEach(st => {
      if (st.category === "流程總檔" || st.category === "場控檢討") return;
      const g = findMasterMatchForArchived(st);
      if (!g) return;
      if (!map.has(g.id)) map.set(g.id, []);
      const arr = map.get(g.id);
      if (!arr.some(x => x.evId === ev.id && x.uid === st.uid)) {
        arr.push({
          evId: ev.id,
          uid: st.uid,
          yr: ev.eventTag || (ev.archiveDate || "").slice(0, 4) || "歷屆",
          typeLabel: arcTypeLabel(ev.eventType),
          evName: ev.name,
          stTitle: st.themeTitle || st.sourceName || ""
        });
      }
    });
  });
  _arcMatchCache = map;
  return map;
}
function getArchivedAppearancesForGame(game) {
  if (!game || !game.id) return [];
  const map = _arcMatchCache || buildArcMatchCache();
  return map.get(game.id) || [];
}
function jumpToArchivedStation(evId, stTitle) {
  closeModal("detailModal");
  arcCategoryFilter = "all";
  arcWaterOnly = false;
  arcSelectedId = evId;
  arcSearchQuery = stTitle || "";
  switchHub("archives");
}
function buildArchiveAppearanceStripHtml(game, isDetail) {
  const list = getArchivedAppearancesForGame(game);
  if (!list.length) return "";
  const shown = isDetail ? list : list.slice(0, 3);
  const moreCnt = list.length - shown.length;
  return `
    <div class="arc-link-strip" ${isDetail ? 'style="margin:10px 0;padding:8px 10px;background:var(--bg-soft,#F8FAFC);border:1px solid var(--border,#E2E8F0);border-radius:10px;"' : ""}>
      <span style="font-weight:700;">歷屆出場：</span>
      ${shown.map(x => `<button type="button" class="arc-link-pill" onclick="event.stopPropagation();jumpToArchivedStation('${escJs(x.evId)}','${escJs(x.stTitle)}')" title="前往歷屆檔案庫查看：${esc(x.evName)} — ${esc(x.stTitle)}">${esc(x.yr)} ${esc(x.typeLabel)}${isDetail ? `（${esc(x.stTitle)}）` : ""}</button>`).join("")}
      ${moreCnt > 0 ? `<span style="font-size:11px;color:var(--muted);">+${moreCnt} 屆</span>` : ""}
    </div>
  `;
}
function openArchiveToMasterModal(evId, uid) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const st = (ev.items || []).find(it => it.uid === uid);
  if (!st) return;
  const existing = findMasterMatchForArchived(st);
  const body = document.getElementById("detailModalBody");
  if (!body) return;
  body.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;">
      <h2 style="margin:0;font-size:18px;">${existing ? `更新資料母庫（${esc(existing.id)}）` : "收錄歷屆關卡至資料母庫"}</h2>
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')" style="padding:4px 10px;">✕</button>
    </div>
    ${existing
      ? `<div style="padding:10px 12px;border-radius:10px;background:#FEF3C7;color:var(--warn-fg);font-size:12.5px;margin-bottom:12px;">母庫已有相近遊戲 <strong>${esc(existing.id)}｜${esc(existing.name)}</strong>。按「確認收錄」會以新遊戲加入母庫，或建議先確認是否重複。</div>`
      : `<p style="font-size:13px;color:var(--muted);margin:0 0 12px;">將此歷屆關卡去年度化後收錄進「資料母庫」，原本的歷屆檔案快照不會被修改。</p>`}
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:10px;">
      <div class="form-field"><label>母庫遊戲名稱</label><input id="a2mName" type="text" value="${esc(st.themeTitle || st.sourceName || "")}" /></div>
      <div class="form-field"><label>遊戲類型</label>
        <select id="a2mCat">${CAT_OPTS.map(c => `<option value="${esc(c)}" ${(st.category || "團隊合作") === c ? "selected" : ""}>${esc(c)}</option>`).join("")}</select>
      </div>
    </div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:10px;">
      <div class="form-field"><label>賽制</label>
        <select id="a2mMode">${MODE_OPTS.map(m => `<option value="${esc(m)}" ${(st.mode || "單隊闖關") === m ? "selected" : ""}>${esc(m)}</option>`).join("")}</select>
      </div>
      <div class="form-field"><label>是否用水</label>
        <select id="a2mWater"><option value="0" ${!st.water ? "selected" : ""}>無水</option><option value="1" ${st.water ? "selected" : ""}>用水關</option></select>
      </div>
    </div>
    <div class="form-field" style="margin-bottom:10px;"><label>標準玩法規則</label><textarea id="a2mRules" style="min-height:84px;">${esc(st.steps || st.briefRule || "")}</textarea></div>
    <div class="form-field" style="margin-bottom:10px;"><label>通用道具清單</label><textarea id="a2mProps" style="min-height:56px;">${esc(st.props || "")}</textarea></div>
    <div class="form-field" style="margin-bottom:14px;"><label>備註／避雷提醒</label><textarea id="a2mNotes" style="min-height:50px;">${esc(st.notes || "")}</textarea></div>
    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="confirmArchiveToMaster('${escJs(ev.id)}','${escJs(st.uid)}')">確認收錄進母庫</button>
    </div>
  `;
  openModal("detailModal");
}
function confirmArchiveToMaster(evId, uid) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const name = (document.getElementById("a2mName")?.value || "").trim();
  if (!name) { showToast("請填寫母庫遊戲名稱"); return; }
  const cat = document.getElementById("a2mCat")?.value || "團隊合作";
  const mode = document.getElementById("a2mMode")?.value || "單隊闖關";
  const water = document.getElementById("a2mWater")?.value === "1";
  const rules = (document.getElementById("a2mRules")?.value || "").trim();
  const props = (document.getElementById("a2mProps")?.value || "").trim();
  const notes = (document.getElementById("a2mNotes")?.value || "").trim();
  const targetHub = ev.eventType === "bigday" ? "bigday" : (ev.eventType === "escape" ? "escape" : "outdoor");
  const newId = getNextGameId(targetHub);
  const histTag = `${ev.eventTag || (ev.archiveDate || "").slice(0, 4)} ${arcTypeLabel(ev.eventType)}`.trim();
  customGames.push({
    id: newId, hub: targetHub, name, aliases: name,
    category: cat, mode, water, venue: ev.venue || (targetHub === "bigday" ? "教會主會堂" : (targetHub === "escape" ? "教會教室" : "音樂公園")),
    duration: "8–10分", format: "輪流挑戰", hosts: "2", prep: "低",
    summary: rules.slice(0, 120) || name, rules, notes, props, propTags: [],
    craft: "無", history: [histTag], mechanics: ["綜合互動"],
    eventTypes: [ev.eventType || "carnival"], docLinks: ev.driveUrl || "", isCustom: true
  });
  saveCustomGames();
  invalidateArcMatchCache();
  rebuildGames();
  closeModal("detailModal");
  renderArchivesHub();
  showToast(`已收錄「${name}」至資料母庫（編號 ${newId}）`);
}
function openArchiveCurrentOutdoorModal() {
  const proj = getActiveProject();
  if (!proj) return;
  const items = proj.items || [];
  if (!items.length) {
    showToast("目前工作區還沒有任何關卡，尚無需封存");
    return;
  }
  const yr = String(new Date().getFullYear());
  const defaultTitle = `${yr} ${arcTypeLabel(proj.eventType)}${proj.theme && proj.theme !== "尚未命名主題" ? `（${proj.theme}）` : ""}`;
  const novelItems = items.filter(it => !findMasterMatchForArchived(it));
  const body = document.getElementById("detailModalBody");
  if (!body) return;
  body.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;">
      <h2 style="margin:0;font-size:18px;">封存至歷屆檔案庫</h2>
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')" style="padding:4px 10px;">✕</button>
    </div>
    <p style="font-size:13px;color:var(--muted);margin:0 0 12px;line-height:1.55;">
      將目前「<strong>${esc(arcTypeLabel(proj.eventType))}</strong>」（共 ${items.length} 關）完整快照存進「歷屆檔案庫」，方便未來查閱與參考。
    </p>
    <div style="display:grid;grid-template-columns:1fr 110px;gap:10px;margin-bottom:10px;">
      <div class="form-field"><label>封存檔案名稱</label><input id="arcCurName" type="text" value="${esc(defaultTitle)}" /></div>
      <div class="form-field"><label>年份</label><input id="arcCurYear" type="text" value="${esc(yr)}" /></div>
    </div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px;">
      <div class="form-field"><label>當屆主題</label><input id="arcCurTheme" type="text" value="${esc(proj.theme === "尚未命名主題" ? "" : (proj.theme || ""))}" placeholder="例：動物方城市" /></div>
      <div class="form-field"><label>場地</label><input id="arcCurVenue" type="text" value="${esc(proj.venue || "")}" /></div>
    </div>
    ${novelItems.length ? `
      <div style="border:1px solid var(--border,#E2E8F0);border-radius:10px;padding:10px 12px;margin-bottom:12px;background:var(--bg-soft,#F8FAFC);">
        <div style="font-size:12.5px;font-weight:700;margin-bottom:6px;">偵測到 ${novelItems.length} 個母庫尚未收錄的新關卡，是否一併收入資料母庫？</div>
        <div style="max-height:150px;overflow:auto;display:flex;flex-direction:column;gap:5px;">
          ${novelItems.map(it => `<label style="display:flex;align-items:center;gap:8px;font-size:12.5px;cursor:pointer;"><input type="checkbox" class="arc-novel-chk" value="${esc(it.uid)}" checked /><span>#${esc(it.spot || "")} ${esc(it.themeTitle || it.sourceName || "未命名")}</span></label>`).join("")}
        </div>
      </div>
    ` : ""}
    <label style="display:flex;align-items:center;gap:8px;font-size:13px;font-weight:600;margin-bottom:14px;cursor:pointer;">
      <input type="checkbox" id="arcClearAfter" checked />
      <span>封存後清空此工作區，準備下一屆籌備</span>
    </label>
    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="confirmArchiveCurrentOutdoor()">確認封存</button>
    </div>
  `;
  openModal("detailModal");
}
function confirmArchiveCurrentOutdoor() {
  const proj = getActiveProject();
  if (!proj) return;
  const name = (document.getElementById("arcCurName")?.value || "").trim() || proj.name;
  const yr = (document.getElementById("arcCurYear")?.value || "").trim() || String(new Date().getFullYear());
  const theme = (document.getElementById("arcCurTheme")?.value || "").trim() || proj.theme || "";
  const venue = (document.getElementById("arcCurVenue")?.value || "").trim() || proj.venue || "";
  const clearAfter = !!document.getElementById("arcClearAfter")?.checked;
  if (typeof pushUndoSnapshot === "function") pushUndoSnapshot(`封存至歷屆：${name}`);

  const snapshot = {
    id: "proj_arc_custom_" + Date.now(),
    eventType: proj.eventType,
    name,
    archiveDate: `${yr}-01-01`,
    eventDate: yr,
    theme,
    eventTag: yr,
    venue,
    sourceFile: "本機工作區封存",
    isCustomArchive: true,
    items: JSON.parse(JSON.stringify(proj.items || []))
  };
  const list = loadCustomArchives();
  list.unshift(snapshot);
  saveCustomArchives(list);

  const checkedUids = Array.from(document.querySelectorAll(".arc-novel-chk:checked")).map(el => el.value);
  let addedToMaster = 0;
  if (checkedUids.length) {
    const histTag = `${yr} ${arcTypeLabel(proj.eventType)}`;
    checkedUids.forEach(uid => {
      const it = (proj.items || []).find(x => x.uid === uid);
      if (!it) return;
      const gName = (it.themeTitle || it.sourceName || "").trim();
      if (!gName) return;
      const newId = getNextGameId("outdoor");
      customGames.push({
        id: newId, hub: "outdoor", name: gName, aliases: gName,
        category: it.category || "團隊合作", mode: it.mode || "單隊闖關",
        water: !!it.water, venue: venue || "音樂公園",
        duration: it.duration || "8–10分", format: "輪流挑戰",
        hosts: it.hostCount || "2", prep: "低",
        summary: (it.briefRule || it.steps || gName).slice(0, 120),
        rules: it.steps || it.briefRule || "", notes: it.notes || "",
        props: it.props || "", propTags: it.propTags || [],
        craft: "無", history: [histTag], mechanics: ["綜合互動"],
        eventTypes: [proj.eventType || "carnival"], isCustom: true
      });
      addedToMaster++;
    });
    if (addedToMaster > 0) saveCustomGames();
  }

  if (clearAfter) {
    proj.items = [];
    proj.theme = "尚未命名主題";
    saveProjects();
  }
  invalidateArcMatchCache();
  rebuildGames();
  closeModal("detailModal");
  renderPlanView();
  showToast(`已封存「${name}」至歷屆檔案庫${addedToMaster > 0 ? `，並同步收錄 ${addedToMaster} 款新遊戲進母庫` : ""}`);
}
function exportArchivedEventCsv(evId) {
  const ev = getAllArchivedEvents().find(e => e.id === evId);
  if (!ev) return;
  const headers = ["點位", "關卡名稱", "賽制", "規模", "用水", "關主角色", "主關主", "配搭關主", "負責人", "停留時間", "簡述規則", "詳細規則", "關主台詞", "所需道具", "計分與備註"];
  const escCsv = v => '"' + String(v == null ? "" : v).replace(/"/g, '""') + '"';
  const rows = [headers.map(escCsv).join(",")];
  (ev.items || []).forEach(it => {
    rows.push([
      it.spot || "",
      it.themeTitle || it.sourceName || "",
      it.mode || "",
      it.stationScale || "",
      it.water ? "是" : "否",
      it.hostTitle || "",
      it.host || "",
      it.cohost || "",
      it.ideaOwner || "",
      it.duration || "",
      it.briefRule || "",
      it.steps || "",
      it.script || "",
      it.props || "",
      it.notes || ""
    ].map(escCsv).join(","));
  });
  const blob = new Blob(["\uFEFF" + rows.join("\n")], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `${ev.name || ev.id}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}
async function deleteCustomArchiveEvent(evId) {
  const list = loadCustomArchives();
  const target = list.find(e => e.id === evId);
  if (!target) return;
  if (!await uiConfirm(`確定要移除自行匯入的歷屆檔案「${target.name}」嗎？`)) return;
  const next = list.filter(e => e.id !== evId);
  saveCustomArchives(next);
  if (arcSelectedId === evId) arcSelectedId = "";
  renderArchivesHub();
  showToast(`已移除「${target.name}」`);
}
function toggleArcImpModeUI() {
  const mode = document.getElementById("arcImpMode")?.value || "new";
  const newBox = document.getElementById("arcImpNewFields");
  const mergeBox = document.getElementById("arcImpMergeFields");
  if (newBox) newBox.style.display = mode === "new" ? "block" : "none";
  if (mergeBox) mergeBox.style.display = mode === "merge" ? "block" : "none";
}
function onArcImpTypeChange() {
  const et = document.getElementById("arcImpType")?.value || "hooray";
  const venueEl = document.getElementById("arcImpVenue");
  const nameEl = document.getElementById("arcImpName");
  const defaultVenues = {
    hooray: "營地大草地",
    spring_carnival: "音樂公園",
    autumn_carnival: "音樂公園",
    bigday: "教會主會堂",
    escape: "教會教室"
  };
  const placeholders = {
    hooray: "例：2022 HOORAY（星際大戰）",
    spring_carnival: "例：2022 春日嘉年華（童話世界）",
    autumn_carnival: "例：2022 秋日嘉年華（復古夜市）",
    bigday: "例：2025 BIG DAY（聖誕特企）",
    escape: "例：2022 密室逃脫（古堡之謎）"
  };
  if (venueEl) venueEl.value = defaultVenues[et] || "音樂公園";
  if (nameEl) nameEl.placeholder = placeholders[et] || "輸入活動名稱／主題";
}
function onArcImpTargetChange() {
  const tid = document.getElementById("arcImpTargetId")?.value || "";
  const ev = getAllArchivedEvents().find(e => e.id === tid);
  const srcEl = document.getElementById("arcImpSourceFile");
  const urlEl = document.getElementById("arcImpDriveUrl");
  if (srcEl) srcEl.value = (ev && ev.sourceFile) ? ev.sourceFile : "";
  if (urlEl) urlEl.value = (ev && ev.driveUrl) ? ev.driveUrl : "";
}
function openArchiveImportModal(targetEvId) {
  const body = document.getElementById("detailModalBody");
  if (!body) return;
  const allEvents = getAllArchivedEvents();
  const isMerge = !!targetEvId;
  const initEv = allEvents.find(e => e.id === targetEvId) || allEvents[0] || null;
  body.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;">
      <h2 style="margin:0;font-size:18px;">${isMerge ? "補充匯入資料＆原檔來源" : "匯入／補充歷屆活動資料"}</h2>
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')" style="padding:4px 10px;">✕</button>
    </div>
    <p style="font-size:13px;color:var(--muted);margin:0 0 12px;line-height:1.55;">
      支援 <strong>HOORAY、春秋嘉年華、BIG DAY、密室逃脫</strong>。可直接從 <strong>Excel／Google 試算表複製貼上</strong>或上傳 <strong>CSV</strong>，系統會自動辨識欄位並比對同名項目補齊空白；也可單獨補充或更新「原檔來源名稱與雲端連結」。
    </p>
    <div class="form-field" style="margin-bottom:10px;">
      <label>匯入方式</label>
      <select id="arcImpMode" onchange="toggleArcImpModeUI()">
        <option value="merge" ${isMerge ? "selected" : ""}>補充整合進既有屆別（自動比對去重、補齊欄位與原檔來源）</option>
        <option value="new" ${!isMerge ? "selected" : ""}>建立全新一屆歷屆檔案（含 BIG DAY／密室逃脫）</option>
      </select>
    </div>
    <div id="arcImpMergeFields" style="display:${isMerge ? "block" : "none"};margin-bottom:10px;">
      <div class="form-field" style="margin-bottom:8px;">
        <label>選擇要補充整合的歷屆活動</label>
        <select id="arcImpTargetId" onchange="onArcImpTargetChange()">
          ${allEvents.map(ev => `<option value="${esc(ev.id)}" ${ev.id === targetEvId ? "selected" : ""}>[${esc(arcTypeLabel(ev.eventType))}] ${esc(ev.name)}（目前 ${(ev.items||[]).length} 筆）</option>`).join("")}
        </select>
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
        <div class="form-field">
          <label>原檔來源名稱（選填）</label>
          <input id="arcImpSourceFile" type="text" value="${esc(initEv && initEv.sourceFile ? initEv.sourceFile : "")}" placeholder="例：2023 春日嘉年華闖關總表.xlsx" />
        </div>
        <div class="form-field">
          <label>原檔來源連結（Google 試算表／雲端資料夾）</label>
          <input id="arcImpDriveUrl" type="url" value="${esc(initEv && initEv.driveUrl ? initEv.driveUrl : "")}" placeholder="https://docs.google.com/..." />
        </div>
      </div>
    </div>
    <div id="arcImpNewFields" style="display:${!isMerge ? "block" : "none"};margin-bottom:10px;">
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:8px;">
        <div class="form-field"><label>活動年份</label><input id="arcImpYear" type="text" value="2025" placeholder="例：2025" /></div>
        <div class="form-field"><label>活動類別</label>
          <select id="arcImpType" onchange="onArcImpTypeChange()">
            <option value="hooray">HOORAY</option>
            <option value="spring_carnival">春日嘉年華</option>
            <option value="autumn_carnival">秋日嘉年華</option>
            <option value="bigday">BIG DAY</option>
            <option value="escape">密室逃脫</option>
          </select>
        </div>
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:8px;">
        <div class="form-field"><label>活動名稱／主題</label><input id="arcImpName" type="text" placeholder="例：2025 HOORAY（星際大戰）" /></div>
        <div class="form-field"><label>場地</label><input id="arcImpVenue" type="text" value="營地大草地" /></div>
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
        <div class="form-field">
          <label>原檔來源名稱（選填）</label>
          <input id="arcImpNewSourceFile" type="text" placeholder="例：2025 BIG DAY 總表.xlsx" />
        </div>
        <div class="form-field">
          <label>原檔來源連結（Google 試算表／雲端資料夾）</label>
          <input id="arcImpNewDriveUrl" type="url" placeholder="https://docs.google.com/..." />
        </div>
      </div>
    </div>
    <div class="form-field" style="margin-bottom:10px;">
      <label>方式一：直接從 Excel／Google 試算表複製貼上（含標題列）</label>
      <textarea id="arcImpPaste" style="min-height:105px;font-family:monospace;font-size:12.5px;" placeholder="在 Excel 或 Google 試算表框選含標題列的多列資料，按 Cmd+C 複製後貼在這裡..."></textarea>
    </div>
    <div class="form-field" style="margin-bottom:14px;">
      <label>方式二：或選擇 CSV 檔案（若上方已貼上文字則優先使用貼上內容）</label>
      <input id="arcImpFile" type="file" accept=".csv,text/csv" />
    </div>
    <div style="display:flex;justify-content:flex-end;gap:8px;">
      <button type="button" class="btn btn-outline" onclick="closeModal('detailModal')">取消</button>
      <button type="button" class="btn btn-primary" onclick="handleArchiveCsvImport()">確認匯入整合</button>
    </div>
  `;
  openModal("detailModal");
}
function parseSimpleCsv(text) {
  const rows = [];
  let row = [], cur = "", inQ = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i], nxt = text[i + 1];
    if (inQ) {
      if (ch === '"' && nxt === '"') { cur += '"'; i++; }
      else if (ch === '"') inQ = false;
      else cur += ch;
    } else {
      if (ch === '"') inQ = true;
      else if (ch === ',') { row.push(cur.trim()); cur = ""; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && nxt === '\n') i++;
        row.push(cur.trim());
        if (row.some(c => c !== "")) rows.push(row);
        row = []; cur = "";
      } else cur += ch;
    }
  }
  if (cur.length || row.length) {
    row.push(cur.trim());
    if (row.some(c => c !== "")) rows.push(row);
  }
  return rows;
}
function parseArchiveRowsToItems(rows) {
  if (!rows || rows.length < 2) return [];
  const hdr = rows[0].map(h => String(h || "").trim());
  const findCol = keys => hdr.findIndex(h => keys.some(k => h.includes(k)));
  const cSpot = findCol(["點位", "編號", "關卡編號", "段次", "順序", "題號", "謎題編號"]);
  const cTitle = findCol(["關卡名", "關卡名稱", "遊戲名稱", "節目名稱", "橋段", "謎題名稱", "機關名稱", "線索", "項目", "名稱", "標題"]);
  const cMode = findCol(["賽制", "性質", "路線", "主支線", "類型", "分類"]);
  const cRole = findCol(["角色", "關主名詞", "稱號", "NPC", "舞台位置"]);
  const cHost = findCol(["主關主", "關主", "主持人", "主責", "帶領"]);
  const cCohost = findCol(["配搭", "搭檔", "音控", "PPT", "場控", "協助"]);
  const cOwner = findCol(["負責人", "發想", "設計者", "窗口"]);
  const cBrief = findCol(["簡易規則", "簡述", "摘要"]);
  const cRules = findCol(["詳細規則", "遊戲規則", "執行步驟", "規則", "流程", "內容", "解法", "答案", "機制"]);
  const cScript = findCol(["台詞", "劇本", "主持詞", "提示"]);
  const cProps = findCol(["道具", "器材", "物資", "密碼鎖"]);
  const cNotes = findCol(["計分", "分數", "備註", "筆記", "佈置", "場復", "檢討", "注意"]);
  const cTime = findCol(["時間", "時段", "分鐘"]);
  const items = [];
  const baseTs = Date.now();
  for (let r = 1; r < rows.length; r++) {
    const cols = rows[r];
    const title = (cTitle >= 0 ? (cols[cTitle] || "") : (cols[1] || cols[0] || "")).trim();
    if (!title) continue;
    const rules = (cRules >= 0 ? (cols[cRules] || "") : "").trim();
    const brief = (cBrief >= 0 ? (cols[cBrief] || "") : rules.slice(0, 100)).trim();
    const props = (cProps >= 0 ? (cols[cProps] || "") : "").trim();
    items.push({
      uid: "arc_sup_" + baseTs + "_" + r,
      spot: cSpot >= 0 && cols[cSpot] ? String(cols[cSpot]).trim() : String(items.length + 1),
      themeTitle: title,
      sourceName: title,
      mode: cMode >= 0 && cols[cMode] ? String(cols[cMode]).trim() : "",
      hostTitle: cRole >= 0 ? String(cols[cRole] || "").trim() : "",
      host: cHost >= 0 ? String(cols[cHost] || "").trim() : "",
      cohost: cCohost >= 0 ? String(cols[cCohost] || "").trim() : "",
      ideaOwner: cOwner >= 0 ? String(cols[cOwner] || "").trim() : "",
      briefRule: brief,
      steps: rules || brief,
      script: cScript >= 0 ? String(cols[cScript] || "").trim() : "",
      props: props,
      notes: cNotes >= 0 ? String(cols[cNotes] || "").trim() : "",
      duration: cTime >= 0 ? String(cols[cTime] || "").trim() : "",
      water: /水球|水桶|臉盆|喝水|肥皂水|海綿|潑水/.test(title + rules + props)
    });
  }
  return items;
}
async function resetArchiveSupplement(evId) {
  const patches = loadArchivePatches();
  if (!patches[evId]) return;
  if (!await uiConfirm("確定要還原此屆別的補充匯入資料與原檔來源修改，回到原始內建檔案嗎？")) return;
  delete patches[evId];
  saveArchivePatches(patches);
  renderArchivesHub();
  showToast("已還原為原始歷屆檔案");
}
function commitArchiveImportRows(rows, sourceLabel) {
  const mode = document.getElementById("arcImpMode")?.value || "new";
  const items = parseArchiveRowsToItems(rows);
  if (mode === "merge") {
    const targetId = document.getElementById("arcImpTargetId")?.value || "";
    const targetEv = getAllArchivedEvents().find(e => e.id === targetId);
    if (!targetEv) { showToast("找不到目標歷屆活動"); return; }
    const driveUrl = (document.getElementById("arcImpDriveUrl")?.value || "").trim();
    const srcFileInput = (document.getElementById("arcImpSourceFile")?.value || "").trim();
    const srcChanged = srcFileInput && srcFileInput !== (targetEv.sourceFile || "");
    const urlChanged = driveUrl && driveUrl !== (targetEv.driveUrl || "");
    if (!items.length && !urlChanged && !srcChanged) {
      showToast("請貼上表格資料、上傳 CSV，或填寫新的原檔來源名稱／連結");
      return;
    }
    const existingKeys = new Set((targetEv.items || []).map(it => normGameKey(it.themeTitle || it.sourceName)).filter(k => k.length >= 2));
    let newCnt = 0, updCnt = 0;
    items.forEach(it => {
      const k = normGameKey(it.themeTitle || it.sourceName);
      if (k.length >= 2 && existingKeys.has(k)) updCnt++;
      else newCnt++;
    });
    const patches = loadArchivePatches();
    const prev = patches[targetId] || { extraItems: [] };
    if (!Array.isArray(prev.extraItems)) prev.extraItems = [];
    prev.extraItems.push(...items);
    if (driveUrl) prev.driveUrl = driveUrl;
    if (srcFileInput) prev.sourceFile = srcFileInput;
    else if (sourceLabel && sourceLabel !== "雲端連結補充" && !prev.sourceFile) prev.sourceFile = sourceLabel;
    patches[targetId] = prev;
    saveArchivePatches(patches);
    arcSelectedId = targetId;
    closeModal("detailModal");
    renderArchivesHub();
    const parts = [];
    if (newCnt) parts.push(`新增 ${newCnt} 筆`);
    if (updCnt) parts.push(`補齊更新 ${updCnt} 筆`);
    if (urlChanged || srcChanged) parts.push("更新原檔來源");
    showToast(`已補充整合進「${targetEv.name}」（${parts.join("、")}）`);
    return;
  }
  const yr = (document.getElementById("arcImpYear")?.value || "").trim() || String(new Date().getFullYear());
  const et = document.getElementById("arcImpType")?.value || "hooray";
  const nameInput = (document.getElementById("arcImpName")?.value || "").trim();
  const venueDefault = et === "hooray" ? "營地大草地" : (et === "bigday" ? "教會主會堂" : (et === "escape" ? "教會教室" : "音樂公園"));
  const venue = (document.getElementById("arcImpVenue")?.value || "").trim() || venueDefault;
  const newDriveUrl = (document.getElementById("arcImpNewDriveUrl")?.value || "").trim();
  const newSourceFile = (document.getElementById("arcImpNewSourceFile")?.value || "").trim() || sourceLabel;
  if (!items.length && !newDriveUrl) {
    showToast("請貼上表格資料、上傳 CSV，或至少填入原檔來源連結");
    return;
  }
  const newEv = {
    id: "proj_arc_custom_" + Date.now(),
    eventType: et,
    name: nameInput || `${yr} ${arcTypeLabel(et)}`,
    archiveDate: `${yr}-01-01`,
    eventDate: yr,
    theme: nameInput || newSourceFile || `${yr} ${arcTypeLabel(et)}`,
    eventTag: yr,
    venue: venue,
    sourceFile: newSourceFile,
    driveUrl: newDriveUrl,
    isCustomArchive: true,
    items: items
  };
  const list = loadCustomArchives();
  list.unshift(newEv);
  saveCustomArchives(list);
  arcSelectedId = newEv.id;
  arcCategoryFilter = "all";
  closeModal("detailModal");
  renderArchivesHub();
  showToast(`已建立「${newEv.name}」（${items.length} 筆${newDriveUrl ? "，已附原檔連結" : ""}）`);
}
function handleArchiveCsvImport() {
  const pasted = (document.getElementById("arcImpPaste")?.value || "").trim();
  if (pasted) {
    const rows = pasted.includes("\t") ? parseQuotedTSV(pasted) : parseSimpleCsv(pasted);
    commitArchiveImportRows(rows, "試算表貼上匯入");
    return;
  }
  const fileInput = document.getElementById("arcImpFile");
  if (fileInput && fileInput.files && fileInput.files[0]) {
    const file = fileInput.files[0];
    const reader = new FileReader();
    reader.onload = () => {
      const text = String(reader.result || "").replace(/^\uFEFF/, "");
      commitArchiveImportRows(parseSimpleCsv(text), file.name);
    };
    reader.readAsText(file, "utf-8");
    return;
  }
  const mode = document.getElementById("arcImpMode")?.value || "new";
  if (mode === "merge") {
    const driveUrl = (document.getElementById("arcImpDriveUrl")?.value || "").trim();
    const srcFile = (document.getElementById("arcImpSourceFile")?.value || "").trim();
    if (driveUrl || srcFile) {
      commitArchiveImportRows([], "雲端連結補充");
      return;
    }
  } else {
    const newDriveUrl = (document.getElementById("arcImpNewDriveUrl")?.value || "").trim();
    if (newDriveUrl) {
      commitArchiveImportRows([], "雲端原檔登錄");
      return;
    }
  }
  showToast("請貼上 Excel／試算表內容、選擇 CSV 檔，或填入原檔來源連結");
}

function renderArcStationCard(ev, st, showEventBadge) {
  const title = st.themeTitle || st.sourceName || "未命名項目";
  const fullRules = st.steps || st.briefRule || "";
  const shortRules = st.briefRule || (fullRules.length > 120 ? fullRules.slice(0, 120) + "…" : fullRules);
  const isLong = fullRules.length > shortRules.length + 10 || (st.script && st.script.length > 0);
  const isExpanded = arcExpandedUids.has(st.uid);
  const isOutdoor = ev.eventType !== "bigday" && ev.eventType !== "escape";
  const hostBits = [];
  if (st.hostTitle) hostBits.push(`角色：${st.hostTitle}`);
  if (st.host) hostBits.push(`${ev.eventType === "bigday" ? "主持" : "關主"}：${st.host}`);
  if (st.cohost) hostBits.push(`配搭：${st.cohost}`);
  if (st.ideaOwner) hostBits.push(`負責：${st.ideaOwner}`);
  if (st.duration) hostBits.push(`時間：${st.duration}`);
  return `
    <div class="arc-station-row">
      <div class="arc-spot-badge">#${esc(st.spot || "—")}</div>
      <div>
        <div class="arc-st-title">
          ${showEventBadge ? `<span class="arc-type-tag ${esc(ev.eventType || "hooray")}">${esc(ev.eventTag || (ev.archiveDate || "").slice(0, 4))} ${esc(arcTypeLabel(ev.eventType))}</span>` : ""}
          <span>${esc(title)}</span>
          ${st.mode ? `<span class="arc-badge">${esc(st.mode)}</span>` : ""}
          ${st.stationScale && st.stationScale !== "一般關" ? `<span class="arc-badge trial">${esc(st.stationScale)}</span>` : ""}
          ${st.water ? `<span class="arc-badge water">用水關</span>` : ""}
        </div>
        ${hostBits.length ? `<div class="arc-st-sub">${esc(hostBits.join(" ｜ "))}</div>` : ""}
        ${(isExpanded ? fullRules : shortRules) ? `<div class="arc-st-rule">${esc(isExpanded ? fullRules : shortRules)}</div>` : ""}
        ${isExpanded && st.script ? `<div class="arc-st-notes"><strong>${ev.eventType === "escape" ? "線索／提示：" : "台詞／劇本："}</strong>${esc(st.script)}</div>` : ""}
        ${isLong ? `<button type="button" class="arc-expand-btn" onclick="toggleArcExpand('${escJs(st.uid)}')">${isExpanded ? "收合完整內容 ▲" : "展開完整內容 ▼"}</button>` : ""}
      </div>
      <div>
        ${st.props ? `<div class="arc-st-props-lbl">所需道具</div><div class="arc-st-props">${esc(st.props)}</div>` : `<div class="arc-st-props-lbl">所需道具</div><div class="arc-st-sub">未填寫</div>`}
        ${st.notes ? `<div class="arc-st-notes">${esc(st.notes)}</div>` : ""}
      </div>
      <div class="arc-st-actions">
        ${(() => {
          if (st.category === "流程總檔" || st.category === "場控檢討") return "";
          if (!isOutdoor) {
            return `<button type="button" class="arc-btn arc-write-only" onclick="openArchiveToMasterModal('${escJs(ev.id)}','${escJs(st.uid)}')" title="收入${esc(arcTypeLabel(ev.eventType))}母庫">收錄進母庫</button>`;
          }
          const m = findMasterMatchForArchived(st);
          const badge = m
            ? `<button type="button" class="arc-master-badge" onclick="openDetail('${escJs(m.id)}')" title="點擊查看資料母庫：${esc(m.name)}">已在母庫 ${esc(m.id)}</button>`
            : `<button type="button" class="arc-btn arc-write-only" onclick="openArchiveToMasterModal('${escJs(ev.id)}','${escJs(st.uid)}')" title="將此關卡去年度化後收入資料母庫">收錄進母庫</button>`;
          return badge + `<button type="button" class="arc-btn arc-write-only" onclick="copyArchivedStationToActive('${escJs(ev.id)}','${escJs(st.uid)}')" title="將此關卡加入目前嘉年華／HOORAY 企劃">＋ 加入企劃</button>`;
        })()}
      </div>
    </div>
  `;
}

function renderArchivesHub(preserveSearchFocus) {
  if (!ARCHIVED_OUTDOOR_PROJECTS.length && EXTERNAL_ARCHIVE_MANIFEST && !EXTERNAL_ARCHIVE_MANIFEST.startsWith("__")) {
    ensureExternalArchivesLoaded();
  }
  const container = document.getElementById("archivesContainer");
  if (!container) return;
  let selStart = null, selEnd = null;
  if (preserveSearchFocus) {
    const prev = document.getElementById("arcSearchInput");
    if (prev && document.activeElement === prev) {
      selStart = prev.selectionStart;
      selEnd = prev.selectionEnd;
    }
  }
  const allEvents = getAllArchivedEvents();
  const totalStations = allEvents.reduce((acc, ev) => acc + (ev.items ? ev.items.length : 0), 0);
  const hoorayCnt = allEvents.filter(e => e.eventType === "hooray").length;
  const springCnt = allEvents.filter(e => e.eventType === "spring_carnival").length;
  const autumnCnt = allEvents.filter(e => e.eventType === "autumn_carnival").length;
  const bigdayCnt = allEvents.filter(e => e.eventType === "bigday").length;
  const escapeCnt = allEvents.filter(e => e.eventType === "escape").length;
  const withSourceCnt = allEvents.filter(e => e.driveUrl).length;

  const filteredEvents = allEvents.filter(ev => arcCategoryFilter === "all" || ev.eventType === arcCategoryFilter);
  if (!filteredEvents.some(e => e.id === arcSelectedId)) {
    arcSelectedId = filteredEvents.length ? filteredEvents[0].id : "";
  }

  const q = arcSearchQuery.trim().toLowerCase();
  const isCrossSearch = q.length > 0 || arcWaterOnly;

  let bodyHtml = "";
  if (typeof isLoadingExternalArchives !== "undefined" && isLoadingExternalArchives && !allEvents.length) {
    const skelCards = Array.from({ length: 6 }).map(() => `
      <div class="arc-skel-card" aria-hidden="true">
        <div class="arc-skel-line arc-skel-pill"></div>
        <div class="arc-skel-line arc-skel-title"></div>
        <div class="arc-skel-line arc-skel-meta"></div>
      </div>
    `).join("");
    bodyHtml = `<div class="arc-skel-grid" role="status" aria-busy="true" aria-label="正在載入歷屆檔案庫">${skelCards}</div>`;
  } else if (isCrossSearch) {
    const matches = [];
    filteredEvents.forEach(ev => {
      (ev.items || []).forEach(st => {
        if (arcWaterOnly && !st.water) return;
        if (q) {
          const hay = [
            ev.name, ev.theme, ev.eventTag, ev.sourceFile,
            st.themeTitle, st.sourceName, st.briefRule, st.steps,
            st.props, st.hostTitle, st.host, st.cohost, st.ideaOwner, st.script, st.notes
          ].join(" ").toLowerCase();
          if (!hay.includes(q)) return;
        }
        matches.push({ ev, st });
      });
    });
    bodyHtml = `
      <div class="arc-detail-card">
        <div class="arc-detail-hdr">
          <div>
            <h3 class="arc-detail-title">跨屆搜尋結果（共 ${matches.length} 筆）</h3>
            <div class="arc-detail-meta">
              <span>範圍：${arcCategoryFilter === "all" ? "全部歷屆" : arcTypeLabel(arcCategoryFilter)}${arcWaterOnly ? " ・ 僅看用水關" : ""}${q ? ` ・ 關鍵字「${esc(arcSearchQuery.trim())}」` : ""}</span>
            </div>
          </div>
          <div class="arc-detail-actions">
            <button type="button" class="arc-btn" onclick="arcWaterOnly=false;clearArcSearch();">回到各屆瀏覽</button>
          </div>
        </div>
        <div class="arc-station-list">
          ${matches.length
            ? matches.map(m => renderArcStationCard(m.ev, m.st, true)).join("")
            : `<div style="padding:36px 20px;text-align:center;color:var(--muted);font-size:14px;">沒有找到符合條件的歷屆項目，試試換個關鍵字或取消篩選。</div>`}
        </div>
      </div>
    `;
  } else {
    const curEv = filteredEvents.find(e => e.id === arcSelectedId) || filteredEvents[0];
    const renderCardBtn = ev => {
      const yr = ev.eventTag || (ev.archiveDate || "").slice(0, 4) || "歷屆";
      const stCnt = (ev.items || []).length;
      const wCnt = (ev.items || []).filter(i => i.water).length;
      const unit = (ev.eventType === "bigday" || ev.eventType === "escape") ? "筆" : "關";
      return `
        <button type="button" class="arc-ev-card ${curEv && curEv.id === ev.id ? "active" : ""}" onclick="selectArcEvent('${escJs(ev.id)}')">
          <div class="arc-ev-top">
            <span class="arc-type-tag ${esc(ev.eventType || "hooray")}">${esc(yr)} ${esc(arcTypeLabel(ev.eventType))}</span>
            <span class="arc-ev-cnt">${stCnt} ${unit}</span>
          </div>
          <div class="arc-ev-name">${esc(ev.name)}</div>
          <div class="arc-ev-meta">
            <span>${esc(ev.venue || "")}</span>
            ${wCnt > 0 ? `<span>・ 用水 ${wCnt} 關</span>` : ""}
            ${ev.driveUrl ? `<span>・ 含原檔連結</span>` : ""}
          </div>
        </button>
      `;
    };
    const CAT_ORDER = ["hooray", "spring_carnival", "autumn_carnival", "bigday", "escape"];
    let cardsHtml = "";
    if (arcCategoryFilter === "all") {
      const groups = [];
      CAT_ORDER.forEach(et => {
        const list = filteredEvents.filter(e => e.eventType === et);
        if (list.length) groups.push({ et, label: arcTypeLabel(et), list });
      });
      const others = filteredEvents.filter(e => !CAT_ORDER.includes(e.eventType));
      if (others.length) groups.push({ et: "other", label: "其他歷屆", list: others });
      cardsHtml = groups.map(g => `
        <div class="arc-cat-group">
          <div class="arc-cat-group-hdr">
            <span class="arc-type-tag ${esc(g.et)}">${esc(g.label)}</span>
            <span class="arc-cat-group-cnt">${g.list.length} 屆</span>
          </div>
          <div class="arc-events-grid">
            ${g.list.map(renderCardBtn).join("")}
          </div>
        </div>
      `).join("");
    } else {
      cardsHtml = `<div class="arc-events-grid">${filteredEvents.map(renderCardBtn).join("")}</div>`;
    }
    const isCurOutdoor = curEv && curEv.eventType !== "bigday" && curEv.eventType !== "escape";
    const curUnit = isCurOutdoor ? "關" : "筆";
    const detailHtml = curEv ? `
      <div class="arc-detail-card">
        <div class="arc-detail-hdr">
          <div>
            <h3 class="arc-detail-title">${esc(curEv.name)}</h3>
            <div class="arc-detail-meta">
              <span>主題：${esc(curEv.theme || "—")}</span>
              <span>場地：${esc(curEv.venue || "—")}</span>
              <span>共 ${(curEv.items || []).length} ${curUnit}${isCurOutdoor ? `（用水 ${(curEv.items || []).filter(i => i.water).length} 關）` : ""}</span>
              ${curEv.sourceFile ? `<span>原檔來源：${esc(curEv.sourceFile)}</span>` : ""}
            </div>
          </div>
          <div class="arc-detail-actions">
            <button type="button" class="arc-btn arc-btn-primary arc-write-only" onclick="openArchiveImportModal('${escJs(curEv.id)}')">＋ 補充匯入／原檔來源</button>
            ${isCurOutdoor
              ? `<button type="button" class="arc-btn arc-write-only" onclick="cloneArchivedEventToPlan('${escJs(curEv.id)}')">帶入當年度工作區</button>`
              : (curEv.sourceProjectId ? `<button type="button" class="arc-btn" onclick="jumpToSourceHubProject('${escJs(curEv.eventType)}','${escJs(curEv.sourceProjectId)}')">前往${esc(arcTypeLabel(curEv.eventType))}館 ↗</button>` : "")}
            ${curEv.driveUrl ? `<a class="arc-btn" href="${esc(safeHref(curEv.driveUrl))}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;">開啟原檔來源 ↗</a>` : ""}
            <button type="button" class="arc-btn" onclick="exportArchivedEventCsv('${escJs(curEv.id)}')">匯出 CSV</button>
            ${curEv._hasSupplement ? `<button type="button" class="arc-btn arc-write-only" onclick="resetArchiveSupplement('${escJs(curEv.id)}')" style="color:var(--warn-fg);">還原補充</button>` : ""}
            ${curEv.isCustomArchive ? `<button type="button" class="arc-btn arc-write-only" onclick="deleteCustomArchiveEvent('${escJs(curEv.id)}')" style="color:var(--danger-fg);">移除</button>` : ""}
          </div>
        </div>
        <div class="arc-station-list">
          ${(curEv.items || []).length
            ? (curEv.items || []).map(st => renderArcStationCard(curEv, st, false)).join("")
            : `<div style="padding:32px 20px;text-align:center;color:var(--muted);font-size:13.5px;">目前尚未匯入明細資料，可點右上方「＋ 補充匯入／原檔來源」從 Excel／Google 試算表貼上或上傳 CSV。</div>`}
        </div>
      </div>
    ` : `<div style="padding:36px 20px;text-align:center;color:var(--muted);">此分類目前沒有歷屆檔案。</div>`;
    bodyHtml = cardsHtml + detailHtml;
  }

  container.innerHTML = `
    <div class="arc-shell">
      <div class="arc-hero">
        <div>
          <h2 class="arc-hero-title">歷屆活動檔案庫（2017–2026）</h2>
          <p class="arc-hero-sub">收錄歷年 HOORAY、春秋嘉年華、BIG DAY 與密室逃脫的原始資料與雲端原檔來源；支援跨屆檢索、從 Excel／試算表補充匯入整合，並可將大地關卡直接帶入當年度工作區。</p>
        </div>
        <div class="arc-kpi-row">
          <div class="arc-kpi"><div class="arc-kpi-val">${allEvents.length} 屆</div><div class="arc-kpi-lbl">歷屆存檔</div></div>
          <div class="arc-kpi"><div class="arc-kpi-val">${totalStations} 筆</div><div class="arc-kpi-lbl">收錄項目總數</div></div>
          <div class="arc-kpi"><div class="arc-kpi-val">${withSourceCnt} 份</div><div class="arc-kpi-lbl">附原檔連結</div></div>
        </div>
      </div>
      <div class="arc-toolbar">
        <div class="arc-search-wrap">
          <input id="arcSearchInput" class="arc-search-input" type="search" value="${esc(arcSearchQuery)}"
            placeholder="跨屆搜尋關卡名、BIG DAY 節目、密室謎題、道具、台詞或原檔名..."
            oninput="onArcSearchInput(this.value)" />
          ${arcSearchQuery ? `<button type="button" class="arc-search-clear" onclick="clearArcSearch()" aria-label="清除搜尋">✕</button>` : ""}
        </div>
        <div class="arc-chips">
          <button type="button" class="arc-chip ${arcCategoryFilter === "all" ? "active" : ""}" onclick="setArcCategory('all')">全部 (${allEvents.length})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "hooray" ? "active" : ""}" onclick="setArcCategory('hooray')">HOORAY (${hoorayCnt})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "spring_carnival" ? "active" : ""}" onclick="setArcCategory('spring_carnival')">春日嘉年華 (${springCnt})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "autumn_carnival" ? "active" : ""}" onclick="setArcCategory('autumn_carnival')">秋日嘉年華 (${autumnCnt})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "bigday" ? "active" : ""}" onclick="setArcCategory('bigday')">BIG DAY (${bigdayCnt})</button>
          <button type="button" class="arc-chip ${arcCategoryFilter === "escape" ? "active" : ""}" onclick="setArcCategory('escape')">密室逃脫 (${escapeCnt})</button>
          <button type="button" class="arc-chip ${arcWaterOnly ? "active" : ""}" onclick="toggleArcWaterOnly()">僅看用水關</button>
        </div>
      </div>
      ${bodyHtml}
    </div>
  `;

  if (preserveSearchFocus && selStart !== null) {
    const inp = document.getElementById("arcSearchInput");
    if (inp) {
      inp.focus();
      try { inp.setSelectionRange(selStart, selEnd); } catch (e) { console.warn("[activity-db]", e); }
    }
  }
}

function renderMeetingsArchive() {
  const box = document.getElementById("meetingsArchiveContainer");
  if (!box) return;
  const statsEl = document.getElementById("headerStats");
  if (statsEl && activeHub === "meetings") statsEl.textContent = `會議記錄 ${meetingArchive.length} 篇`;

  const list = getFilteredArchiveMeetings();
  if (!list.some(x => x.id === activeArchiveMeetingId)) {
    activeArchiveMeetingId = list[0] ? list[0].id : "";
  }
  const active = list.find(x => x.id === activeArchiveMeetingId) || null;
  const catCls = c => "c-" + String(c || "").replace(/\s+/g, "");

  box.innerHTML = `
    <div class="ma-hero">
      <div>
        <h2>會議記錄總庫（共 ${meetingArchive.length} 篇）</h2>
        <p>所有在嘉年華／HOORAY「③ 會議記錄」或「散會功課產生器」儲存的內容都會自動同步到這裡；也可以直接新增 BIG DAY、密室逃脫或組務例會紀錄，跨年度一次搜尋。</p>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button type="button" class="btn-primary" onclick="addArchiveMeetingRecord()">＋ 新增會議記錄</button>
        <button type="button" class="reset-btn" onclick="openMeetingExportModal()">選擇匯出</button>
      </div>
    </div>

    <div class="ma-toolbar">
      <input type="text" class="ma-search" placeholder="搜尋會議標題、決議關鍵字（如：終界之眼、雨備、預算、史蒂芬）..." value="${esc(maSearchQuery)}" oninput="setMaSearch(this.value)" />
      ${MEETING_CATS.map(c => `<button type="button" class="ma-cat-chip ${maFilterCat === c ? "active" : ""}" onclick="setMaCategory('${c}')">${c}</button>`).join("")}
    </div>

    <div class="ma-layout">
      <div class="ma-list">
        ${list.length ? list.map(m => `
          <button type="button" class="ma-item ${m.id === activeArchiveMeetingId ? "active" : ""}" onclick="selectArchiveMeeting('${escJs(m.id)}')">
            <div class="ma-item-top">
              <span class="ma-badge ${catCls(m.category)}">${esc(m.category || "組務例會")}</span>
              <span class="ma-date">${esc(m.date || "")}</span>
            </div>
            <div class="ma-title">${esc(m.title || "未命名會議記錄")}</div>
            <div class="ma-sub">${esc(m.projectName || m.attendees || "點擊檢視與編輯內容")}</div>
          </button>
        `).join("") : `<div class="ma-editor" style="text-align:center;color:var(--muted);">找不到符合條件的會議記錄，可清除搜尋或點「＋ 新增會議記錄」。</div>`}
      </div>

      <div class="ma-editor">
        ${active ? `
          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:12px;">
            <div style="font-size:12px;color:var(--muted);font-weight:700;">
              ${active.sourceMeetingId ? "已與專案「③ 會議記錄」自動連動" : "獨立存檔紀錄"}
            </div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;">
              ${active.formUrl ? `<a class="reset-btn" style="text-decoration:none;color:var(--primary);background:var(--primary-light);" href="${esc(safeHref(active.formUrl))}" target="_blank" rel="noopener noreferrer">開啟外部文件／表單</a>` : ""}
              <button type="button" class="reset-btn" onclick="copyArchiveMeetingText('${escJs(active.id)}')">複製整篇（貼 LINE）</button>
              <button type="button" class="reset-btn" onclick="exportSingleArchiveMeetingCSV('${escJs(active.id)}')">匯出此篇 CSV</button>
              <button type="button" class="reset-btn" onclick="printArchiveMeetings(['${escJs(active.id)}'])">列印／存 PDF</button>
              <button type="button" class="reset-btn" style="color:var(--danger-fg);" onclick="deleteArchiveMeeting('${escJs(active.id)}')">刪除</button>
            </div>
          </div>

          <div class="ma-meta-grid">
            <div class="ma-field" style="grid-column:span 2;">
              <label>會議標題</label>
              <input type="text" value="${esc(active.title || "")}" oninput="updateArchiveMeetingField('${escJs(active.id)}','title',this.value)" />
            </div>
            <div class="ma-field">
              <label>開會日期（新到舊排序）</label>
              <input type="date" value="${esc(normalizeMeetingDate(active.date))}" onchange="updateArchiveMeetingField('${escJs(active.id)}','date',this.value,true)" />
            </div>
            <div class="ma-field">
              <label>所屬活動類別</label>
              <select onchange="updateArchiveMeetingField('${escJs(active.id)}','category',this.value,true)">
                ${MEETING_CATS.slice(1).map(c => `<option value="${c}" ${active.category === c ? "selected" : ""}>${c}</option>`).join("")}
              </select>
            </div>
            <div class="ma-field">
              <label>所屬專案／活動名稱</label>
              <input type="text" value="${esc(active.projectName || "")}" placeholder="例：2026 嘉年華、聖誕 BIG DAY" oninput="updateArchiveMeetingField('${escJs(active.id)}','projectName',this.value)" />
            </div>
            <div class="ma-field">
              <label>與會人員／紀錄者</label>
              <input type="text" list="teamRosterDatalist" value="${esc(active.attendees || "")}" placeholder="例：阿拍、苡瑄、若晴" oninput="updateArchiveMeetingField('${escJs(active.id)}','attendees',this.value)" />
            </div>
            <div class="ma-field">
              <label>下次開會時間</label>
              <input type="text" value="${esc(active.nextMeeting || "")}" placeholder="例：6/22 晚上 8:00" oninput="updateArchiveMeetingField('${escJs(active.id)}','nextMeeting',this.value)" />
            </div>
            <div class="ma-field">
              <label>相關連結（Google Doc／表單）</label>
              <input type="url" value="${esc(active.formUrl || "")}" placeholder="https://..." onchange="updateArchiveMeetingField('${escJs(active.id)}','formUrl',this.value,true)" />
            </div>
          </div>

          <div class="ma-field">
            <label>會議記錄大格子（支援自由書寫、插入大表格、貼上截圖或上傳圖片・自動即時存檔）</label>
            ${buildRichMeetingEditorHtml("archiveMtgEditor", getMeetingRichHtml(active), "archive", active.id)}
            ${buildParkingLotHtml("archive", active.id, active.parkingLot || [], "archiveMtgEditor")}
          </div>
        ` : `<div style="text-align:center;padding:48px 16px;color:var(--muted);">請從左側選擇一篇會議記錄，或點擊右上角「＋ 新增會議記錄」。</div>`}
      </div>
    </div>
  `;
}

function setMaCategory(cat) {
  maFilterCat = cat;
  renderMeetingsArchive();
}

function setMaSearch(q) {
  maSearchQuery = q;
  renderMeetingsArchive();
}

function selectArchiveMeeting(id) {
  activeArchiveMeetingId = id;
  renderMeetingsArchive();
}

function addArchiveMeetingRecord() {
  const today = new Date().toISOString().slice(0, 10);
  const defaultCat = maFilterCat !== "全部" ? maFilterCat : "組務例會";
  const rec = {
    id: "ma_" + Date.now(),
    title: `${today.replace(/-/g, "/")} ${defaultCat}會議記錄`,
    date: today,
    category: defaultCat,
    projectId: "",
    projectName: "",
    nextMeeting: "",
    attendees: "",
    formUrl: "",
    sourceMeetingId: "",
    summary: "【討論重點】\n1. \n\n【決議事項】\n・\n\n【回家作業＆負責人】\n・",
    updatedAt: new Date().toISOString()
  };
  meetingArchive.unshift(rec);
  activeArchiveMeetingId = rec.id;
  saveMeetingArchive();
  renderMeetingsArchive();
  showToast("已新增會議記錄並存檔至會議記錄庫！");
}

function updateArchiveMeetingField(id, field, val, rerender) {
  const rec = meetingArchive.find(x => x.id === id);
  if (!rec) return;
  rec[field] = val;
  rec.updatedAt = new Date().toISOString();
  saveMeetingArchive();
  if (rerender) renderMeetingsArchive();
}

function deleteArchiveMeeting(id) {
  const idx = meetingArchive.findIndex(x => x.id === id);
  if (idx === -1) return;
  const removed = meetingArchive[idx];
  meetingArchive.splice(idx, 1);
  saveMeetingArchive();
  renderMeetingsArchive();
  showToast(`已刪除「${removed.title}」`, () => {
    meetingArchive.splice(Math.min(idx, meetingArchive.length), 0, removed);
    activeArchiveMeetingId = removed.id;
    saveMeetingArchive();
    renderMeetingsArchive();
    showToast("已復原會議記錄！");
  });
}

function copyArchiveMeetingText(id) {
  const rec = meetingArchive.find(x => x.id === id);
  if (!rec) return;
  const lines = [
    `【${rec.title}】`,
    `日期：${rec.date || ""}｜類別：${rec.category || ""}`,
    rec.projectName ? `所屬活動：${rec.projectName}` : "",
    rec.attendees ? `與會人員：${rec.attendees}` : "",
    rec.nextMeeting ? `下次開會：${rec.nextMeeting}` : "",
    rec.formUrl ? `相關連結：${rec.formUrl}` : "",
    "",
    rec.summary || ""
  ].filter((x, i) => i >= 6 || x !== "");
  copyText(lines.join("\n"), "已複製會議記錄（可直接貼到 LINE 群組）！");
}

function sanitizeMeetingFilenamePart(s) {
  return String(s || "會議記錄").replace(/[\\/:*?"<>|\s]+/g, "_").replace(/^_+|_+$/g, "").slice(0, 40) || "會議記錄";
}

function exportArchiveMeetingsCSVByIds(ids) {
  const idSet = new Set(ids || []);
  const targets = meetingArchive.filter(m => idSet.has(m.id));
  if (!targets.length) {
    showToast("請至少勾選一篇要匯出的會議記錄！");
    return;
  }
  const headers = ["日期", "類別", "會議標題", "所屬活動", "與會人員", "下次開會", "連結", "內容摘要"];
  const escCsv = v => '"' + String(v || "").replace(/"/g, '""') + '"';
  const rows = [headers.join(",")].concat(
    targets.map(m =>
      [m.date, m.category, m.title, m.projectName, m.attendees, m.nextMeeting, m.formUrl, m.summary].map(escCsv).join(",")
    )
  );
  const stamp = new Date().toISOString().slice(0, 10);
  const filename = targets.length === 1
    ? `會議記錄_${sanitizeMeetingFilenamePart(targets[0].date || stamp)}_${sanitizeMeetingFilenamePart(targets[0].title)}.csv`
    : `活動組會議記錄_已選${targets.length}篇_${stamp}.csv`;
  downloadBlob("\uFEFF" + rows.join("\n"), filename, "text/csv;charset=utf-8");
  showToast(targets.length === 1 ? `已匯出單篇會議記錄 CSV（${targets[0].title || "未命名"}）！` : `已匯出 ${targets.length} 篇會議記錄 CSV！`);
}

function exportSingleArchiveMeetingCSV(id) {
  exportArchiveMeetingsCSVByIds([id]);
}

function printArchiveMeetings(ids) {
  const idSet = new Set(ids || []);
  const targets = meetingArchive.filter(m => idSet.has(m.id));
  if (!targets.length) {
    showToast("請至少勾選一篇要輸出的會議記錄！");
    return;
  }
  const sectionsHtml = targets.map((m, idx) => {
    const bodyHtml = getMeetingRichHtml(m);
    const parkItems = Array.isArray(m.parkingLot) && m.parkingLot.length
      ? `<div class="mt-park"><h4>會後暫存／待追蹤事項</h4><ul>${m.parkingLot.map(p => `<li>${esc(typeof p === "string" ? p : (p.text || ""))}</li>`).join("")}</ul></div>`
      : "";
    return `
      <article class="mt-doc ${idx < targets.length - 1 ? "mt-break" : ""}">
        <div class="mt-eyebrow">CHANGE LIFE CHURCH｜活動組會議記錄</div>
        <h1>${esc(m.title || "未命名會議記錄")}</h1>
        <table class="mt-meta">
          <tr><th>開會日期</th><td>${esc(m.date || "—")}</td><th>活動類別</th><td>${esc(m.category || "組務例會")}</td></tr>
          <tr><th>所屬活動</th><td>${esc(m.projectName || "—")}</td><th>與會人員</th><td>${esc(m.attendees || "—")}</td></tr>
          <tr><th>下次開會</th><td>${esc(m.nextMeeting || "—")}</td><th>相關連結</th><td>${m.formUrl ? `<a href="${esc(safeHref(m.formUrl))}" target="_blank" rel="noopener noreferrer">${esc(m.formUrl)}</a>` : "—"}</td></tr>
        </table>
        <div class="mt-body">${bodyHtml}</div>
        ${parkItems}
      </article>
    `;
  }).join("");
  const docTitle = targets.length === 1
    ? `${targets[0].title || "會議記錄"}｜活動組`
    : `活動組會議記錄（已選 ${targets.length} 篇）`;
  const fullHtml = `<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="UTF-8"><title>${esc(docTitle)}</title>
<style>  @page { size: A4; margin: 16mm; }
  body { font-family: -apple-system, BlinkMacSystemFont, "Noto Sans TC", "PingFang TC", "Microsoft JhengHei", sans-serif; color: #1E293B; line-height: 1.65; margin: 0; padding: 24px; background: #F8FAFC; }
  .mt-print-bar { max-width: 820px; margin: 0 auto 16px; display: flex; justify-content: flex-end; gap: 8px; }
  .mt-print-btn { padding: 8px 16px; border-radius: 8px; border: none; background: #14532D; color: #fff; font-weight: 700; cursor: pointer; font-size: 13px; }
  .mt-doc { max-width: 820px; margin: 0 auto 24px; background: #fff; padding: 28px 32px; border-radius: 12px; border: 1px solid #E2E8F0; }
  .mt-eyebrow { font-size: 11px; letter-spacing: 0.08em; font-weight: 700; color: #0F766E; margin-bottom: 4px; }
  .mt-doc h1 { font-size: 22px; margin: 0 0 14px; color: #0F172A; }
  .mt-meta { width: 100%; border-collapse: collapse; margin-bottom: 18px; font-size: 13px; }
  .mt-meta th, .mt-meta td { border: 1px solid #CBD5E1; padding: 7px 10px; text-align: left; vertical-align: top; }
  .mt-meta th { width: 15%; background: #F1F5F9; color: #334155; font-weight: 700; }
  .mt-body { font-size: 14px; }
  .mt-body h2, .mt-body h3 { color: #0F172A; margin: 14px 0 6px; }
  .mt-body table { width: 100%; border-collapse: collapse; margin: 10px 0; font-size: 13px; }
  .mt-body table th, .mt-body table td { border: 1px solid #CBD5E1; padding: 6px 8px; }
  .mt-body img { max-width: 100%; height: auto; border-radius: 6px; margin: 8px 0; }
  .mt-park { margin-top: 16px; padding: 12px 14px; background: #FFFBEB; border: 1px solid #FDE68A; border-radius: 8px; font-size: 13px; }
  .mt-park h4 { margin: 0 0 6px; color: #92400E; }
  .mt-park ul { margin: 0; padding-left: 18px; }
  @media print {
    body { background: #fff; padding: 0; }
    .mt-print-bar { display: none; }
    .mt-doc { border: none; padding: 0; margin: 0; max-width: none; }
    .mt-break { page-break-after: always; }
  }</style></head><body>
  <div class="mt-print-bar"><button class="mt-print-btn" onclick="window.print()">列印／另存為 PDF</button></div>
  ${sectionsHtml}
</body></html>`;
  const w = window.open("", "_blank");
  if (w) {
    w.document.open();
    w.document.write(fullHtml);
    w.document.close();
    showToast(targets.length === 1 ? `已開啟單篇會議記錄列印／PDF 視窗！` : `已開啟 ${targets.length} 篇會議記錄列印／PDF 視窗！`);
  } else {
    const stamp = new Date().toISOString().slice(0, 10);
    const filename = targets.length === 1
      ? `會議記錄_${sanitizeMeetingFilenamePart(targets[0].date || stamp)}_${sanitizeMeetingFilenamePart(targets[0].title)}.html`
      : `活動組會議記錄_已選${targets.length}篇_${stamp}.html`;
    downloadBlob(fullHtml, filename, "text/html;charset=utf-8");
    showToast("瀏覽器封鎖了彈出視窗，已改為下載獨立列印版 HTML！");
  }
}

function openMeetingExportModal() {
  const bd = document.getElementById("meetingExportBackdrop");
  const listEl = document.getElementById("meExportList");
  if (!bd || !listEl) return;
  const list = getFilteredArchiveMeetings();
  if (!list.length) {
    showToast("目前清單中沒有可匯出的會議記錄！");
    return;
  }
  const catCls = c => "c-" + String(c || "").replace(/\s+/g, "");
  const defaultId = list.some(m => m.id === activeArchiveMeetingId) ? activeArchiveMeetingId : list[0].id;
  listEl.innerHTML = list.map(m => `
    <label class="me-export-row">
      <input type="checkbox" class="me-export-chk" value="${esc(m.id)}" ${m.id === defaultId ? "checked" : ""} onchange="updateMeetingExportCount()" />
      <div class="me-export-info">
        <div class="me-export-top">
          <span class="ma-badge ${catCls(m.category)}">${esc(m.category || "組務例會")}</span>
          <span class="ma-date">${esc(m.date || "")}</span>
          ${m.id === activeArchiveMeetingId ? `<span style="font-size:11px;font-weight:700;color:var(--primary);">目前檢視</span>` : ""}
        </div>
        <div class="me-export-title">${esc(m.title || "未命名會議記錄")}</div>
        ${m.projectName || m.attendees ? `<div class="me-export-sub">${esc(m.projectName || m.attendees)}</div>` : ""}
      </div>
    </label>
  `).join("");
  updateMeetingExportCount();
  bd.classList.add("open");
}

function closeMeetingExportModal() {
  const bd = document.getElementById("meetingExportBackdrop");
  if (bd) bd.classList.remove("open");
}

function toggleMeetingExportAll(mode) {
  const chks = document.querySelectorAll("#meExportList .me-export-chk");
  chks.forEach(c => {
    if (mode === "all") c.checked = true;
    else if (mode === "none") c.checked = false;
    else if (mode === "active") c.checked = (c.value === activeArchiveMeetingId);
  });
  updateMeetingExportCount();
}

function updateMeetingExportCount() {
  const chks = document.querySelectorAll("#meExportList .me-export-chk");
  const checked = Array.from(chks).filter(c => c.checked).length;
  const el = document.getElementById("meExportCount");
  if (el) el.textContent = `已選 ${checked} / ${chks.length} 篇`;
}

function runMeetingExport(format) {
  const ids = Array.from(document.querySelectorAll("#meExportList .me-export-chk:checked")).map(c => c.value);
  if (!ids.length) {
    showToast("請至少勾選一篇要匯出的會議記錄！");
    return;
  }
  closeMeetingExportModal();
  if (format === "pdf") printArchiveMeetings(ids);
  else exportArchiveMeetingsCSVByIds(ids);
}

/* === v29: Rich-Document Meeting Canvas (大格子自由書寫＋大表格＋圖片) === */
function plainTextToRichHtml(text) {
  const s = String(text || "").trim();
  if (!s) return "<p><br></p>";
  return s.split(/\n/).map(line => {
    const t = line.trim();
    if (!t) return "<p><br></p>";
    if (/^【.+】$/.test(t)) return `<h3>${esc(t.slice(1, -1))}</h3>`;
    return `<p>${esc(line)}</p>`;
  }).join("");
}

function getMeetingRichHtml(m) {
  if (!m) return "<p><br></p>";
  if (m.richHtml && String(m.richHtml).trim()) return m.richHtml;
  if (Array.isArray(m.sections) && m.sections.length) {
    const blocks = m.sections.map(sec => {
      const bodyHtml = (sec.body || "").trim()
        ? String(sec.body).trim().split(/\n/).map(l => `<p>${esc(l)}</p>`).join("")
        : "<p><br></p>";
      return `<h3>${esc(sec.title || "")}</h3>${bodyHtml}`;
    }).join("");
    return blocks || "<p><br></p>";
  }
  return plainTextToRichHtml(m.summary || m.body || "");
}

function richHtmlToPlainText(html) {
  if (!html) return "";
  if (typeof document === "undefined" || !document.createElement) {
    return String(html).replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
  }
  const tmp = document.createElement("div");
  tmp.innerHTML = html;
  // Convert tables cleanly to pipe-separated rows for LINE / CSV
  if (typeof tmp.querySelectorAll === "function") {
    tmp.querySelectorAll(".mtg-img-bar").forEach(el => { if (el.remove) el.remove(); });
    tmp.querySelectorAll("table").forEach(tbl => {
      const rows = [];
      tbl.querySelectorAll("tr").forEach(tr => {
        const cells = [];
        tr.querySelectorAll("th,td").forEach(td => cells.push((td.textContent || "").trim()));
        if (cells.some(Boolean)) rows.push(cells.join(" ｜ "));
      });
      const rep = document.createElement("div");
      rep.textContent = "\n" + rows.join("\n") + "\n";
      if (tbl.replaceWith) tbl.replaceWith(rep);
    });
    tmp.querySelectorAll("img").forEach(img => {
      const rep = document.createElement("span");
      rep.textContent = "[附圖]";
      if (img.replaceWith) img.replaceWith(rep);
    });
  }
  const raw = (tmp.innerText || tmp.textContent || "").replace(/\n{3,}/g, "\n\n").trim();
  return raw;
}

function buildRichMeetingEditorHtml(editorId, htmlContent, targetType, recordId) {
  const safeType = esc(targetType);
  const safeId = esc(recordId || "");
  return `
    <div class="rich-mtg-wrap" data-editor-id="${editorId}" data-target-type="${safeType}" data-record-id="${safeId}">
      <div class="rich-tb" onmousedown="event.preventDefault()">
        <button type="button" class="rich-btn" title="大標題" onclick="richExec('${editorId}','formatBlock','H2')">H2</button>
        <button type="button" class="rich-btn" title="小標題" onclick="richExec('${editorId}','formatBlock','H3')">H3</button>
        <button type="button" class="rich-btn" title="一般內文" onclick="richExec('${editorId}','formatBlock','P')">內文</button>
        <button type="button" class="rich-btn" title="粗體" onclick="richExec('${editorId}','bold')"><b>B</b></button>
        <button type="button" class="rich-btn" title="底線" onclick="richExec('${editorId}','underline')"><u>U</u></button>
        <button type="button" class="rich-btn" title="螢光標記" onclick="richExec('${editorId}','hiliteColor','#FEF08A')">標記</button>
        <span class="rich-tb-sep"></span>
        <button type="button" class="rich-btn" title="項目清單" onclick="richExec('${editorId}','insertUnorderedList')">項目清單</button>
        <button type="button" class="rich-btn" title="編號清單" onclick="richExec('${editorId}','insertOrderedList')">編號清單</button>
        <button type="button" class="rich-btn" title="插入待辦勾選" onclick="richInsertTodo('${editorId}')">待辦框</button>
        <button type="button" class="rich-btn primary-tool" title="臨時新增自訂主題區塊（如：服裝、雨備、預算）" onclick="richInsertCustomBlock('${editorId}')">＋ 額外區塊</button>
        <span class="rich-tb-sep"></span>
        <button type="button" class="rich-btn primary-tool" onclick="richInsertTable('${editorId}')">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M9 4v16M15 4v16"/></svg>
          插入大表格
        </button>
        <button type="button" class="rich-btn" title="在游標所在表格新增一列" onclick="richModifyTable('${editorId}','addRow')">＋加列</button>
        <button type="button" class="rich-btn" title="在游標所在表格新增一欄" onclick="richModifyTable('${editorId}','addCol')">＋加欄</button>
        <button type="button" class="rich-btn" title="刪除目前列" onclick="richModifyTable('${editorId}','delRow')">−刪列</button>
        <button type="button" class="rich-btn" title="刪除目前欄" onclick="richModifyTable('${editorId}','delCol')">−刪欄</button>
        <span class="rich-tb-sep"></span>
        <button type="button" class="rich-btn primary-tool" onclick="richTriggerImageUpload('${editorId}')">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="8.5" cy="9.5" r="1.5"/><path d="M21 16l-5-5-4 4-2-2-7 7"/></svg>
          插入圖片
        </button>
        <input type="file" id="${editorId}_imgInput" accept="image/*" multiple style="display:none;" onchange="richHandleImageFiles('${editorId}',this.files);this.value='';" />
      </div>
      <div id="${editorId}" class="rich-canvas" contenteditable="true"
           data-target-type="${safeType}" data-record-id="${safeId}"
           data-placeholder="直接點這裡自由打字、按上方按鈕插入大表格或圖片，也可以直接 Cmd+V / Ctrl+V 貼上截圖或拖曳圖片進來..."
           oninput="scheduleRichMeetingSave('${editorId}')"
           onpaste="richHandlePaste(event,'${editorId}')"
           ondragover="event.preventDefault()"
           ondrop="richHandleDrop(event,'${editorId}')">${htmlContent}</div>
      <div class="mtg-rich-tip">
        <span>支援直接 <b>Cmd+V / Ctrl+V 貼上截圖</b> 或 <b>拖曳圖片</b> 進大格子（會自動壓縮，不卡頓、可離線存檔）</span>
        <span>表格內點任一格即可用上方「＋加列／＋加欄」隨時擴充</span>
      </div>
    </div>
  `;
}

const _richSaveTimers = {};
function scheduleRichMeetingSave(editorId) {
  if (_richSaveTimers[editorId]) clearTimeout(_richSaveTimers[editorId]);
  _richSaveTimers[editorId] = setTimeout(() => {
    delete _richSaveTimers[editorId];
    saveRichMeetingContent(editorId);
  }, 350);
}
function flushPendingRichSaves() {
  Object.keys(_richSaveTimers).forEach(edId => {
    clearTimeout(_richSaveTimers[edId]);
    delete _richSaveTimers[edId];
    saveRichMeetingContent(edId);
  });
}
if (typeof window !== "undefined" && window.addEventListener) {
  window.addEventListener("beforeunload", flushPendingRichSaves);
}

function saveRichMeetingContent(editorId) {
  const el = document.getElementById(editorId);
  if (!el) return;
  const targetType = el.dataset.targetType;
  const recordId = el.dataset.recordId;
  const html = el.innerHTML;
  const plain = richHtmlToPlainText(html);

  if (targetType === "archive") {
    const rec = meetingArchive.find(x => x.id === recordId);
    if (!rec) return;
    rec.richHtml = html;
    rec.summary = plain;
    rec.updatedAt = new Date().toISOString();
    // Bidirectional sync back to linked project meeting if any
    if (rec.sourceMeetingId && rec.projectId) {
      const proj = projects.find(p => p.id === rec.projectId);
      if (proj && Array.isArray(proj.meetings)) {
        const pm = proj.meetings.find(m => m.id === rec.sourceMeetingId);
        if (pm) { pm.richHtml = html; saveProjects(); }
      }
    }
    saveMeetingArchive();
  } else if (targetType === "project") {
    const proj = getActiveProject();
    const list = ensureProjectMeetings(proj);
    const m = list[activeMeetingIdx];
    if (!m) return;
    m.richHtml = html;
    syncMeetingToArchive(proj, m);
    saveProjects();
  }
}

function richExec(editorId, cmd, val) {
  const el = document.getElementById(editorId);
  if (!el) return;
  el.focus();
  try { document.execCommand(cmd, false, val || null); } catch (e) { console.warn("[activity-db]", e); }
  saveRichMeetingContent(editorId);
}

function richInsertHtmlAtCursor(editorId, htmlStr) {
  const el = document.getElementById(editorId);
  if (!el) return;
  el.focus();
  let inserted = false;
  try {
    inserted = document.execCommand("insertHTML", false, htmlStr);
  } catch (e) { console.warn("[activity-db]", e); }
  if (!inserted) {
    el.innerHTML += htmlStr;
  }
  saveRichMeetingContent(editorId);
}

function richInsertTodo(editorId) {
  richInsertHtmlAtCursor(editorId, `<div class="mtg-todo-line"><input type="checkbox" onchange="this.checked?this.setAttribute('checked','checked'):this.removeAttribute('checked');saveRichMeetingContent('${editorId}')" /><span>待辦事項...</span></div><p><br></p>`);
}

async function richInsertTable(editorId) {
  const spec = await uiPrompt("請輸入表格大小（格式：列數x欄數，例如 4x4 或 6x5）：", "4x4");
  if (!spec) return;
  const parts = spec.toLowerCase().replace(/[^0-9x×* ,]/g, "").split(/[x×* ,]+/).filter(Boolean);
  const rows = Math.max(2, Math.min(30, parseInt(parts[0], 10) || 4));
  const cols = Math.max(2, Math.min(12, parseInt(parts[1], 10) || 4));
  let h = `<table class="mtg-rich-table"><thead><tr>`;
  for (let c = 1; c <= cols; c++) h += `<th>欄位 ${c}</th>`;
  h += `</tr></thead><tbody>`;
  for (let r = 1; r < rows; r++) {
    h += `<tr>`;
    for (let c = 1; c <= cols; c++) h += `<td><br></td>`;
    h += `</tr>`;
  }
  h += `</tbody></table><p><br></p>`;
  richInsertHtmlAtCursor(editorId, h);
  showToast(`已插入 ${rows} 列 × ${cols} 欄大表格！`);
}

function richGetClosestCell(editorId) {
  const sel = typeof window !== "undefined" && window.getSelection ? window.getSelection() : null;
  if (!sel || !sel.rangeCount) return null;
  let node = sel.anchorNode;
  while (node && node.id !== editorId) {
    if (node.nodeType === 1 && (node.tagName === "TD" || node.tagName === "TH")) return node;
    node = node.parentNode;
  }
  return null;
}

function richModifyTable(editorId, action) {
  const cell = richGetClosestCell(editorId);
  if (!cell) {
    showToast("請先點選表格裡的任一格，再按加列／加欄喔！");
    return;
  }
  const tr = cell.parentElement;
  const table = cell.closest ? cell.closest("table") : null;
  if (!tr || !table) return;
  const colIdx = cell.cellIndex;

  if (action === "addRow") {
    const newTr = document.createElement("tr");
    const colCount = tr.children.length;
    for (let i = 0; i < colCount; i++) {
      const td = document.createElement("td");
      td.innerHTML = "<br>";
      newTr.appendChild(td);
    }
    if (tr.parentElement.tagName === "THEAD") {
      const tbody = table.querySelector("tbody") || table;
      tbody.insertBefore(newTr, tbody.firstChild);
    } else {
      tr.parentElement.insertBefore(newTr, tr.nextSibling);
    }
  } else if (action === "addCol") {
    table.querySelectorAll("tr").forEach(row => {
      const isHead = row.parentElement && row.parentElement.tagName === "THEAD";
      const newCell = document.createElement(isHead ? "th" : "td");
      newCell.innerHTML = isHead ? "新欄位" : "<br>";
      const ref = row.children[colIdx + 1] || null;
      row.insertBefore(newCell, ref);
    });
  } else if (action === "delRow") {
    if (table.querySelectorAll("tr").length <= 2) {
      showToast("表格至少保留 2 列（含表頭）");
      return;
    }
    if (tr.parentElement.tagName === "THEAD") {
      showToast("表頭列無法刪除，請點選內容列");
      return;
    }
    tr.remove();
  } else if (action === "delCol") {
    if (tr.children.length <= 2) {
      showToast("表格至少保留 2 欄");
      return;
    }
    table.querySelectorAll("tr").forEach(row => {
      if (row.children[colIdx]) row.children[colIdx].remove();
    });
  }
  saveRichMeetingContent(editorId);
}

function richTriggerImageUpload(editorId) {
  const inp = document.getElementById(editorId + "_imgInput");
  if (inp) inp.click();
}

function richCompressAndInsertImage(editorId, file) {
  if (!file || !file.type || !file.type.startsWith("image/")) return;
  const phId = "mph_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
  richInsertHtmlAtCursor(editorId, `<div id="${phId}" class="skel-img-box" contenteditable="false">圖片壓縮處理中，請稍候...</div>`);
  const reader = new FileReader();
  reader.onload = ev => {
    const img = new Image();
    img.onload = () => {
      const maxW = 1200;
      let w = img.width, h = img.height;
      if (w > maxW) { h = Math.round(h * (maxW / w)); w = maxW; }
      const canvas = document.createElement("canvas");
      canvas.width = w; canvas.height = h;
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "#FFFFFF";
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);
      const dataUrl = canvas.toDataURL("image/jpeg", 0.82);
      const blockId = "mimg_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
      const html = `<div id="${blockId}" class="mtg-img-block sz-md" contenteditable="false"><img src="${dataUrl}" alt="會議附圖" /><div class="mtg-img-bar"><button type="button" onclick="richResizeImg('${blockId}','sz-sm','${editorId}')">小</button><button type="button" onclick="richResizeImg('${blockId}','sz-md','${editorId}')">中</button><button type="button" onclick="richResizeImg('${blockId}','sz-full','${editorId}')">滿寬</button><button type="button" class="del" onclick="richRemoveImg('${blockId}','${editorId}')">刪除圖片</button></div></div><p><br></p>`;
      const ph = document.getElementById(phId);
      if (ph && ph.outerHTML !== undefined) {
        ph.outerHTML = html;
        saveRichMeetingContent(editorId);
      } else {
        richInsertHtmlAtCursor(editorId, html);
      }
      showToast("已插入圖片（自動最佳化容量）！");
    };
    img.onerror = () => { const ph = document.getElementById(phId); if (ph) ph.remove(); };
    img.src = ev.target.result;
  };
  reader.readAsDataURL(file);
}

function richHandleImageFiles(editorId, fileList) {
  if (!fileList || !fileList.length) return;
  Array.from(fileList).forEach(f => richCompressAndInsertImage(editorId, f));
}

function richHandlePaste(event, editorId) {
  const items = event.clipboardData && event.clipboardData.items ? Array.from(event.clipboardData.items) : [];
  const imgItem = items.find(it => it.type && it.type.startsWith("image/"));
  if (imgItem) {
    event.preventDefault();
    const f = imgItem.getAsFile();
    if (f) richCompressAndInsertImage(editorId, f);
  }
}

function richHandleDrop(event, editorId) {
  const files = event.dataTransfer && event.dataTransfer.files ? Array.from(event.dataTransfer.files) : [];
  const imgFiles = files.filter(f => f.type && f.type.startsWith("image/"));
  if (imgFiles.length) {
    event.preventDefault();
    imgFiles.forEach(f => richCompressAndInsertImage(editorId, f));
  }
}

function richResizeImg(blockId, sizeCls, editorId) {
  const blk = document.getElementById(blockId);
  if (!blk) return;
  blk.classList.remove("sz-sm", "sz-md", "sz-full");
  blk.classList.add(sizeCls);
  saveRichMeetingContent(editorId);
}

function richRemoveImg(blockId, editorId) {
  const blk = document.getElementById(blockId);
  if (blk) blk.remove();
  saveRichMeetingContent(editorId);
}

/* === v30: Custom Ad-hoc Section Blocks + Meeting Parking Lot + 1-Click Promote === */
async function richInsertCustomBlock(editorId) {
  const title = await uiPrompt("請輸入這個額外區塊的標題（例如：雨備動線、同工服裝、突發預算、點心採買）：", "額外補充事項");
  if (!title) return;
  const blkId = "mblk_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
  const html = `
    <div id="${blkId}" class="mtg-custom-block">
      <div class="mtg-custom-block-head" contenteditable="false">
        <span class="mtg-custom-block-title" contenteditable="true" oninput="saveRichMeetingContent('${editorId}')">${esc(title)}</span>
        <button type="button" class="mtg-custom-block-del" onclick="richRemoveCustomBlock('${blkId}','${editorId}')">移除區塊</button>
      </div>
      <div class="mtg-custom-block-body" contenteditable="true" oninput="saveRichMeetingContent('${editorId}')"><p>點這裡輸入內容...</p></div>
    </div><p><br></p>`;
  richInsertHtmlAtCursor(editorId, html);
  showToast(`已新增自訂區塊「${title}」！`);
}

function richRemoveCustomBlock(blkId, editorId) {
  const el = document.getElementById(blkId);
  if (el) el.remove();
  saveRichMeetingContent(editorId);
}

function getMeetingRecordRef(targetType, recordId) {
  if (targetType === "archive") {
    const rec = meetingArchive.find(x => x.id === recordId);
    return { rec, proj: null };
  }
  const proj = getActiveProject();
  const list = ensureProjectMeetings(proj);
  const rec = list.find(x => x.id === recordId) || list[activeMeetingIdx] || null;
  return { rec, proj };
}

function persistMeetingParkingLot(targetType, recordId) {
  const { rec, proj } = getMeetingRecordRef(targetType, recordId);
  if (!rec) return;
  if (targetType === "archive") {
    rec.updatedAt = new Date().toISOString();
    if (rec.sourceMeetingId && rec.projectId) {
      const p = projects.find(x => x.id === rec.projectId);
      if (p && Array.isArray(p.meetings)) {
        const pm = p.meetings.find(m => m.id === rec.sourceMeetingId);
        if (pm) { pm.parkingLot = rec.parkingLot; saveProjects(); }
      }
    }
    saveMeetingArchive();
    renderMeetingsArchive();
  } else {
    syncMeetingToArchive(proj, rec);
    saveProjects();
    renderPlanView();
  }
}

function buildParkingLotHtml(targetType, recordId, notes, editorId) {
  const list = Array.isArray(notes) ? notes : [];
  const inpId = `pkInp_${targetType}_${recordId}`;
  return `
    <div class="parking-box">
      <div class="parking-head">
        <h4>臨時動議／待討論便條（Parking Lot・${list.length} 則）</h4>
        <span>開會冒出的格式外雜項先記這裡，散會可轉成「散會功課」或「道具倉庫」</span>
      </div>
      <div class="parking-add-row">
        <input type="text" id="${esc(inpId)}" placeholder="例：下次要確認營服尺寸、雨備需多借 2 把大傘、補買大聲公電池..." onkeydown="if(event.key==='Enter'){event.preventDefault();addParkingNote('${escJs(targetType)}','${escJs(recordId)}','${escJs(inpId)}');}" />
        <button type="button" class="btn-primary" style="padding:7px 14px;font-size:12.5px;" onclick="addParkingNote('${escJs(targetType)}','${escJs(recordId)}','${escJs(inpId)}')">＋ 記一筆</button>
      </div>
      <div class="parking-list">
        ${list.length ? list.map(n => `
          <div class="parking-item ${n.done ? "done" : ""}">
            <input type="checkbox" ${n.done ? "checked" : ""} onchange="toggleParkingNote('${escJs(targetType)}','${escJs(recordId)}','${escJs(n.id)}')" />
            <span class="parking-text">${esc(n.text)}</span>
            <div class="parking-acts">
              <button type="button" class="parking-btn hw" onclick="promoteParkingToHomework('${escJs(targetType)}','${escJs(recordId)}','${escJs(n.id)}','${escJs(editorId)}')">→ 轉散會功課</button>
              <button type="button" class="parking-btn prop" onclick="promoteParkingToPropVault('${escJs(targetType)}','${escJs(recordId)}','${escJs(n.id)}')">→ 轉道具倉庫</button>
              <button type="button" class="parking-btn del" onclick="deleteParkingNote('${escJs(targetType)}','${escJs(recordId)}','${escJs(n.id)}')">刪除</button>
            </div>
          </div>
        `).join("") : `<div style="font-size:12px;color:var(--warn-fg);padding:4px 2px;">目前尚無臨時動議便條，想到什麼格式外的事項隨時輸入按 Enter 即可暫存。</div>`}
      </div>
    </div>
  `;
}

function addParkingNote(targetType, recordId, inpId) {
  const inp = document.getElementById(inpId);
  const text = (inp ? inp.value : "").trim();
  if (!text) return;
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec) return;
  if (!Array.isArray(rec.parkingLot)) rec.parkingLot = [];
  rec.parkingLot.unshift({ id: "pk_" + Date.now(), text, done: false });
  if (inp) inp.value = "";
  persistMeetingParkingLot(targetType, recordId);
}

function toggleParkingNote(targetType, recordId, noteId) {
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec || !Array.isArray(rec.parkingLot)) return;
  const item = rec.parkingLot.find(x => x.id === noteId);
  if (!item) return;
  item.done = !item.done;
  persistMeetingParkingLot(targetType, recordId);
}

function deleteParkingNote(targetType, recordId, noteId) {
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec || !Array.isArray(rec.parkingLot)) return;
  const idx = rec.parkingLot.findIndex(x => x.id === noteId);
  if (idx === -1) return;
  const removed = rec.parkingLot[idx];
  rec.parkingLot.splice(idx, 1);
  persistMeetingParkingLot(targetType, recordId);
  showToast("已刪除臨時動議便條", () => {
    rec.parkingLot.splice(Math.min(idx, rec.parkingLot.length), 0, removed);
    persistMeetingParkingLot(targetType, recordId);
    showToast("已復原臨時動議便條！");
  });
}

function promoteParkingToHomework(targetType, recordId, noteId, editorId) {
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec || !Array.isArray(rec.parkingLot)) return;
  const item = rec.parkingLot.find(x => x.id === noteId);
  if (!item) return;
  const ed = document.getElementById(editorId);
  const hwHtml = `<div class="mtg-todo-line"><input type="checkbox" onchange="this.checked?this.setAttribute('checked','checked'):this.removeAttribute('checked');saveRichMeetingContent('${editorId}')" /><span><b>[散會功課]</b> ${esc(item.text)}</span></div>`;
  if (ed) {
    ed.innerHTML += hwHtml;
    saveRichMeetingContent(editorId);
  } else {
    rec.richHtml = getMeetingRichHtml(rec) + hwHtml;
  }
  item.done = true;
  persistMeetingParkingLot(targetType, recordId);
  showToast(`已轉入大格子「散會功課」：${item.text}`);
}

function promoteParkingToPropVault(targetType, recordId, noteId) {
  const { rec } = getMeetingRecordRef(targetType, recordId);
  if (!rec || !Array.isArray(rec.parkingLot)) return;
  const item = rec.parkingLot.find(x => x.id === noteId);
  if (!item) return;
  if (typeof propVault !== "undefined" && Array.isArray(propVault)) {
    propVault.unshift({
      id: "P_" + Date.now(),
      name: item.text,
      cat: "會議新增待確認",
      qty: "1",
      unit: "組",
      location: "待採買／待盤點",
      owner: (rec.attendees || ""),
      status: "待補貨",
      note: `由會議「${rec.title || ""}」臨時動議轉入`
    });
    if (typeof savePropVault === "function") savePropVault();
  }
  item.done = true;
  persistMeetingParkingLot(targetType, recordId);
  showToast(`已轉入「道具倉庫」待盤點清單：${item.text}`);
}

/* === v32: Retro Rating + Collision-Free Rotation + Packing/Return Dual Check === */
const RETRO_POS_TAGS = ["超推續用", "氣氛超嗨", "好帶不冷場", "省道具"];
const RETRO_WARN_TAGS = ["易塞車需微調", "道具易損耗", "規則偏複雜", "受風雨影響大"];

function getGameRetro(g) {
  if (!g) return null;
  if (g.retro && (g.retro.score || (g.retro.tags && g.retro.tags.length) || g.retro.note)) return g.retro;
  const ov = gameOverrides && gameOverrides[g.id];
  if (ov && ov.retro && (ov.retro.score || (ov.retro.tags && ov.retro.tags.length) || ov.retro.note)) return ov.retro;
  return null;
}

function buildRetroCardStripHtml(g) {
  const r = getGameRetro(g);
  if (!r) return "";
  const stars = r.score ? `★ ${r.score}/5` : "";
  const tagsHtml = (r.tags || []).slice(0, 3).map(t => {
    const isW = RETRO_WARN_TAGS.includes(t);
    return `<span class="retro-tag ${isW ? "warn" : ""}">${esc(t)}</span>`;
  }).join("");
  return `<div class="retro-strip">${stars ? `<span class="retro-score">${stars}</span>` : ""}${tagsHtml}${r.note ? `<span style="color:#78350F;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:100%;">・${esc(r.note)}</span>` : ""}</div>`;
}

function buildRetroDetailBoxHtml(g) {
  const r = getGameRetro(g);
  return `
    <div class="retro-note-box">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
        <strong style="font-size:13.5px;color:var(--warn-fg);">歷屆結案熱度評分與防雷交接</strong>
        <button type="button" class="reset-btn" style="background:var(--card);border-color:var(--warn-border);color:var(--warn-fg);" onclick="openSingleGameRetroModal('${escJs(g.id)}')">${r ? "修改評分與心得" : "＋ 撰寫結案評分"}</button>
      </div>
      ${r ? `
        <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-bottom:6px;">
          ${r.score ? `<span class="retro-score" style="font-size:14px;">★ ${r.score} / 5</span>` : ""}
          ${(r.tags || []).map(t => `<span class="retro-tag ${RETRO_WARN_TAGS.includes(t) ? "warn" : ""}">${esc(t)}</span>`).join("")}
          ${r.eventName ? `<span style="font-size:11.5px;color:var(--warn-fg);">（來源：${esc(r.eventName)}）</span>` : ""}
        </div>
        ${r.note ? `<div style="font-size:13px;color:#451A03;line-height:1.6;">${esc(r.note)}</div>` : ""}
      ` : `<div style="font-size:12.5px;color:var(--warn-fg);">尚未有結案復盤紀錄，活動結束後可填寫熱度分數、防雷標籤與明年交接心得。</div>`}
    </div>
  `;
}

let _retroDraft = {};

function openSingleGameRetroModal(gameId) {
  const g = GAMES.find(x => x.id === gameId);
  if (!g) return;
  const r = getGameRetro(g) || { score: 5, tags: [], note: "", eventName: "" };
  _retroDraft = { [g.id]: { score: r.score || 0, tags: [...(r.tags || [])], note: r.note || "", eventName: r.eventName || "手動評分" } };
  renderRetroModalBody([{ gid: g.id, name: g.name, sub: g.id + "・" + (g.category || "") }], "單關結案熱度評分與防雷標籤", true);
}

function openRetroReviewModal() {
  const proj = getActiveProject();
  const items = (proj && proj.items) ? proj.items : [];
  if (!items.length) {
    showToast("目前專案尚未加入任何關卡，請先從資料母庫或審核表加入關卡。");
    return;
  }
  _retroDraft = {};
  const list = items.map(it => {
    const key = it.sourceId || it.uid;
    const masterG = it.sourceId ? GAMES.find(g => g.id === it.sourceId) : null;
    const r = (masterG && getGameRetro(masterG)) || it.retro || { score: 0, tags: [], note: "" };
    _retroDraft[key] = { score: r.score || 0, tags: [...(r.tags || [])], note: r.note || "", eventName: proj.name || "", sourceId: it.sourceId || "", uid: it.uid };
    return { gid: key, name: it.name, sub: `${it.ideator ? "負責人：" + it.ideator + "｜" : ""}${it.sourceId ? "連動母庫 " + it.sourceId : "本屆原創關卡"}` };
  });
  renderRetroModalBody(list, `活動結案復盤：${proj.name}`, false);
}

function renderRetroModalBody(list, title, isSingle) {
  const body = document.getElementById("syncModalBody");
  if (!body) return;
  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>${esc(title)}</h2>
        <div style="font-size:12.5px;color:var(--muted);margin-top:2px;">勾選熱度星等、防雷標籤與一句交接心得，儲存後會自動回寫至「資料母庫」卡片，明年選關一眼就看懂！</div>
      </div>
      <button type="button" class="close-btn" onclick="closeModal('syncModal')">✕</button>
    </div>
    <div style="max-height:62vh;overflow-y:auto;padding-right:4px;margin:10px 0;">
      ${list.map(row => {
        const d = _retroDraft[row.gid] || { score: 0, tags: [], note: "" };
        return `
          <div class="retro-row" data-rgid="${esc(row.gid)}">
            <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px;">
              <div>
                <div style="font-weight:800;font-size:14px;color:var(--ink);">${esc(row.name)}</div>
                <div style="font-size:11.5px;color:var(--muted);">${esc(row.sub)}</div>
              </div>
              <div class="retro-stars">
                ${[1,2,3,4,5].map(s => `<button type="button" class="retro-star-btn ${d.score >= s ? "on" : ""}" onclick="setRetroScore('${escJs(row.gid)}',${s},this)">★${s}</button>`).join("")}
              </div>
            </div>
            <div style="display:flex;flex-wrap:wrap;gap:6px;margin-bottom:8px;">
              ${RETRO_POS_TAGS.map(t => `<button type="button" class="retro-tag-btn ${(d.tags||[]).includes(t) ? "on" : ""}" onclick="toggleRetroTag('${escJs(row.gid)}','${t}',this)">${t}</button>`).join("")}
              ${RETRO_WARN_TAGS.map(t => `<button type="button" class="retro-tag-btn warn-t ${(d.tags||[]).includes(t) ? "on" : ""}" onclick="toggleRetroTag('${escJs(row.gid)}','${t}',this)">${t}</button>`).join("")}
            </div>
            <input type="text" style="width:100%;padding:7px 10px;border-radius:8px;border:1px solid #CBD5E1;font-size:13px;"
                   placeholder="明年交接備忘（例：高中生超愛但每場限時改 6 分鐘比較不塞車）"
                   value="${esc(d.note || "")}"
                   oninput="setRetroNote('${escJs(row.gid)}',this.value)" />
          </div>
        `;
      }).join("")}
    </div>
    <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:10px;">
      <button type="button" class="reset-btn" onclick="closeModal('syncModal')">取消</button>
      <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:8px 18px;" onclick="saveAllRetroRatings(${isSingle ? 'true' : 'false'})">儲存並回寫至資料母庫</button>
    </div>
  `;
  document.getElementById("syncModal").classList.add("open");
}

function setRetroScore(gid, score, btn) {
  if (!_retroDraft[gid]) _retroDraft[gid] = { score: 0, tags: [], note: "" };
  _retroDraft[gid].score = score;
  const wrap = btn && btn.parentElement;
  if (wrap) {
    Array.from(wrap.children).forEach((b, i) => b.classList.toggle("on", i + 1 <= score));
  }
}

function toggleRetroTag(gid, tag, btn) {
  if (!_retroDraft[gid]) _retroDraft[gid] = { score: 0, tags: [], note: "" };
  const arr = _retroDraft[gid].tags;
  const idx = arr.indexOf(tag);
  if (idx >= 0) arr.splice(idx, 1);
  else arr.push(tag);
  if (btn) btn.classList.toggle("on", idx < 0);
}

function setRetroNote(gid, val) {
  if (!_retroDraft[gid]) _retroDraft[gid] = { score: 0, tags: [], note: "" };
  _retroDraft[gid].note = val;
}

function saveAllRetroRatings(isSingle) {
  const proj = getActiveProject();
  let count = 0;
  Object.keys(_retroDraft).forEach(key => {
    const d = _retroDraft[key];
    if (!d.score && !(d.tags && d.tags.length) && !(d.note || "").trim()) return;
    const retroObj = {
      score: d.score || 0,
      tags: [...(d.tags || [])],
      note: (d.note || "").trim(),
      eventName: d.eventName || (proj && proj.name) || "",
      updatedAt: new Date().toISOString().slice(0, 10)
    };
    const masterId = isSingle ? key : d.sourceId;
    if (masterId) {
      if (!gameOverrides[masterId]) gameOverrides[masterId] = {};
      gameOverrides[masterId].retro = retroObj;
      const g = GAMES.find(x => x.id === masterId);
      if (g) g.retro = retroObj;
    }
    if (!isSingle && proj && Array.isArray(proj.items) && d.uid) {
      const it = proj.items.find(x => x.uid === d.uid);
      if (it) it.retro = retroObj;
    }
    count++;
  });
  saveOverrides();
  if (!isSingle) saveProjects();
  rebuildGames();
  if (typeof renderGames === "function") renderGames();
  closeModal("syncModal");
  showToast(`已儲存 ${count} 筆結案評分與防雷標籤，並同步顯示於資料母庫！`);
}

/* --- 2. 簡易「輪站不撞關」排程表產生器 --- */
let _rotState = {
  teamsText: "雪地白, 叢林綠, 平原藍, 莽原紅, 沙漠黃",
  stationsText: "",
  startTime: "14:00",
  roundMin: 10,
  bufferMin: 3,
  rounds: 6,
  breakAfter: 3,
  breakMin: 20,
  breakLabel: "全體大對抗／中場補水"
};

function openRotationModal() {
  const proj = getActiveProject();
  const approved = (proj && proj.items || []).filter(x => x.status !== "淘汰");
  if (!_rotState.stationsText) {
    _rotState.stationsText = approved.length >= 3
      ? approved.map((x, i) => `${i + 1}.${x.name}`).join(", ")
      : "1.控板滾球, 2.水槍神射手, 3.盲人摸象, 4.記憶翻牌, 5.大聲公傳話, 6.默契比手畫腳";
  }
  renderRotationModal();
  document.getElementById("syncModal").classList.add("open");
}

function parseTimeToMin(hhmm) {
  const m = String(hhmm || "14:00").match(/^(\d{1,2}):(\d{2})$/);
  return m ? (parseInt(m[1], 10) * 60 + parseInt(m[2], 10)) : 840;
}

function minToTimeStr(totalMin) {
  const h = Math.floor(totalMin / 60) % 24;
  const m = totalMin % 60;
  return String(h).padStart(2, "0") + ":" + String(m).padStart(2, "0");
}

function computeRotationSchedule() {
  const teams = _rotState.teamsText.split(/[,，\n、]+/).map(s => s.trim()).filter(Boolean);
  const stations = _rotState.stationsText.split(/[,，\n、]+/).map(s => s.trim()).filter(Boolean);
  const T = Math.max(1, teams.length);
  const S = Math.max(1, stations.length);
  const maxUnique = Math.max(S, T);
  const rounds = Math.max(1, Math.min(20, parseInt(_rotState.rounds, 10) || 6));
  const roundMin = Math.max(2, parseInt(_rotState.roundMin, 10) || 10);
  const bufferMin = Math.max(0, parseInt(_rotState.bufferMin, 10) || 0);
  const breakAfter = parseInt(_rotState.breakAfter, 10) || 0;
  const breakMin = Math.max(0, parseInt(_rotState.breakMin, 10) || 0);

  let curMin = parseTimeToMin(_rotState.startTime);
  const slots = [];
  let collisionCount = 0;

  for (let r = 0; r < rounds; r++) {
    const startStr = minToTimeStr(curMin);
    const endStr = minToTimeStr(curMin + roundMin);
    const assignments = [];
    const usedInRound = new Set();
    for (let t = 0; t < T; t++) {
      const idx = (t + r) % maxUnique;
      if (idx < S) {
        const stName = stations[idx];
        if (usedInRound.has(stName)) collisionCount++;
        usedInRound.add(stName);
        assignments.push(stName);
      } else {
        assignments.push("機動休息／補給");
      }
    }
    slots.push({ type: "round", roundNo: r + 1, time: `${startStr}–${endStr}`, assignments });
    curMin += roundMin + bufferMin;
    if (breakAfter > 0 && r + 1 === breakAfter && breakMin > 0 && r + 1 < rounds) {
      const bStart = minToTimeStr(curMin);
      const bEnd = minToTimeStr(curMin + breakMin);
      slots.push({ type: "break", time: `${bStart}–${bEnd}`, label: _rotState.breakLabel || "大對抗／中場休息" });
      curMin += breakMin + bufferMin;
    }
  }
  return { teams, stations, slots, collisionCount, needWaitSlot: T > S };
}

function renderRotationModal() {
  const body = document.getElementById("syncModalBody");
  if (!body) return;
  const res = computeRotationSchedule();
  body.innerHTML = `
    <div class="modal-header">
      <div>
        <h2>輪站不撞關排程表產生器</h2>
        <div style="font-size:12.5px;color:var(--muted);margin-top:2px;">自動錯開各隊每輪順序，確保同時間每一關最多只有 1 隊；可直接插進會議記錄或複製貼 LINE！</div>
      </div>
      <button type="button" class="close-btn" onclick="closeModal('syncModal')">✕</button>
    </div>

    <div class="rot-cfg-grid">
      <div style="grid-column:span 2;">
        <label>隊伍／村莊名稱（逗號分隔）</label>
        <input type="text" value="${esc(_rotState.teamsText)}" onchange="_rotState.teamsText=this.value;renderRotationModal();" />
      </div>
      <div style="grid-column:span 2;">
        <label>關卡清單（逗號分隔，已自動帶入本屆關卡）</label>
        <input type="text" value="${esc(_rotState.stationsText)}" onchange="_rotState.stationsText=this.value;renderRotationModal();" />
      </div>
      <div><label>開始時間</label><input type="time" value="${esc(_rotState.startTime)}" onchange="_rotState.startTime=this.value;renderRotationModal();" /></div>
      <div><label>每關時長（分）</label><input type="number" min="2" max="60" value="${_rotState.roundMin}" onchange="_rotState.roundMin=this.value;renderRotationModal();" /></div>
      <div><label>換場緩衝（分）</label><input type="number" min="0" max="20" value="${_rotState.bufferMin}" onchange="_rotState.bufferMin=this.value;renderRotationModal();" /></div>
      <div><label>總輪次</label><input type="number" min="1" max="20" value="${_rotState.rounds}" onchange="_rotState.rounds=this.value;renderRotationModal();" /></div>
      <div><label>第幾輪後插中場</label><input type="number" min="0" max="15" value="${_rotState.breakAfter}" onchange="_rotState.breakAfter=this.value;renderRotationModal();" /></div>
      <div><label>中場時長（分）</label><input type="number" min="0" max="60" value="${_rotState.breakMin}" onchange="_rotState.breakMin=this.value;renderRotationModal();" /></div>
      <div style="grid-column:span 2;"><label>中場／大對抗名稱</label><input type="text" value="${esc(_rotState.breakLabel)}" onchange="_rotState.breakLabel=this.value;renderRotationModal();" /></div>
    </div>

    <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
      <span style="font-size:12.5px;font-weight:800;padding:4px 10px;border-radius:999px;background:${res.collisionCount === 0 ? "#DCFCE7;color:#166534" : "#FEE2E2;color:#991B1B"};">
        ${res.collisionCount === 0 ? "零撞關驗證通過（每輪每關僅 1 隊）" : "偵測到重複衝突：" + res.collisionCount}
        ${res.needWaitSlot ? "｜隊數大於關數，已自動安插機動休息站" : ""}
      </span>
      <div style="display:flex;gap:6px;flex-wrap:wrap;">
        <button type="button" class="reset-btn" onclick="copyRotationText()">複製貼 LINE</button>
        <button type="button" class="reset-btn" onclick="exportRotationCSV()">匯出 CSV</button>
        <button type="button" class="btn btn-primary" style="flex:0 0 auto;padding:6px 12px;font-size:12.5px;" onclick="insertRotationIntoMeeting()">插入會議記錄</button>
      </div>
    </div>

    <div class="rot-tbl-wrap" style="max-height:42vh;overflow-y:auto;">
      <table class="rot-tbl">
        <thead>
          <tr>
            <th>輪次／時段</th>
            ${res.teams.map(t => `<th>${esc(t)}</th>`).join("")}
          </tr>
        </thead>
        <tbody>
          ${res.slots.map(s => s.type === "break"
            ? `<tr class="break-row"><td>${esc(s.time)}</td><td colspan="${res.teams.length}">${esc(s.label)}</td></tr>`
            : `<tr><td><b>R${s.roundNo}</b><br><span style="font-size:11px;color:var(--muted);">${esc(s.time)}</span></td>${s.assignments.map(a => `<td>${esc(a)}</td>`).join("")}</tr>`
          ).join("")}
        </tbody>
      </table>
    </div>
  `;
}

function copyRotationText() {
  const res = computeRotationSchedule();
  const lines = [`【輪站不撞關排程表】（共 ${res.teams.length} 隊 × ${res.stations.length} 關）`];
  res.slots.forEach(s => {
    if (s.type === "break") {
      lines.push(`\n★ ${s.time}｜${s.label}`);
    } else {
      lines.push(`\n第 ${s.roundNo} 輪（${s.time}）`);
      res.teams.forEach((t, i) => lines.push(`・${t} ➔ ${s.assignments[i]}`));
    }
  });
  copyText(lines.join("\n"), "已複製輪站排程表（可直接貼到 LINE 群組）！");
}

function exportRotationCSV() {
  const res = computeRotationSchedule();
  const escCsv = v => '"' + String(v || "").replace(/"/g, '""') + '"';
  const rows = [["輪次", "時段"].concat(res.teams).map(escCsv).join(",")];
  res.slots.forEach(s => {
    if (s.type === "break") {
      rows.push(["中場", s.time].concat(res.teams.map(() => s.label)).map(escCsv).join(","));
    } else {
      rows.push(["R" + s.roundNo, s.time].concat(s.assignments).map(escCsv).join(","));
    }
  });
  downloadBlob("\uFEFF" + rows.join("\n"), `輪站不撞關排程表_${new Date().toISOString().slice(0,10)}.csv`, "text/csv;charset=utf-8");
  showToast("已匯出輪站排程 CSV！");
}

function insertRotationIntoMeeting() {
  const proj = getActiveProject();
  const list = ensureProjectMeetings(proj);
  if (!list.length) addNewMeetingRecord();
  const m = list[activeMeetingIdx] || list[0];
  const res = computeRotationSchedule();
  const tblHtml = `<h3>輪站不撞關排程表（${res.teams.length} 隊 × ${res.stations.length} 關）</h3>
    <table class="mtg-rich-table">
      <thead><tr><th>輪次／時段</th>${res.teams.map(t => `<th>${esc(t)}</th>`).join("")}</tr></thead>
      <tbody>${res.slots.map(s => s.type === "break"
        ? `<tr><td><b>${esc(s.time)}</b></td><td colspan="${res.teams.length}"><b>${esc(s.label)}</b></td></tr>`
        : `<tr><td>R${s.roundNo} (${esc(s.time)})</td>${s.assignments.map(a => `<td>${esc(a)}</td>`).join("")}</tr>`
      ).join("")}</tbody>
    </table><p><br></p>`;
  m.richHtml = getMeetingRichHtml(m) + tblHtml;
  syncMeetingToArchive(proj, m);
  saveProjects();
  closeModal("syncModal");
  showToast("已將輪站排程表插入「③ 會議記錄」大格子並同步至會議記錄庫！");
}

/* --- 3. 「出車裝箱 ⇄ 撤場歸還」雙向清點模式 --- */
const PACKING_STORAGE_KEY = "activity_packing_lists_v1";
let packingLists = (() => {
  try {
    const raw = safeGet(PACKING_STORAGE_KEY);
    if (raw) {
      const p = JSON.parse(raw);
      if (p && typeof p === "object") return p;
    }
  } catch (e) { console.warn("[activity-db]", e); }
  return {};
})();
function savePackingLists() {
  safeSet(PACKING_STORAGE_KEY, JSON.stringify(packingLists));
  if (typeof markWorkspaceEdited === "function") markWorkspaceEdited();
}

function openPackingCheckModal() {
  if (typeof closeModal === "function") closeModal("syncModal");
  if (typeof switchHub === "function") switchHub("props");
  vaultSubTab = "trip";
  if (typeof renderPropVault === "function") renderPropVault();
  showToast("已切換至道具倉庫「本次活動出庫／歸還區」");
}

/* === v33: Sidebar Focus Mode, Dark Mode, Mobile Nav & 14-Day Countdown Dashboard === */
let _countdownDismissed = false;

