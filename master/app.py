"""
SSP Revenue Reports — local web dashboard.  Matrix edition.

Run with:
    .venv/bin/streamlit run app.py
"""

from __future__ import annotations

import os
import random
import string
import subprocess
import sys
from pathlib import Path

import streamlit as st

from runner import (
    SSPS,
    run_one,
    load_history,
    save_run,
)
import health


# ── First-boot: install Playwright Chromium if missing ────────────────────────
# Streamlit Cloud doesn't run a setup script after pip install, so we lazily
# install the Chromium binary the first time the app boots. ~30s one-time cost
# per fresh container; subsequent reboots see the cached binary.
@st.cache_resource
def _ensure_chromium_installed() -> None:
    cache_dir = Path(os.environ.get("PLAYWRIGHT_BROWSERS_PATH",
                                    str(Path.home() / ".cache" / "ms-playwright")))
    if cache_dir.exists() and any(cache_dir.glob("chromium*-*")):
        return
    try:
        subprocess.run(
            [sys.executable, "-m", "playwright", "install", "chromium"],
            check=True,
            capture_output=True,
            timeout=300,
        )
    except Exception as e:
        # Don't crash the dashboard — the SSPs that need a browser will fail
        # with a clearer error of their own.
        print(f"Warning: could not install Playwright Chromium: {e}")


_ensure_chromium_installed()

st.set_page_config(
    page_title="SSP Revenue Reports",
    page_icon="◉",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ── Matrix rain background ────────────────────────────────────────────────────

KATAKANA = (
    "アイウエオカキクケコサシスセソタチツテトナニヌネノ"
    "ハヒフヘホマミムメモヤユヨラリルレロワヲン"
)
MATRIX_CHARS = KATAKANA + string.ascii_uppercase + string.digits + "@#$%&*+=<>"


def matrix_rain(num_columns: int = 18, chars_per_column: int = 30) -> str:
    cols = []
    for i in range(num_columns):
        chars_html = "<br>".join(random.choice(MATRIX_CHARS) for _ in range(chars_per_column))
        left      = (100 / num_columns) * i + random.uniform(-0.8, 0.8)
        duration  = random.uniform(8, 18)
        delay     = -random.uniform(0, duration)
        # Dim enough that the foreground text still reads cleanly, but visible.
        opacity   = random.uniform(0.18, 0.32)
        font_size = random.choice([13, 14, 16])
        cols.append(
            f'<div class="m-col" style="'
            f'left:{left:.1f}%;'
            f'font-size:{font_size}px;'
            f'opacity:{opacity:.2f};'
            f'animation-duration:{duration:.1f}s;'
            f'animation-delay:{delay:.1f}s;'
            f'">{chars_html}</div>'
        )
    return f'<div class="matrix-bg">{"".join(cols)}</div>'


# ── Theme CSS ─────────────────────────────────────────────────────────────────

st.markdown(
    """
    <style>
      :root {
        --matrix-green:  #00ff41;
        --matrix-dim:    #008f11;
        --matrix-glow:   rgba(0, 255, 65, 0.55);
        --matrix-bright: #d8ffe0;
        --matrix-fail:   #ff003c;
        --matrix-warn:   #fbbf24;
        --matrix-bg:     #000000;
      }

      html, body, .stApp {
        background: var(--matrix-bg) !important;
        color: var(--matrix-green) !important;
        font-family: 'JetBrains Mono', 'Courier New', monospace !important;
      }

      /* Matrix rain layer — sits BEHIND everything */
      .matrix-bg {
        position: fixed;
        top: 0; left: 0;
        width: 100vw;
        height: 100vh;
        overflow: hidden;
        z-index: 0;
        pointer-events: none;
        color: var(--matrix-green);
        font-family: 'Courier New', monospace;
        text-shadow: 0 0 4px var(--matrix-glow);
      }
      .matrix-bg .m-col {
        position: absolute;
        top: -150%;
        line-height: 1.05;
        animation-name: matrixfall;
        animation-timing-function: linear;
        animation-iteration-count: infinite;
        text-align: center;
        width: 1.4em;
      }
      @keyframes matrixfall {
        from { transform: translateY(0); }
        to   { transform: translateY(250vh); }
      }

      /* Make sure all main content sits ABOVE the rain */
      [data-testid="stAppViewContainer"],
      .block-container,
      [data-testid="stHeader"] {
        position: relative;
        z-index: 1;
        background: transparent !important;
      }

      /* Content darkening behind text so rain doesn't fight readability */
      .block-container {
        padding-top: 3rem !important;
        padding-bottom: 4rem !important;
        max-width: 900px !important;
        background:
          radial-gradient(ellipse at top, rgba(0,15,3,0.96), rgba(0,0,0,0.98) 70%) !important;
        border: 1px solid rgba(0, 255, 65, 0.18);
        border-radius: 4px;
        box-shadow:
          0 0 30px rgba(0, 255, 65, 0.05) inset,
          0 0 60px rgba(0, 255, 65, 0.1);
      }

      /* Headings — green phosphor glow */
      h1, h2, h3, h4 {
        color: var(--matrix-green) !important;
        font-family: 'Courier New', monospace !important;
        font-weight: 700 !important;
        letter-spacing: 1px !important;
        text-shadow: 0 0 10px var(--matrix-glow);
        text-transform: uppercase;
      }
      h1 { font-size: 1.9rem !important; }

      p, .stCaption, [data-testid="stCaptionContainer"], label {
        color: var(--matrix-dim) !important;
        font-family: 'Courier New', monospace !important;
        font-size: 0.85rem !important;
      }

      /* Dividers — green ASCII line */
      hr {
        border: none !important;
        height: 1px !important;
        background: repeating-linear-gradient(
          90deg,
          var(--matrix-green) 0 8px,
          transparent 8px 14px
        ) !important;
        opacity: 0.4 !important;
        margin: 1.8rem 0 !important;
      }

      /* RUN ALL — primary button, looks like a terminal command */
      .stButton > button[kind="primary"] {
        background: rgba(0, 30, 5, 0.85) !important;
        color: var(--matrix-green) !important;
        border: 1px solid var(--matrix-green) !important;
        border-radius: 0 !important;
        padding: 0.6rem 1.5rem !important;
        font-family: 'Courier New', monospace !important;
        font-weight: 700 !important;
        letter-spacing: 2px !important;
        text-transform: uppercase;
        box-shadow:
          0 0 8px var(--matrix-glow),
          inset 0 0 6px rgba(0, 255, 65, 0.15) !important;
        transition: all 0.15s ease !important;
      }
      .stButton > button[kind="primary"]:hover {
        background: rgba(0, 80, 15, 0.8) !important;
        color: var(--matrix-bright) !important;
        box-shadow:
          0 0 20px var(--matrix-green),
          inset 0 0 10px rgba(0, 255, 65, 0.3) !important;
      }

      /* Secondary buttons (per-SSP play, save settings) */
      .stButton > button:not([kind="primary"]) {
        background: transparent !important;
        color: var(--matrix-green) !important;
        border: 1px solid var(--matrix-dim) !important;
        border-radius: 0 !important;
        font-family: 'Courier New', monospace !important;
        font-weight: 700 !important;
        text-transform: uppercase;
        letter-spacing: 1px !important;
        transition: all 0.15s ease !important;
      }
      .stButton > button:not([kind="primary"]):hover {
        background: rgba(0, 50, 10, 0.5) !important;
        border-color: var(--matrix-green) !important;
        box-shadow: 0 0 12px var(--matrix-glow) !important;
      }

      /* Text inputs */
      .stTextInput > div > div > input {
        background: rgba(0, 20, 5, 0.7) !important;
        color: var(--matrix-green) !important;
        border: 1px solid var(--matrix-dim) !important;
        border-radius: 0 !important;
        font-family: 'Courier New', monospace !important;
        caret-color: var(--matrix-green);
      }
      .stTextInput > div > div > input:focus {
        border-color: var(--matrix-green) !important;
        box-shadow: 0 0 8px var(--matrix-glow) !important;
      }

      /* Expanders */
      [data-testid="stExpander"] {
        background: rgba(0, 20, 5, 0.45) !important;
        border: 1px solid var(--matrix-dim) !important;
        border-radius: 0 !important;
      }
      [data-testid="stExpander"] summary,
      [data-testid="stExpander"] summary span {
        color: var(--matrix-green) !important;
        font-family: 'Courier New', monospace !important;
        text-transform: uppercase;
        letter-spacing: 1px;
      }
      /* Hide Streamlit's chevron icon (falls back to text "keyboard_arrow_…"
         on machines where the Material Symbols font fails to load) and
         replace with a Unicode arrow we control. */
      [data-testid="stExpander"] summary svg,
      [data-testid="stExpander"] summary [data-testid="stIconMaterial"],
      [data-testid="stExpander"] summary span[class*="icon"]:not(.mx-cursor) {
        display: none !important;
      }
      [data-testid="stExpander"] summary::after {
        content: " ▼";
        color: var(--matrix-green);
        font-size: 0.7em;
        margin-left: 0.5rem;
        transition: transform 0.2s ease;
        display: inline-block;
      }
      [data-testid="stExpander"] details[open] summary::after {
        transform: rotate(180deg);
      }

      /* Alerts (success/error banners) */
      .stAlert {
        background: rgba(0, 30, 5, 0.75) !important;
        border: 1px solid var(--matrix-green) !important;
        border-radius: 0 !important;
        color: var(--matrix-green) !important;
        font-family: 'Courier New', monospace !important;
      }
      .stAlert [data-testid="stAlertContentError"],
      .stAlert[data-baseweb="notification"] {
        color: var(--matrix-green) !important;
      }

      /* Code blocks */
      .stCodeBlock, pre, code {
        background: rgba(0, 10, 0, 0.85) !important;
        color: var(--matrix-green) !important;
        border: 1px solid var(--matrix-dim) !important;
        border-radius: 0 !important;
        font-family: 'Courier New', monospace !important;
      }

      /* Links */
      a {
        color: var(--matrix-bright) !important;
        text-decoration: underline !important;
        text-shadow: 0 0 4px var(--matrix-glow);
      }

      [data-testid="stHeader"] { background: transparent !important; }

      /* ═══════════════ MATRIX ANIMATIONS ═══════════════ */

      /* Blinking cursor */
      @keyframes blink { 50% { opacity: 0; } }
      .mx-cursor {
        display: inline-block;
        animation: blink 1s steps(2) infinite;
        color: var(--matrix-green);
        text-shadow: 0 0 6px var(--matrix-glow);
      }

      /* Glitch flicker on running text */
      @keyframes glitch {
        0%, 100% { text-shadow: 0 0 6px var(--matrix-glow); transform: translateX(0); }
        20%      { text-shadow: 2px 0 #ff003c, -2px 0 var(--matrix-green); transform: translateX(-1px); }
        40%      { text-shadow: -2px 0 #ff003c, 2px 0 var(--matrix-green); transform: translateX(1px); }
        60%      { text-shadow: 0 0 6px var(--matrix-glow); transform: translateX(0); }
      }
      .mx-glitch {
        display: inline-block;
        animation: glitch 1.4s ease-in-out infinite;
        color: var(--matrix-green);
        font-weight: 700;
      }

      /* Decoding text — wave of brightness */
      @keyframes decode {
        0%, 100% { color: var(--matrix-dim);    text-shadow: none; }
        50%      { color: var(--matrix-bright); text-shadow: 0 0 10px var(--matrix-glow); }
      }
      .mx-decode {
        animation: decode 1.6s ease-in-out infinite;
      }

      /* Successful breach — pulse green halo */
      @keyframes breach {
        0%   { text-shadow: 0 0 0 transparent; transform: scale(1); }
        25%  { text-shadow: 0 0 22px var(--matrix-green); transform: scale(1.2); }
        100% { text-shadow: 0 0 8px var(--matrix-glow); transform: scale(1); }
      }
      .mx-breach {
        display: inline-block;
        animation: breach 0.7s ease-out 1;
        color: var(--matrix-green);
        font-weight: 700;
      }

      /* Failed access — red jitter */
      @keyframes denied {
        0%, 100% { transform: translateX(0); color: var(--matrix-fail); }
        20%      { transform: translateX(-3px); }
        40%      { transform: translateX(3px); }
        60%      { transform: translateX(-2px); }
        80%      { transform: translateX(2px); }
      }
      .mx-denied {
        display: inline-block;
        animation: denied 0.4s ease-in-out 1;
        color: var(--matrix-fail);
        font-weight: 700;
        text-shadow: 0 0 8px rgba(255, 0, 60, 0.7);
      }

      /* ═══════════════ CRT / AMBIENT POLISH ═══════════════ */

      /* Faint static scanlines over everything — classic phosphor monitor */
      .stApp::before {
        content: "";
        position: fixed;
        inset: 0;
        pointer-events: none;
        z-index: 9998;
        background: repeating-linear-gradient(
          0deg,
          rgba(0, 0, 0, 0.09) 0px,
          rgba(0, 0, 0, 0.09) 1px,
          transparent 1px,
          transparent 3px
        );
      }

      /* Slow sweeping scan band drifting down the screen */
      .stApp::after {
        content: "";
        position: fixed;
        left: 0; right: 0;
        top: 0;
        height: 90px;
        pointer-events: none;
        z-index: 9997;
        background: linear-gradient(
          180deg,
          transparent,
          rgba(0, 255, 65, 0.03),
          transparent
        );
        animation: scanband 10s linear infinite;
      }
      @keyframes scanband {
        from { transform: translateY(-90px); }
        to   { transform: translateY(100vh); }
      }

      /* CRT power-on flicker for the title (plays once per render) */
      @keyframes crt-on {
        0%   { opacity: 0; }
        12%  { opacity: 0.7; }
        22%  { opacity: 0.25; }
        38%  { opacity: 1; }
        48%  { opacity: 0.6; }
        62%  { opacity: 1; }
        100% { opacity: 1; }
      }
      h1 { animation: crt-on 0.8s ease-out 1; }

      /* Boot-up fade for the main panel */
      @keyframes bootfade {
        from { opacity: 0; transform: translateY(8px); }
        to   { opacity: 1; transform: translateY(0); }
      }
      .block-container { animation: bootfade 0.45s ease-out 1; }

      /* Breathing glow on the primary Run All button */
      @keyframes breathe {
        0%, 100% {
          box-shadow: 0 0 8px var(--matrix-glow),
                      inset 0 0 6px rgba(0, 255, 65, 0.15);
        }
        50% {
          box-shadow: 0 0 20px var(--matrix-glow),
                      inset 0 0 12px rgba(0, 255, 65, 0.28);
        }
      }
      .stButton > button[kind="primary"] {
        animation: breathe 3s ease-in-out infinite;
      }

      /* SSP rows — green edge sweep on hover */
      [data-testid="stHorizontalBlock"] {
        border-left: 2px solid transparent;
        padding-left: 6px;
        transition: background 0.2s ease, border-color 0.2s ease,
                    box-shadow 0.2s ease;
      }
      [data-testid="stHorizontalBlock"]:hover {
        background: linear-gradient(90deg, rgba(0, 255, 65, 0.06), transparent 70%);
        border-left-color: var(--matrix-green);
        box-shadow: inset 10px 0 14px -10px var(--matrix-glow);
      }

      /* Dividers — slow marching dashes (period matches the 14px gradient) */
      @keyframes dashmarch { to { background-position: 14px 0; } }
      hr { animation: dashmarch 1.8s linear infinite; }

      /* History rows — nudge + tint on hover */
      .mx-histrow {
        transition: background 0.15s ease, padding-left 0.15s ease;
      }
      .mx-histrow:hover {
        background: rgba(0, 255, 65, 0.05);
        padding-left: 8px !important;
      }

      /* Header image — phosphor frame */
      [data-testid="stImage"] img {
        border: 1px solid rgba(0, 255, 65, 0.25);
        box-shadow: 0 0 28px rgba(0, 255, 65, 0.12);
      }

      /* Expander — glow on hover */
      [data-testid="stExpander"]:hover {
        border-color: var(--matrix-green) !important;
        box-shadow: 0 0 12px rgba(0, 255, 65, 0.15);
      }

      /* Accessibility: kill all motion for users who asked for it */
      @media (prefers-reduced-motion: reduce) {
        *, *::before, *::after {
          animation-duration: 0.01ms !important;
          animation-iteration-count: 1 !important;
          transition-duration: 0.01ms !important;
        }
        .matrix-bg { display: none; }
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# Drop the rain layer (renders once per page load; columns are randomised each time)
st.markdown(matrix_rain(), unsafe_allow_html=True)


# ── Header ────────────────────────────────────────────────────────────────────

_header_img = Path(__file__).parent.parent / "assets" / "matrix-header.png"
if _header_img.exists():
    # Source is 1254×627 (2:1). width=400 gives ≈200px tall. Centered via columns.
    _l, _c, _r = st.columns([1, 1.2, 1])
    with _c:
        st.image(str(_header_img), width=400)

st.markdown(
    "<h1 style='margin-top:1rem;'>◉ &nbsp; SSP Revenue Reports <span class='mx-cursor'>_</span></h1>"
    f"<p style='color:var(--matrix-dim);'>"
    f"{len(SSPS)} ad networks · monthly revenue sync"
    "</p>",
    unsafe_allow_html=True,
)

# ── Data health ───────────────────────────────────────────────────────────────
# Reads every SSP's sheet and flags syncs that have stopped (newest date too old)
# or left holes (missing days). Based on the sheets themselves, so it still works
# after a reboot wipes the run history. Cached for 10 minutes; cleared after a run.

@st.cache_data(ttl=600, show_spinner="Checking sheet health…")
def _load_health() -> list[dict]:
    return health.check_all(SSPS)


try:
    _health = _load_health()
    _health_err = None
except Exception as _e:
    _health, _health_err = [], str(_e)

# One entry per runner row; an SSP with two sheets (Equativ) takes the worse one.
_RANK = {"ok": 0, "gaps": 1, "stale": 2, "error": 2}
health_by_ssp: dict[str, list[dict]] = {}
for _h in _health:
    health_by_ssp.setdefault(_h["name"].split(" (")[0], []).append(_h)


def _health_badge(name: str) -> str:
    items = health_by_ssp.get(name)
    if not items:
        return "<span style='color:var(--matrix-dim); font-family:Courier New,monospace;'>Idle</span>"
    worst = max(items, key=lambda h: _RANK.get(h["status"], 2))
    newest = worst.get("newest") or "—"
    if worst["status"] == "ok":
        return (f"<span style='color:var(--matrix-dim); font-family:Courier New,monospace;'>"
                f"● Healthy · data to {newest}</span>")
    if worst["status"] == "gaps":
        return (f"<span style='color:var(--matrix-warn); font-family:Courier New,monospace;'>"
                f"▲ Missing days · data to {newest}</span>")
    return (f"<span style='color:var(--matrix-fail); font-family:Courier New,monospace;'>"
            f"✗ {'Stale ' + str(worst['age_days']) + 'd' if worst.get('age_days') is not None else 'Check failed'}"
            f" · data to {newest}</span>")


_problems = [h for h in _health if h["status"] != "ok"]
if _health_err:
    st.caption(f"Sheet health check unavailable: {_health_err[:150]}")
elif _problems:
    _stale = sum(1 for h in _problems if h["status"] in ("stale", "error"))
    _gaps = len(_problems) - _stale
    _parts = ([f"{_stale} not updating"] if _stale else []) + ([f"{_gaps} with missing days"] if _gaps else [])
    st.error(f"⚠ {len(_problems)} sheet(s) need attention: {', '.join(_parts)}.")
    with st.expander("Show sheet health details", expanded=False):
        for h in sorted(_problems, key=lambda h: -_RANK.get(h["status"], 2)):
            st.markdown(f"**{h['name']}**: {h['message']}")
        st.caption(f"Missing days are checked over the last {health.LOOKBACK_DAYS} days. "
                   "Days older than an SSP's pull window (often 30 days) won't refill "
                   "on their own and need a manual export.")
else:
    st.success("✓ All sheets are up to date with no missing days.")

# ── Run controls ──────────────────────────────────────────────────────────────

col_run, _ = st.columns([1.4, 2.6])
run_all_clicked = col_run.button(
    "▶ Run All Reports", type="primary", use_container_width=True
)

st.divider()

# Per-SSP row: name | execute | status | time
play_clicked_for: str | None = None
status_placeholders: dict[str, dict] = {}

for name, _ in SSPS:
    cols = st.columns([1.5, 0.6, 2.4, 0.8])
    cols[0].markdown(
        f"<div style='padding-top:0.45rem; font-family:Courier New,monospace; "
        f"color:var(--matrix-green); letter-spacing:1px; font-weight:700;'>"
        f"{name}</div>",
        unsafe_allow_html=True,
    )
    if cols[1].button("▶", key=f"play_{name}", help=f"Run only {name}"):
        play_clicked_for = name
    status_placeholders[name] = {
        "status": cols[2].empty(),
        "time":   cols[3].empty(),
    }
    status_placeholders[name]["status"].markdown(_health_badge(name), unsafe_allow_html=True)
    status_placeholders[name]["time"].markdown("")

summary_placeholder = st.empty()
detail_placeholder = st.empty()


# ── Run logic ─────────────────────────────────────────────────────────────────

# Matrix-flavored sysop messages — one randomly chosen per running SSP.
MATRIX_LINES = [
    "decrypting publisher signature",
    "tracing connection through 7 proxies",
    "bypassing firewall layer 3",
    "decoding ad-server hex stream",
    "loading kung fu",
    "following the white rabbit",
    "interfacing with the construct",
    "recompiling the matrix",
    "consulting the oracle",
    "wake up neo",
    "the spoon does not exist",
    "there is no impression count",
    "free your mind",
    "deja vu — patch deployed",
    "phasing through CPM gates",
    "establishing handshake with the source",
    "extracting payload from carrier signal",
    "spawning subroutines",
    "rendering the desert of the real",
    "choose the red pill",
    "cracking 256-bit publisher hash",
    "dodging packet collisions",
    "rerouting via Zion uplink",
]

ssps_to_run: list[tuple[str, object]] = []
if run_all_clicked:
    ssps_to_run = list(SSPS)
elif play_clicked_for:
    ssps_to_run = [(n, f) for n, f in SSPS if n == play_clicked_for]

if ssps_to_run:
    results = []
    for name, folder in ssps_to_run:
        line = random.choice(MATRIX_LINES)
        status_placeholders[name]["status"].markdown(
            f"<span class='mx-glitch'>Running…</span> "
            f"<span class='mx-decode' style='font-style:italic;'>"
            f"{line}<span class='mx-cursor'>_</span></span>",
            unsafe_allow_html=True,
        )
        status_placeholders[name]["time"].markdown(
            "<div style='padding-top:0.45rem; color:var(--matrix-warn); "
            "font-family:Courier New,monospace;' class='mx-glitch'>///</div>",
            unsafe_allow_html=True,
        )

        result = run_one(name, folder)
        results.append(result)

        if result["ok"]:
            # A run can succeed yet leave holes older than its pull window, so
            # re-check this SSP's sheet(s) right away and say so on the row.
            _note = ""
            try:
                from googleapiclient.discovery import build as _build
                _svc = _build("sheets", "v4", credentials=health._credentials(), cache_discovery=False)
                _hs = [health.check_sheet(_svc, lbl, sid) for lbl, sid in health.sheets_for(name, folder)]
                _bad = [h for h in _hs if h["status"] != "ok"]
                if _bad:
                    _note = (" <span style='color:var(--matrix-warn); font-size:0.78em;'>▲ "
                             + "; ".join(h["message"] for h in _bad)[:90] + "</span>")
                    result["output"] += "\n\nSHEET HEALTH WARNING:\n" + "\n".join(
                        f"  {h['name']}: {h['message']}" for h in _bad)
            except Exception:
                pass
            status_placeholders[name]["status"].markdown(
                "<span class='mx-breach'>● Success</span>" + _note,
                unsafe_allow_html=True,
            )
        else:
            status_placeholders[name]["status"].markdown(
                f"<span class='mx-denied'>● Failed</span> "
                f"<code style='color:var(--matrix-fail); font-size:0.78em; "
                f"background:transparent; border:none;'>{result['error'][:60]}</code>",
                unsafe_allow_html=True,
            )
        status_placeholders[name]["time"].markdown(
            f"<div style='color:var(--matrix-dim); font-size:0.85em; padding-top:0.45rem; "
            f"font-family:Courier New,monospace;'>{result['elapsed']:.1f}s</div>",
            unsafe_allow_html=True,
        )

    save_run(results)
    _load_health.clear()   # sheets just changed; re-check on the next page load
    ok = sum(1 for r in results if r["ok"])
    total = len(results)
    if ok == total:
        if total == 1:
            summary_placeholder.success(f"{results[0]['name']} succeeded.")
        else:
            summary_placeholder.success(f"All {ok}/{total} reports succeeded.")
    else:
        summary_placeholder.error(f"{ok}/{total} succeeded — details below.")

    # Render the output expander directly (the st.empty() placeholder approach
    # was hiding it). Auto-open when there were any failures so the error is
    # visible without needing to click anything.
    any_failed = any(not r["ok"] for r in results)
    with st.expander("Show full output", expanded=any_failed):
        for r in results:
            mark = "●" if r["ok"] else "●"
            color = "var(--matrix-green)" if r["ok"] else "var(--matrix-fail)"
            st.markdown(
                f"<h3 style='color:{color};'>{mark} {r['name']} "
                f"<span style='color:var(--matrix-dim); font-size:0.7em;'>"
                f"· {r['elapsed']:.1f}s</span></h3>",
                unsafe_allow_html=True,
            )
            st.code(r["output"] or "(no output)", language="text")


# ── History ───────────────────────────────────────────────────────────────────

st.divider()
st.markdown(
    "<h3>Recent runs</h3>",
    unsafe_allow_html=True,
)

history = load_history()
if not history:
    st.caption("No runs recorded yet.")
else:
    for entry in history[:15]:
        ts = entry["timestamp"].replace("T", " ")
        ok_count = sum(1 for r in entry["results"] if r["ok"])
        total    = len(entry["results"])
        per_ssp_parts = []
        for r in entry["results"]:
            color = "var(--matrix-green)" if r["ok"] else "var(--matrix-fail)"
            mark  = "✓" if r["ok"] else "✗"
            per_ssp_parts.append(
                f"<span style='color:{color}; font-size:0.85em; font-family:Courier New,monospace;'>"
                f"{mark} {r['name']}</span>"
            )
        per_ssp = "  ".join(per_ssp_parts)
        st.markdown(
            f"<div class='mx-histrow' style='padding:0.4rem 0; "
            f"border-bottom:1px dashed rgba(0,255,65,0.12); "
            f"font-family:Courier New,monospace;'>"
            f"<span style='color:var(--matrix-dim); font-size:0.85em;'>{ts}</span>  "
            f"{per_ssp}  "
            f"<span style='color:var(--matrix-dim); font-size:0.8em; float:right;'>"
            f"[{ok_count}/{total}]</span>"
            f"</div>",
            unsafe_allow_html=True,
        )

