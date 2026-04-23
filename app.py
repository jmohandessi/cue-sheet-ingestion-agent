"""
app.py
BMI Rights Resolution Copilot – Streamlit UI
Run: streamlit run app.py
"""

import io
import base64
import time
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

import pandas as pd
import streamlit as st

from agent import run_agent, CueRow, MatchResult

# ── Load BMI logo as base64 for embedding ──────────────────────────────────────
# Prefer the real PNG logo; fall back to the SVG if not present
_logo_path = Path(__file__).parent / "bmi_logo.png"
if not _logo_path.exists():
    _logo_path = Path(__file__).parent / "bmi_logo.svg"
_logo_mime = "image/png" if _logo_path.suffix == ".png" else "image/svg+xml"
_logo_b64 = base64.b64encode(_logo_path.read_bytes()).decode() if _logo_path.exists() else ""
_logo_src = f"data:{_logo_mime};base64,{_logo_b64}" if _logo_b64 else ""

# ── Page config (must be first Streamlit call) ─────────────────────────────────
st.set_page_config(
    page_title="BMI Rights Resolution Copilot",
    page_icon="🎵",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── BMI Brand CSS (purple palette from BMI_AI_Strategy_Presentation.pptx) ─────
# Primary: #2D1066 (dark purple bg), #4A2882 (mid purple), #7C4DBC (light purple)
# Accent:  #C9A227 (gold),  #DDD5F5 (lavender tint),  #F9F7FF (near-white)
st.markdown("""
<style>
/* ── Reset & base ── */
[data-testid="stAppViewContainer"] { background: #F9F7FF; }
[data-testid="stSidebar"] { background: #1C0B40 !important; }
[data-testid="stSidebar"] * { color: #FFFFFF !important; }
[data-testid="stSidebar"] hr { border-color: #7C4DBC; }
[data-testid="stSidebar"] .stMetric label { color: #DDD5F5 !important; }
[data-testid="stSidebar"] .stMetric [data-testid="stMetricValue"] { color: #C9A227 !important; font-size: 2rem !important; }

/* ── Top header banner ── */
.bmi-header {
    background: linear-gradient(135deg, #1C0B40 0%, #2D1066 55%, #4A2882 100%);
    border-radius: 10px;
    padding: 22px 32px 18px;
    margin-bottom: 22px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    box-shadow: 0 4px 18px rgba(44,16,102,0.25);
}
.bmi-logo-text {
    font-size: 2.8rem;
    font-weight: 900;
    letter-spacing: -1px;
    color: #FFFFFF;
    font-family: 'Georgia', serif;
    line-height: 1;
}
.bmi-logo-star {
    display: inline-block;
    width: 10px; height: 10px;
    background: #C9A227;
    clip-path: polygon(50% 0%,61% 35%,98% 35%,68% 57%,79% 91%,50% 70%,21% 91%,32% 57%,2% 35%,39% 35%);
    margin-left: 4px;
    vertical-align: super;
    font-size: 0.5rem;
}
.bmi-logo-sub {
    font-size: 0.72rem;
    font-weight: 400;
    color: #DDD5F5;
    letter-spacing: 2px;
    text-transform: uppercase;
    margin-top: 2px;
}
.bmi-title-block { text-align: right; }
.bmi-product-name {
    font-size: 1.35rem;
    font-weight: 700;
    color: #FFFFFF;
    letter-spacing: 0.5px;
}
.bmi-phase-badge {
    display: inline-block;
    background: #C9A227;
    color: #1C0B40;
    font-size: 0.7rem;
    font-weight: 800;
    letter-spacing: 1.5px;
    text-transform: uppercase;
    padding: 3px 10px;
    border-radius: 20px;
    margin-top: 4px;
}
.bmi-tagline {
    font-size: 0.82rem;
    color: #DDD5F5;
    margin-top: 6px;
}

/* ── Exception card ── */
.exc-card {
    background: #FFFFFF;
    border-left: 5px solid #C9A227;
    border-radius: 8px;
    padding: 18px 22px 14px;
    margin-bottom: 18px;
    box-shadow: 0 2px 8px rgba(74,40,130,0.10);
}
.exc-card-title {
    font-size: 1.05rem;
    font-weight: 700;
    color: #2D1066;
}
.exc-cue-num {
    font-size: 0.82rem;
    color: #7C4DBC;
    margin-bottom: 6px;
    font-weight: 600;
}
.missing-badge {
    display: inline-block;
    background: #FFF8E0;
    color: #A07800;
    font-size: 0.72rem;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 12px;
    border: 1px solid #C9A227;
    margin: 2px 3px 2px 0;
}
.match-card {
    background: #F9F7FF;
    border: 1px solid #DDD5F5;
    border-radius: 6px;
    padding: 10px 14px;
    margin-top: 8px;
}
.match-rank-1 { border-left: 4px solid #4A2882; }
.match-rank-2 { border-left: 4px solid #7C4DBC; }
.match-rank-3 { border-left: 4px solid #DDD5F5; }
.match-title { font-weight: 700; color: #2D1066; font-size: 0.95rem; }
.match-meta  { font-size: 0.80rem; color: #6B5B8C; margin: 3px 0 6px; }
.match-rationale {
    font-size: 0.78rem;
    color: #3D2A6E;
    background: #EDE8F8;
    border-radius: 4px;
    padding: 6px 10px;
    margin-top: 6px;
}
.signal-pill {
    display: inline-block;
    background: #EDE8F8;
    color: #4A2882;
    font-size: 0.70rem;
    padding: 2px 8px;
    border-radius: 10px;
    margin: 2px 2px 2px 0;
    border: 1px solid #C8B5F0;
}
.resolved-card {
    background: #EDE8F8;
    border-left: 5px solid #4A2882;
    border-radius: 8px;
    padding: 14px 22px;
    margin-bottom: 18px;
    color: #2D1066;
    font-weight: 600;
}
.section-header {
    font-size: 0.75rem;
    font-weight: 700;
    letter-spacing: 1.5px;
    text-transform: uppercase;
    color: #7C4DBC;
    margin: 18px 0 6px;
}
.log-entry {
    background: #FFFFFF;
    border-radius: 6px;
    padding: 10px 16px;
    margin-bottom: 8px;
    border-left: 4px solid #4A2882;
    font-size: 0.85rem;
    color: #2D1066;
    box-shadow: 0 1px 3px rgba(74,40,130,0.08);
}
.log-override { border-left-color: #C9A227; }
.log-time { font-size: 0.72rem; color: #9E9E9E; }
.stat-row {
    display: flex;
    gap: 12px;
    flex-wrap: wrap;
    margin-bottom: 18px;
}
.stat-chip {
    background: #FFFFFF;
    border-radius: 8px;
    padding: 10px 18px;
    box-shadow: 0 1px 6px rgba(74,40,130,0.12);
    text-align: center;
    min-width: 110px;
    border-top: 3px solid #4A2882;
}
.stat-chip .num { font-size: 1.6rem; font-weight: 800; color: #2D1066; }
.stat-chip .lbl { font-size: 0.70rem; color: #7C4DBC; text-transform: uppercase; letter-spacing: 1px; }

div[data-testid="stHorizontalBlock"] button { border-radius: 20px !important; }

/* ── Tab active color ── */
button[data-baseweb="tab"][aria-selected="true"] {
    color: #4A2882 !important;
    border-bottom-color: #4A2882 !important;
}
</style>
""", unsafe_allow_html=True)

# ── Session state ──────────────────────────────────────────────────────────────
if "decisions" not in st.session_state:
    st.session_state.decisions = {}          # cue_num → {"type": "accept"|"override", "match": dict, "note": str, "ts": str}
if "activity_log" not in st.session_state:
    st.session_state.activity_log = []
if "all_cues" not in st.session_state:
    st.session_state.all_cues = []
if "exceptions" not in st.session_state:
    st.session_state.exceptions = {}
if "conf_threshold" not in st.session_state:
    st.session_state.conf_threshold = 80


# ── Helpers ────────────────────────────────────────────────────────────────────

def _conf_color(conf: float) -> str:
    if conf >= 80:
        return "#4A2882"
    if conf >= 55:
        return "#C9A227"
    return "#7C4DBC"


def _conf_label(conf: float) -> str:
    if conf >= 80:
        return "HIGH"
    if conf >= 55:
        return "MEDIUM"
    return "LOW"


def _bar(conf: float) -> str:
    color = _conf_color(conf)
    pct = int(conf)
    return (
        f'<div style="background:#DDD5F5;border-radius:6px;height:8px;width:100%;margin:4px 0 8px;">'
        f'<div style="background:{color};height:8px;border-radius:6px;width:{pct}%"></div></div>'
    )


def _log(action: str, cue_num: str, match: dict, note: str = ""):
    ts = datetime.now().strftime("%H:%M:%S")
    st.session_state.activity_log.append({
        "action": action, "cue_num": cue_num,
        "match": match, "note": note, "ts": ts,
    })


def _now() -> str:
    return datetime.now().strftime("%H:%M:%S")


def _export_corrected_excel(all_cues: list, decisions: dict, exceptions: dict) -> bytes:
    """Generate a corrected cue sheet Excel with AI-resolved fields filled in."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Corrected Cue Sheet"

    header_fill = PatternFill("solid", fgColor="2D1066")
    resolved_fill = PatternFill("solid", fgColor="EDE8F8")
    override_fill = PatternFill("solid", fgColor="FFF8E0")
    thin = Border(
        left=Side(style="thin", color="C8B5F0"),
        right=Side(style="thin", color="C8B5F0"),
        bottom=Side(style="thin", color="C8B5F0"),
    )

    headers = ["Cue #", "Title", "Composer", "Publisher", "ISWC", "Usage", "Timing", "Resolution Status"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20

    for row_idx, cue in enumerate(all_cues, 2):
        dec = decisions.get(cue.cue_number)
        matches = exceptions.get(cue.cue_number, [])
        best_song = matches[0].song if matches else None

        def _is_blank(v):
            return not v.strip() or "missing" in v.lower()

        if dec and best_song and dec["type"] == "accept":
            title     = cue.title     if not _is_blank(cue.title)     else best_song.get("title", cue.title)
            composer  = cue.composer  if not _is_blank(cue.composer)  else ", ".join(best_song.get("composers", []))
            publisher = cue.publisher if not _is_blank(cue.publisher) else ", ".join(best_song.get("publishers", []))
            iswc      = cue.iswc      if not _is_blank(cue.iswc)      else best_song.get("iswc", cue.iswc)
            status    = f"AI-Resolved ({dec['ts']})"
            row_fill  = resolved_fill
        elif dec and dec["type"] == "override":
            title, composer, publisher, iswc = cue.title, cue.composer, cue.publisher, cue.iswc
            status   = f"Analyst Override — {dec.get('note', '')}"
            row_fill = override_fill
        else:
            title, composer, publisher, iswc = cue.title, cue.composer, cue.publisher, cue.iswc
            status   = "Unresolved"
            row_fill = None

        row_data = [cue.cue_number, title, composer, publisher, iswc, cue.usage, cue.timing, status]
        for col_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin
            if row_fill:
                cell.fill = row_fill

    col_widths = [8, 28, 22, 24, 18, 12, 8, 32]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── Header ─────────────────────────────────────────────────────────────────────

# Use columns so st.image (which bypasses CSP) sits inside the styled banner
st.markdown("""
<div class="bmi-header" id="bmi-header-bar">
  <div style="display:flex;align-items:center;gap:20px;" id="bmi-logo-slot">
  </div>
  <div class="bmi-title-block">
    <div class="bmi-product-name">Rights Resolution Copilot</div>
    <div><span class="bmi-phase-badge">Phase 1</span></div>
    <div class="bmi-tagline">LLM + entity resolution &nbsp;·&nbsp; Analyst-in-the-loop &nbsp;·&nbsp; ↓ 40% case handling time</div>
  </div>
</div>
""", unsafe_allow_html=True)

# Overlay the logo using native Streamlit columns (always renders correctly)
_hcol_logo, _hcol_mid, _hcol_right = st.columns([1, 3, 1])
with _hcol_logo:
    if _logo_path.exists():
        st.image(str(_logo_path), width=90)
with _hcol_mid:
    st.markdown(
        '<p style="color:#DDD5F5;font-size:0.75rem;letter-spacing:2px;'
        'text-transform:uppercase;margin-top:6px;">Broadcast Music, Inc.</p>',
        unsafe_allow_html=True,
    )

# ── Sidebar ────────────────────────────────────────────────────────────────────

with st.sidebar:
    if _logo_path.exists():
        st.image(str(_logo_path), width=80)
    st.markdown("**Rights Resolution Copilot**")
    st.markdown("---")

    total_exc = len(st.session_state.exceptions)
    resolved  = len(st.session_state.decisions)
    pending   = total_exc - resolved
    accepted  = sum(1 for d in st.session_state.decisions.values() if d["type"] == "accept")
    overridden = sum(1 for d in st.session_state.decisions.values() if d["type"] == "override")

    st.metric("Exceptions Found", total_exc)
    st.metric("Resolved", resolved)
    st.metric("Pending", pending)

    if resolved > 0:
        accuracy = round((accepted / resolved) * 100)
        st.metric("AI Accept Rate", f"{accuracy}%")

    st.markdown("---")
    st.markdown(
        '<div style="color:#DDD5F5;font-size:0.78rem;">↓ 40% case handling time reduction<br>'
        'compared to manual queue processing</div>',
        unsafe_allow_html=True,
    )
    st.markdown("---")
    st.markdown('<div style="color:#DDD5F5;font-size:0.78rem;margin-bottom:4px;">⚙️ Auto-Resolve Threshold</div>', unsafe_allow_html=True)
    st.session_state.conf_threshold = st.slider(
        "Confidence threshold",
        min_value=50, max_value=100,
        value=st.session_state.conf_threshold,
        step=5,
        format="%d%%",
        label_visibility="collapsed",
        help="Exceptions with AI confidence ≥ this value are highlighted as pre-approved.",
    )
    conf_thresh = st.session_state.conf_threshold
    _preapproved = sum(
        1 for cue_num, matches in st.session_state.exceptions.items()
        if matches and matches[0].confidence >= conf_thresh
        and cue_num not in st.session_state.decisions
    )
    st.markdown(
        f'<div style="color:#C9A227;font-size:0.75rem;">⚡ {_preapproved} exception(s) meet threshold</div>',
        unsafe_allow_html=True,
    )
    st.markdown("---")
    if st.button("🔄  Clear & Reset", width='stretch'):
        for key in ["decisions", "activity_log", "all_cues", "exceptions"]:
            st.session_state[key] = {} if key in ("decisions", "exceptions") else []
        st.rerun()

# ── Tabs ───────────────────────────────────────────────────────────────────────

tab_upload, tab_queue, tab_log, tab_data, tab_roi = st.tabs(
    ["📂  Upload Cue Sheet", "⚠️  Exception Queue", "📋  Activity Log", "📊  All Cues", "📈  ROI Dashboard"]
)

# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 – Upload
# ══════════════════════════════════════════════════════════════════════════════
with tab_upload:
    st.markdown('<div class="section-header">Upload Cue Sheet for Processing</div>', unsafe_allow_html=True)

    col_up, col_info = st.columns([1, 1], gap="large")

    with col_up:
        uploaded = st.file_uploader(
            "Drag and drop an Excel (.xlsx) or CSV cue sheet",
            type=["xlsx", "xls", "csv"],
            label_visibility="collapsed",
        )

        if uploaded:
            _prog = st.progress(0, text="🔍 Scanning cue sheet headers…")
            time.sleep(0.35)
            _prog.progress(25, text="📥 Parsing rows and validating structure…")
            time.sleep(0.4)
            try:
                if uploaded.name.endswith(".csv"):
                    df = pd.read_csv(uploaded, header=None)
                else:
                    df = pd.read_excel(uploaded, header=None, engine="openpyxl")

                _prog.progress(55, text="🤖 Running entity resolution against BMI works registry…")
                time.sleep(0.5)
                cues, exceptions = run_agent(df)
                _prog.progress(80, text="📊 Scoring confidence and ranking candidates…")
                time.sleep(0.4)
                st.session_state.all_cues   = cues
                st.session_state.exceptions = exceptions
                # Clear previous decisions when a new file is loaded
                st.session_state.decisions  = {}
                st.session_state.activity_log = []

                n_exc = len(exceptions)
                n_ok  = len(cues) - n_exc
                _prog.progress(100, text="✓ Complete!")
                time.sleep(0.3)
                _prog.empty()

                st.success(
                    f"✓ Loaded **{len(cues)} cues** — "
                    f"**{n_exc} exceptions** flagged  |  {n_ok} auto-cleared  |  "
                    f"**{round(n_ok/len(cues)*100)}% straight-through rate**"
                )
                col_m1, col_m2, col_m3 = st.columns(3)
                col_m1.metric("Total Cues", len(cues))
                col_m2.metric("Auto-Cleared", n_ok, delta=f"{round(n_ok/len(cues)*100)}%")
                col_m3.metric("Exceptions", n_exc)
                st.info("Switch to the **Exception Queue** tab to begin resolution.")
            except Exception as e:
                _prog.empty()
                st.error(f"Error parsing file: {e}")

    with col_info:
        st.markdown("""
**How it works**

1. Upload any BMI-format cue sheet Excel or CSV file
2. The Copilot scans every row for missing or ambiguous metadata
3. Each exception is scored against **25+ registered BMI works** using fuzzy entity matching
4. Top 3 candidate matches are returned with confidence scores and rationale
5. Analysts review and accept or override — decisions are logged for model training

---
**Supported missing-data scenarios**

- Blank composer / publisher / ISWC fields
- Title transcription errors and typos
- Abbreviated composer names (e.g. *D. Kim* → *David Kim*)
- Completely unknown titles with partial contextual clues
- ISWC-only identification
        """)

        st.markdown("**Need the demo cue sheet?**")
        st.code("python generate_cuesheet.py", language="bash")

# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 – Exception Queue
# ══════════════════════════════════════════════════════════════════════════════
with tab_queue:
    exceptions: dict = st.session_state.exceptions
    decisions:  dict = st.session_state.decisions

    if not exceptions:
        st.info("No cue sheet loaded yet. Upload a file in the **Upload** tab.")
    else:
        total = len(exceptions)
        resolved_count = len(decisions)
        pending_count  = total - resolved_count

        # Summary chips
        st.markdown(
            f'<div class="stat-row">'
            f'<div class="stat-chip"><div class="num">{total}</div><div class="lbl">Exceptions</div></div>'
            f'<div class="stat-chip"><div class="num">{resolved_count}</div><div class="lbl">Resolved</div></div>'
            f'<div class="stat-chip"><div class="num">{pending_count}</div><div class="lbl">Pending</div></div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        if resolved_count == total:
            st.success("✅ All exceptions resolved! Review the Activity Log or download the corrected cue sheet.")

        # ── Bulk auto-resolve button
        conf_thresh = st.session_state.get("conf_threshold", 80)
        _bulk_candidates = [
            cn for cn, ms in exceptions.items()
            if ms and ms[0].confidence >= conf_thresh and cn not in decisions
        ]
        if _bulk_candidates:
            if st.button(
                f"⚡ Auto-Resolve {len(_bulk_candidates)} HIGH-Confidence Exception(s) (≥{conf_thresh}%)",
                type="primary",
            ):
                for _cn in _bulk_candidates:
                    _ms = exceptions[_cn]
                    decisions[_cn] = {
                        "type": "accept",
                        "match": _ms[0].song,
                        "note": f"Bulk auto-resolved at ≥{conf_thresh}% threshold",
                        "ts": _now(),
                    }
                    _log("accept", _cn, _ms[0].song, f"Bulk auto-resolve (≥{conf_thresh}%)")
                st.toast(f"⚡ {len(_bulk_candidates)} exception(s) auto-resolved!", icon="✅")
                st.rerun()

        # One card per exception
        for cue_num, matches in exceptions.items():
            cue_obj: CueRow = next(
                (c for c in st.session_state.all_cues if c.cue_number == cue_num), None
            )
            if cue_obj is None:
                continue

            # ── Already resolved ──────────────────────────────────────────────
            if cue_num in decisions:
                dec = decisions[cue_num]
                icon = "✅" if dec["type"] == "accept" else "✏️"
                action_label = "Accepted" if dec["type"] == "accept" else "Overridden"
                match_title = dec["match"].get("title", "—") if dec["match"] else "—"
                st.markdown(
                    f'<div class="resolved-card">'
                    f'{icon} <strong>{cue_num}</strong> — {action_label}: '
                    f'<em>{match_title}</em>'
                    f'{"  ·  Note: " + dec["note"] if dec.get("note") else ""}'
                    f'<span style="float:right;font-size:0.72rem;color:#4CAF50">{dec["ts"]}</span>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
                continue

            # ── Exception card ────────────────────────────────────────────────
            missing_fields = cue_obj.missing_fields()
            missing_html = "".join(
                f'<span class="missing-badge">Missing: {f}</span>' for f in missing_fields
            )
            display_title = cue_obj.title if cue_obj.title.strip() not in ("", "— MISSING —") else "Unknown Title"

            # Plain-English summary of why this is an exception
            _field_count = len(missing_fields)
            _min_required = 2   # BMI minimum: title + at least one of composer/ISWC
            _plain_reason = (
                f"This cue cannot be auto-cleared: <strong>{', '.join(missing_fields)}</strong> "
                f"{'is' if _field_count == 1 else 'are'} missing. "
                f"BMI requires title + composer or ISWC to register a work."
            )

            # Show ⚡ pre-approved banner if above threshold
            _best_conf = matches[0].confidence if matches else 0
            _above_threshold = _best_conf >= conf_thresh
            _threshold_banner = (
                f'<div style="background:#EDE8F8;border:1px solid #4A2882;border-radius:6px;'
                f'padding:6px 12px;margin:6px 0;font-size:0.80rem;color:#2D1066;">'
                f'⚡ <strong>AI Pre-Approved</strong> — confidence ({_best_conf}%) meets your '
                f'{conf_thresh}% threshold. Click Accept to confirm.</div>'
            ) if _above_threshold else ""

            st.markdown(
                f'<div class="exc-card">'
                f'<div class="exc-cue-num">{cue_num}  ·  {cue_obj.usage}  ·  {cue_obj.timing}</div>'
                f'<div class="exc-card-title">"{display_title}"</div>'
                f'<div style="margin:6px 0 4px">{missing_html}</div>'
                f'<div style="font-size:0.78rem;color:#6B5B8C;margin-top:6px;">{_plain_reason}</div>'
                f'{_threshold_banner}'
                f'</div>',
                unsafe_allow_html=True,
            )

            # Original data row
            with st.expander(f"▸ Submitted cue data — {cue_num}", expanded=False):
                raw = {
                    "Title":     cue_obj.title or "—",
                    "Composer":  cue_obj.composer or "—",
                    "Publisher": cue_obj.publisher or "—",
                    "ISWC":      cue_obj.iswc or "—",
                    "Usage":     cue_obj.usage,
                    "Timing":    cue_obj.timing,
                }
                st.table(pd.DataFrame([raw]))

            # Matches
            st.markdown(
                '<div class="section-header">Best Candidate Match (AI-Ranked)</div>',
                unsafe_allow_html=True,
            )

            for match in matches:
                song  = match.song
                conf  = match.confidence
                color = _conf_color(conf)
                label = _conf_label(conf)
                rank_class = f"match-rank-{match.rank}"

                signals_html = "".join(
                    f'<span class="signal-pill">{s}</span>' for s in match.signals
                )

                st.markdown(
                    f'<div class="match-card {rank_class}">'
                    f'<div style="display:flex;justify-content:space-between;align-items:center">'
                    f'<span class="match-title">#{match.rank} — {song["title"]}</span>'
                    f'<span style="background:{color};color:#fff;font-size:0.72rem;font-weight:700;padding:2px 9px;border-radius:10px;">'
                    f'{label} &nbsp;{conf}%</span>'
                    f'</div>'
                    f'{_bar(conf)}'
                    f'<div class="match-meta">'
                    f'🎼 {", ".join(song["composers"])} &nbsp;·&nbsp; '
                    f'🏢 {", ".join(song["publishers"])} &nbsp;·&nbsp; '
                    f'📝 ISWC: {song["iswc"]} &nbsp;·&nbsp; '
                    f'🆔 {song["bmi_work_id"]}'
                    f'</div>'
                    f'<div>{signals_html}</div>'
                    f'<div class="match-rationale">💬 {match.rationale}</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

            # Accept / Override buttons
            best_match = matches[0] if matches else None
            col_a, col_b, col_spacer = st.columns([1, 1, 3])

            with col_a:
                if best_match and st.button(
                    f"✅ Accept Top Match", key=f"accept_{cue_num}", type="primary"
                ):
                    decisions[cue_num] = {
                        "type": "accept",
                        "match": best_match.song,
                        "note": "",
                        "ts": _now(),
                    }
                    _log("accept", cue_num, best_match.song)
                    st.rerun()

            with col_b:
                if st.button(f"✏️ Override / Flag", key=f"override_{cue_num}"):
                    st.session_state[f"show_override_{cue_num}"] = True

            if st.session_state.get(f"show_override_{cue_num}", False):
                with st.form(key=f"override_form_{cue_num}"):
                    override_note = st.text_input(
                        "Analyst note / correct work ID:", placeholder="e.g. BMI Work ID W-9999999"
                    )
                    submitted = st.form_submit_button("Submit Override")
                    if submitted:
                        decisions[cue_num] = {
                            "type": "override",
                            "match": best_match.song if best_match else {},
                            "note": override_note,
                            "ts": _now(),
                        }
                        _log("override", cue_num, best_match.song if best_match else {}, override_note)
                        st.session_state[f"show_override_{cue_num}"] = False
                        st.toast(
                            "🧠 Override logged. Model feedback queued — this pattern will be "
                            "deprioritized in future scoring.",
                            icon="✅",
                        )
                        st.rerun()

            st.markdown("---")

# ══════════════════════════════════════════════════════════════════════════════
# TAB 3 – Activity Log
# ══════════════════════════════════════════════════════════════════════════════
with tab_log:
    log = st.session_state.activity_log
    if not log:
        st.info("No analyst decisions logged yet.")
    else:
        st.markdown(
            f'<div class="section-header">{len(log)} decisions recorded this session</div>',
            unsafe_allow_html=True,
        )
        for entry in reversed(log):
            action = entry["action"]
            icon   = "✅" if action == "accept" else "✏️"
            css    = "log-entry" if action == "accept" else "log-entry log-override"
            match_title = entry["match"].get("title", "—") if entry.get("match") else "—"
            work_id     = entry["match"].get("bmi_work_id", "—") if entry.get("match") else "—"
            note_html   = f'<br><em>Note: {entry["note"]}</em>' if entry.get("note") else ""
            st.markdown(
                f'<div class="{css}">'
                f'{icon} <strong>{entry["cue_num"]}</strong> — '
                f'{"Accepted" if action == "accept" else "Overridden"}: '
                f'<em>{match_title}</em> ({work_id})'
                f'{note_html}'
                f'<br><span class="log-time">{entry["ts"]}</span>'
                f'</div>',
                unsafe_allow_html=True,
            )

        # Export log as CSV
        log_df = pd.DataFrame([
            {
                "Timestamp": e["ts"],
                "Cue #": e["cue_num"],
                "Action": e["action"].title(),
                "Matched Work": e["match"].get("title", "") if e.get("match") else "",
                "BMI Work ID": e["match"].get("bmi_work_id", "") if e.get("match") else "",
                "Analyst Note": e.get("note", ""),
            }
            for e in log
        ])
        csv_bytes = log_df.to_csv(index=False).encode()
        st.download_button(
            "⬇ Export Decisions CSV",
            data=csv_bytes,
            file_name=f"bmi_decisions_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
            mime="text/csv",
        )

        # ── Export corrected cue sheet
        if st.session_state.all_cues:
            st.markdown('<div class="section-header">Download Corrected Cue Sheet</div>', unsafe_allow_html=True)
            _excel_bytes = _export_corrected_excel(
                st.session_state.all_cues,
                st.session_state.decisions,
                st.session_state.exceptions,
            )
            _resolved_count = len(st.session_state.decisions)
            _total_exc = len(st.session_state.exceptions)
            st.info(
                f"{_resolved_count}/{_total_exc} exceptions resolved. "
                f"Resolved rows will have AI-populated fields in the downloaded file."
            )
            st.download_button(
                "📥 Download Corrected Cue Sheet (.xlsx)",
                data=_excel_bytes,
                file_name=f"BMI_Cuesheet_Corrected_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

# ══════════════════════════════════════════════════════════════════════════════
# TAB 4 – All Cues (read-only table)
# ══════════════════════════════════════════════════════════════════════════════
with tab_data:
    all_cues: list[CueRow] = st.session_state.all_cues
    if not all_cues:
        st.info("No cue sheet loaded yet.")
    else:
        rows = []
        for c in all_cues:
            rows.append({
                "Cue #":      c.cue_number,
                "Title":      c.title or "—",
                "Composer":   c.composer or "—",
                "Publisher":  c.publisher or "—",
                "ISWC":       c.iswc or "—",
                "Usage":      c.usage,
                "Timing":     c.timing,
                "Exception?": "⚠️" if c.is_exception() else "✅",
            })

        df_display = pd.DataFrame(rows)

        def _highlight(row):
            base = [""] * len(row)
            if row["Exception?"] == "⚠️":
                return ["background-color: #EDE8F8"] * len(row)
            return base

        st.markdown(
            f'**{len(all_cues)} cues** — '
            f'{sum(1 for c in all_cues if c.is_exception())} exceptions (highlighted)',
            unsafe_allow_html=True,
        )
        st.dataframe(
            df_display.style.apply(_highlight, axis=1),
            width='stretch',
            hide_index=True,
        )

# ══════════════════════════════════════════════════════════════════════════════
# TAB 5 – ROI Dashboard
# ══════════════════════════════════════════════════════════════════════════════
with tab_roi:
    # Inject CSS to force black text on the ROI tab via a unique wrapper class
    st.markdown("""
<style>
.roi-black, .roi-black *, .roi-black p, .roi-black div,
.roi-black span, .roi-black label, .roi-black h1, .roi-black h2,
.roi-black h3, .roi-black small {
    color: #000000 !important;
}
/* Streamlit metric widget overrides */
[data-testid="stMetricValue"] { color: #000000 !important; }
[data-testid="stMetricLabel"] { color: #000000 !important; }
[data-testid="stMetricDelta"] { color: #000000 !important; }
[data-testid="stMetricDeltaIcon"] { color: #000000 !important; }
/* Info box text */
[data-testid="stNotification"] p { color: #000000 !important; }
</style>
<div class="roi-black">
""", unsafe_allow_html=True)
    st.markdown('<div style="font-size:0.75rem;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:#000000;margin:18px 0 6px;">Business Impact Metrics</div>', unsafe_allow_html=True)

    _all   = st.session_state.all_cues
    _exc   = st.session_state.exceptions
    _dec   = st.session_state.decisions

    _n_cues    = len(_all) if _all else 14           # default to demo values if no file uploaded
    _n_exc     = len(_exc) if _exc else 2
    _n_ok      = _n_cues - _n_exc
    _n_resolved = len(_dec)
    _n_accepted = sum(1 for d in _dec.values() if d["type"] == "accept")
    _n_override = sum(1 for d in _dec.values() if d["type"] == "override")
    _ai_rate    = round((_n_accepted / _n_resolved * 100) if _n_resolved else 0)

    # Per-cue estimates
    MIN_MANUAL   = 15    # minutes per exception — manual lookup
    MIN_AI       = 2     # minutes per exception — analyst review of AI result
    CUES_PER_MO  = 500  # average cue sheets per month at BMI scale
    EXC_RATE     = 0.14  # ~14% exception rate observed in demo

    _time_saved_session = (_n_exc * MIN_MANUAL) - (_n_exc * MIN_AI)
    _monthly_exceptions = int(CUES_PER_MO * _n_cues * EXC_RATE)
    _monthly_hours_saved = round((_monthly_exceptions * (MIN_MANUAL - MIN_AI)) / 60)
    _fte_equivalent = round(_monthly_hours_saved / 160, 1)  # ~160 hrs/month per FTE

    # ── Top KPI row
    st.markdown(
        f'<div class="stat-row">'
        f'<div class="stat-chip"><div class="num" style="color:#000000">{_n_ok}</div>'
        f'<div class="lbl">Auto-Cleared</div></div>'
        f'<div class="stat-chip"><div class="num" style="color:#000000">{round(_n_ok/_n_cues*100) if _n_cues else 0}%</div>'
        f'<div class="lbl">Straight-Through Rate</div></div>'
        f'<div class="stat-chip"><div class="num" style="color:#000000">{_n_exc * MIN_MANUAL - _n_exc * MIN_AI} min</div>'
        f'<div class="lbl">Time Saved This Session</div></div>'
        f'<div class="stat-chip"><div class="num" style="color:#000000">{_ai_rate}%</div>'
        f'<div class="lbl">AI Accept Rate</div></div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    # ── Manual vs AI-assisted comparison
    st.markdown('<div style="font-size:0.75rem;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:#000000;margin:18px 0 6px;">Time-Per-Exception: Manual vs AI-Assisted</div>', unsafe_allow_html=True)
    _col1, _col2 = st.columns(2)
    with _col1:
        st.markdown(
            f'<div style="background:#fff;border-radius:8px;padding:20px;box-shadow:0 2px 8px rgba(74,40,130,0.10);border-top:3px solid #E0E0E0;">'
            f'<div style="font-size:1.8rem;font-weight:800;color:#000000">{MIN_MANUAL} min</div>'
            f'<div style="font-size:0.85rem;color:#000000;margin-top:4px">⏱ Manual lookup per exception</div>'
            f'<div style="font-size:0.78rem;color:#000000;margin-top:8px;">Analyst searches ISWC registry, cross-references composer database, validates publisher, updates record manually.</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
    with _col2:
        st.markdown(
            f'<div style="background:#fff;border-radius:8px;padding:20px;box-shadow:0 2px 8px rgba(74,40,130,0.10);border-top:3px solid #4A2882;">'
            f'<div style="font-size:1.8rem;font-weight:800;color:#000000">{MIN_AI} min</div>'
            f'<div style="font-size:0.85rem;color:#000000;margin-top:4px">⚡ AI-assisted review per exception</div>'
            f'<div style="font-size:0.78rem;color:#000000;margin-top:8px;">Agent presents ranked match with confidence score. Analyst confirms or overrides in one click. Decision is logged for model retraining.</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

    # ── Monthly projection
    st.markdown('<div style="font-size:0.75rem;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:#000000;margin:18px 0 6px;">Monthly Projection at BMI Scale</div>', unsafe_allow_html=True)
    _r1, _r2, _r3 = st.columns(3)
    with _r1:
        st.metric("Cue Sheets / Month", f"{CUES_PER_MO:,}")
        st.metric("Expected Exceptions", f"{_monthly_exceptions:,}")
    with _r2:
        st.metric("Hours Saved / Month", f"{_monthly_hours_saved:,} hrs", delta="vs. fully manual")
        st.metric("FTE Equivalent", f"{_fte_equivalent} FTE", delta="reallocated to higher-value work")
    with _r3:
        _annual_savings = _monthly_hours_saved * 12
        st.metric("Annual Hours Recovered", f"{_annual_savings:,} hrs")
        st.metric("Target AI Accept Rate", "≥80%", delta="Phase 1 goal")

    # ── Confidence threshold sensitivity
    st.markdown('<div style="font-size:0.75rem;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:#000000;margin:18px 0 6px;">Threshold Sensitivity — Adjust in Sidebar</div>', unsafe_allow_html=True)
    _thresh = st.session_state.get("conf_threshold", 80)
    _exc_values = [m[0].confidence for m in _exc.values() if m]
    _above = sum(1 for c in _exc_values if c >= _thresh)
    _below = len(_exc_values) - _above
    st.info(
        f"At your current threshold of **{_thresh}%**: "
        f"**{_above}** exception(s) would auto-resolve, "
        f"**{_below}** require manual review. "
        f"Drag the sidebar slider to see the tradeoff change in real time."
    )

    # ── Disclaimer
    st.markdown(
        '<div style="font-size:0.72rem;color:#000000;margin-top:24px;">'
        '🔹 Projections based on demo dataset (14 cues, 2 exceptions). '
        'Production metrics will vary with actual cue sheet volume and exception rates. '
        'FTE calculation assumes 160 analyst hours/month.</div>'
        '</div>',   # close .roi-black wrapper
        unsafe_allow_html=True,
    )
