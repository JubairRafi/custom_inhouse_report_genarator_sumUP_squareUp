"""
pages/square_reports.py
=======================
Square POS Report Generator — Streamlit page.
Supports multiple outlets, date range, category & product filters.
Reports show both Quantity and Net Sales £.
"""
from __future__ import annotations

import datetime
import pathlib
import sys

# Ensure project root is importable (pages/ is one level below root)
sys.path.insert(0, str(pathlib.Path(__file__).parent.parent))

import pandas as pd
import streamlit as st

from square_loader import (
    load_square_csv,
    get_outlets,
    get_categories_sq,
    get_items_sq,
    match_keywords,
    parse_keywords,
)
from square_excel_exporter import build_square_excel, build_template_workbook
import square_templates as tpls

# ─────────────────────────────────────────────────────────────────────────────
# Page config
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Square POS Reports",
    page_icon="🟣",
    layout="wide",
    initial_sidebar_state="collapsed",
)

import auth
auth.require_login()

# ─────────────────────────────────────────────────────────────────────────────
# CSS — premium dark theme (purple accent)
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
html, body, [class*="css"] { font-family: 'Inter', sans-serif; }

.stApp { background: linear-gradient(135deg, #0d0a1a 0%, #1a0f2e 50%, #0f1a2e 100%); color: #e0eaf5; }

.settings-card {
    background: rgba(30, 15, 50, 0.92);
    border: 1px solid #4a1472;
    border-radius: 12px;
    padding: 18px 24px 14px 24px;
    margin-bottom: 18px;
    box-shadow: 0 2px 18px rgba(107,33,168,0.2);
}
.settings-card label, .settings-card p { color: #d8b4fe !important; }

div[data-testid="stButton"] > button {
    border-radius: 8px; font-weight: 600; font-size: 0.95rem;
    padding: 10px 26px; transition: all 0.2s ease;
    border: 2px solid transparent; cursor: pointer;
}
div[data-testid="stButton"] > button[kind="primary"] {
    background: linear-gradient(90deg, #6b21a8, #9333ea);
    color: #fff; border-color: #9333ea;
    box-shadow: 0 3px 14px rgba(147,51,234,0.45);
}
div[data-testid="stButton"] > button[kind="secondary"] {
    background: rgba(40, 15, 65, 0.8); color: #a78bfa; border-color: #4a1472;
}
div[data-testid="stButton"] > button[kind="secondary"]:hover {
    background: rgba(107,33,168,0.2); border-color: #9333ea; color: #e9d5ff;
}

div[data-testid="stDownloadButton"] > button {
    background: linear-gradient(90deg, #1a7a48, #22a05a) !important;
    color: #fff !important; font-weight: 700 !important;
    font-size: 1rem !important; border-radius: 8px !important;
    padding: 12px 28px !important; border: none !important;
    box-shadow: 0 3px 14px rgba(34,160,90,0.38) !important;
    transition: all 0.18s ease !important; width: 100% !important;
}
div[data-testid="stDownloadButton"] > button:hover {
    background: linear-gradient(90deg, #166040, #1a8a4a) !important;
    box-shadow: 0 5px 20px rgba(34,160,90,0.5) !important;
    transform: translateY(-1px) !important;
}

.stTabs [data-baseweb="tab-list"] {
    background: rgba(10, 5, 20, 0.7); border-radius: 8px; padding: 4px; gap: 4px;
}
.stTabs [data-baseweb="tab"] {
    border-radius: 6px; color: #a78bfa; font-weight: 600; padding: 8px 20px;
}
.stTabs [aria-selected="true"] { background: #6b21a8 !important; color: #fff !important; }

[data-testid="stMetric"] {
    background: rgba(30, 15, 50, 0.8); border: 1px solid #4a1472;
    border-radius: 8px; padding: 12px 16px;
}
hr { border-color: #2d1050; }

.section-label {
    font-size: 0.78rem; font-weight: 600; letter-spacing: 0.08em;
    color: #7c3aed; text-transform: uppercase; margin-bottom: 6px;
}
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# Session state
# ─────────────────────────────────────────────────────────────────────────────
_DEFAULTS: dict = {
    "sq_df":            None,
    "sq_active_report": None,
    "sq_top_n":         10,     # Top report size: 10 or 5
    "sq_reports":      {},
    "sq_excel_bytes":   None,
    "_sq_last_key":     None,
    # Filter widgets — initial values live here (not in default=) so a
    # template can set them through session state.
    "sq_outlets":       [],
    "sq_cats":          [],
    "sq_excl":          [],
    "sq_only":          [],
    "sq_kw":            tpls.DEFAULT_KEYWORDS,
    "sq_vis_cols":      list(tpls.VISIBLE_COL_OPTIONS),
    # Templates
    "sq_tpl_results":   None,   # {"name", "results": [per-report result]}
    "sq_tpl_excel":     None,
    "sq_tpl_fname":     "",
    "sq_tpl_msg":       None,   # (level, text) feedback from template actions
}
for _k, _v in _DEFAULTS.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v

if "sq_templates" not in st.session_state:
    try:
        st.session_state.sq_templates = tpls.load_templates()
    except (OSError, ValueError) as _exc:
        st.session_state.sq_templates = []
        st.session_state.sq_tpl_msg = ("error", f"Could not read saved templates: {_exc}")


def _prune_state(key: str, options: list[str]) -> None:
    """Keep only values that are valid options (call before the widget renders)."""
    allowed = set(options)
    current = st.session_state.get(key) or []
    st.session_state[key] = [v for v in current if v in allowed]

# ─────────────────────────────────────────────────────────────────────────────
# Header
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<div style="
    background: linear-gradient(90deg, #4a1472, #7b2cbf);
    border-radius: 12px; padding: 20px 28px 16px;
    margin-bottom: 18px;
    box-shadow: 0 4px 24px rgba(107,33,168,0.45);">
  <h1 style="color:#fff; margin:0; font-size:1.75rem; font-weight:700;">
    🟣 Square POS Report Generator
  </h1>
  <p style="color:#d8b4fe; margin:4px 0 0; font-size:0.9rem;">
    Upload your Square CSV export · filter by outlet, date & category · generate reports with Qty <em>and</em> Net Sales.
  </p>
</div>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# SETTINGS CARD
# ─────────────────────────────────────────────────────────────────────────────
with st.container():
    st.markdown('<div class="settings-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-label">⚙️ Settings</div>', unsafe_allow_html=True)

    # ── File uploader ─────────────────────────────────────────────────────────
    sq_file = st.file_uploader(
        "📁 Square POS Export (.csv)",
        type=["csv"],
        key="sq_upload",
    )
    if sq_file is not None:
        try:
            st.session_state.sq_df = load_square_csv(sq_file)
        except Exception as exc:
            st.error(f"Error loading file: {exc}")
            st.session_state.sq_df = None

    sq_df = st.session_state.sq_df
    all_outlets = get_outlets(sq_df) if sq_df is not None else []

    # ── Row 1 — dates + outlet filter ────────────────────────────────────────
    rc1, rc2, rc3 = st.columns([1, 1, 2])
    today = datetime.date.today()
    with rc1:
        start_date = st.date_input("📅 From", value=today.replace(day=1), key="sq_start")
    with rc2:
        end_date = st.date_input("📅 To", value=today, key="sq_end")
    with rc3:
        if all_outlets:
            _prune_state("sq_outlets", all_outlets)
            selected_outlets = st.multiselect(
                "🏪 Outlets (leave empty = all)",
                options=all_outlets,
                key="sq_outlets",
                placeholder="All outlets…",
            )
        else:
            selected_outlets = []
            if sq_df is None:
                st.info("Upload a file above to see available outlets.", icon="ℹ️")

    # ── Row 2 — category + visible columns ───────────────────────────────────
    eff_outlets = selected_outlets or None
    all_cats  = get_categories_sq(sq_df, eff_outlets) if sq_df is not None else []
    rc4, rc6 = st.columns([2, 1])
    with rc4:
        if all_cats:
            _prune_state("sq_cats", all_cats)
            selected_cats = st.multiselect(
                "🏷️ Category (leave empty = all)",
                options=all_cats,
                key="sq_cats",
                placeholder="All categories…",
            )
        else:
            selected_cats = []
    with rc6:
        selected_cols = st.multiselect(
            "👁️ Visible Columns",
            options=tpls.VISIBLE_COL_OPTIONS,
            key="sq_vis_cols",
            help="Uncheck to hide these metrics in both the on-screen preview AND the downloaded Excel file."
        )

    # ── Row 3 — product filters ──────────────────────────────────────────────
    all_items = (
        get_items_sq(sq_df, selected_cats or None, eff_outlets)
        if sq_df is not None else []
    )
    rc5, rc7, rc8 = st.columns([1, 1, 1])
    with rc5:
        if all_items:
            _prune_state("sq_excl", all_items)
            excluded_items = st.multiselect(
                "🚫 Exclude Products",
                options=all_items,
                key="sq_excl",
                placeholder="Select products to exclude…",
            )
        else:
            excluded_items = []
    with rc7:
        if all_items:
            _prune_state("sq_only", all_items)
            only_items = st.multiselect(
                "✅ Only these products (leave empty = all)",
                options=all_items,
                key="sq_only",
                placeholder="Keep only these products…",
            )
        else:
            only_items = []
    with rc8:
        kw_text = st.text_input(
            "🧹 Auto-exclude words",
            key="sq_kw",
            help="Comma-separated. Any product whose name contains one of these "
                 "as a whole word is removed (case and accents ignored). "
                 "'bag' removes 'Paper Bag' but keeps 'Baguette'.",
        )
        exclude_keywords = parse_keywords(kw_text)
        auto_excluded = match_keywords(all_items, exclude_keywords)
        if auto_excluded:
            shown_kw = ", ".join(auto_excluded[:6])
            more_kw  = f" +{len(auto_excluded) - 6} more" if len(auto_excluded) > 6 else ""
            st.caption(f"Removing: {shown_kw}{more_kw}")

    st.markdown("</div>", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# Status badges
# ─────────────────────────────────────────────────────────────────────────────
file_ready = sq_df is not None
b1, b2, b3, b4 = st.columns(4)

with b1:
    if file_ready:
        st.success(f"✅ {len(sq_df):,} transaction rows loaded")
    else:
        st.warning("⚠️ No file loaded")

with b2:
    if file_ready:
        shown = selected_outlets if selected_outlets else all_outlets
        st.info(f"🏪 {len(shown)} outlet(s) active")

with b3:
    if selected_cats:
        st.info(f"🏷️ {len(selected_cats)} category filter(s)")
    elif all_cats:
        st.info("🏷️ All categories included")

with b4:
    if only_items:
        st.info(f"✅ Only {len(only_items)} product(s)")
    elif excluded_items or auto_excluded:
        st.warning(f"🚫 {len(excluded_items) + len(auto_excluded)} product(s) excluded")
    elif file_ready:
        st.info("📦 No exclusions")

st.markdown("---")


# ─────────────────────────────────────────────────────────────────────────────
# TEMPLATES — a template is a routine: an ordered list of reports, each with
# its own filters. Build it by setting the page filters and clicking "Add".
# ─────────────────────────────────────────────────────────────────────────────
_NEW_TPL = "➕ New template…"


def _set_msg(level: str, text: str) -> None:
    st.session_state.sq_tpl_msg = (level, text)


def _persist(templates: list[dict], done_msg: str) -> None:
    """Keep templates in the session and try to write them to disk."""
    st.session_state.sq_templates = templates
    try:
        tpls.save_templates(templates)
        _set_msg("success", done_msg)
    except OSError as exc:
        _set_msg("warning", f"{done_msg} — but it could not be written to disk ({exc}). "
                            "Download templates.json below to keep it.")


def _sel_name() -> str:
    """Name of the template being worked on ('' if a new one has no name yet)."""
    sel = st.session_state.get("sq_tpl_sel") or _NEW_TPL
    if sel == _NEW_TPL:
        return st.session_state.get("sq_tpl_new", "").strip()
    return sel


def _sel_template() -> dict | None:
    return tpls.get_template(st.session_state.sq_templates, _sel_name())


def _current_step(report: str, top_n: int) -> dict:
    """Snapshot of the page filters as a template step."""
    return {
        "report":           report,
        "top_n":            top_n,
        "outlets":          list(st.session_state.sq_outlets),
        "categories":       list(st.session_state.sq_cats),
        "exclude_items":    list(st.session_state.sq_excl),
        "include_items":    list(st.session_state.sq_only),
        "exclude_keywords": parse_keywords(st.session_state.sq_kw),
        "visible_cols":     list(st.session_state.sq_vis_cols),
    }


def _step_summary(step: dict) -> str:
    parts = [
        "Outlets: " + (", ".join(step["outlets"]) or "all"),
        "Categories: " + (", ".join(step["categories"]) or "all"),
    ]
    if step["include_items"]:
        parts.append("Only: " + ", ".join(step["include_items"]))
    if step["exclude_items"]:
        parts.append(f"Excluding {len(step['exclude_items'])} product(s)")
    if step["exclude_keywords"]:
        parts.append("Auto-exclude: " + ", ".join(step["exclude_keywords"]))
    parts.append("Columns: " + (", ".join(step["visible_cols"]) or "Item Name only"))
    return " · ".join(parts)


def _on_add_step() -> None:
    sel  = st.session_state.get("sq_tpl_sel") or _NEW_TPL
    name = _sel_name()
    if not name:
        _set_msg("error", "Type a name for the new template first.")
        return
    if sel == _NEW_TPL and tpls.get_template(st.session_state.sq_templates, name):
        _set_msg("error", f"A template called '{name}' already exists — pick it in the "
                          "Template list to add reports to it.")
        return
    step = _current_step(*tpls.STEP_CHOICES[st.session_state.sq_step_type])
    label = st.session_state.get("sq_step_label", "").strip()
    if label:
        step["label"] = label
    label = tpls.normalise_step(step)["label"]
    templates = tpls.add_step(st.session_state.sq_templates, name, step)
    count = len(tpls.get_template(templates, name)["reports"])
    _persist(templates, f"Added report {count} '{label}' to '{name}'.")
    st.session_state.sq_tpl_sel    = name
    st.session_state.sq_tpl_new    = ""
    st.session_state.sq_step_label = ""


def _on_step_move(idx: int, delta: int) -> None:
    name = _sel_name()
    _persist(tpls.move_step(st.session_state.sq_templates, name, idx, delta), "Order updated.")


def _on_step_load(idx: int) -> None:
    tpl, df = _sel_template(), st.session_state.sq_df
    if tpl is None or df is None:
        return
    step = tpl["reports"][idx]
    try:
        clean, warns = tpls.resolve_step(step, df)
    except ValueError as exc:
        _set_msg("error", f"Can't load '{step['label']}': {exc}")
        return
    st.session_state.sq_outlets  = clean["outlets"]
    st.session_state.sq_cats     = clean["categories"]
    st.session_state.sq_excl     = clean["exclude_items"]
    st.session_state.sq_only     = clean["include_items"]
    st.session_state.sq_kw       = ", ".join(clean["exclude_keywords"])
    st.session_state.sq_vis_cols = clean["visible_cols"]
    st.session_state.sq_top_n    = clean["top_n"]
    st.session_state.sq_active_report = clean["report"]
    st.session_state.sq_step_type     = tpls.choice_for(clean["report"], clean["top_n"])
    st.session_state.sq_tpl_results   = None
    msg = (f"Loaded report {idx + 1} '{step['label']}' into the settings above. "
           "Change what you need, then click 💾 on that report to update it.")
    _set_msg("warning" if warns else "success", msg + (" " + " · ".join(warns) if warns else ""))


def _on_step_update(idx: int) -> None:
    tpl = _sel_template()
    if tpl is None:
        return
    old  = tpl["reports"][idx]
    # Keeps the report type; a Top report takes the page's Top 10 / Top 5 switch
    top_n = st.session_state.sq_top_n if old["report"] == "top10" else old["top_n"]
    step = _current_step(old["report"], top_n)
    step["label"] = old["label"]
    _persist(tpls.replace_step(st.session_state.sq_templates, tpl["name"], idx, step),
             f"Report {idx + 1} '{old['label']}' updated with the current page filters.")


def _on_step_remove(idx: int) -> None:
    tpl = _sel_template()
    if tpl is None:
        return
    label = tpl["reports"][idx]["label"]
    templates = tpls.remove_step(st.session_state.sq_templates, tpl["name"], idx)
    if tpls.get_template(templates, tpl["name"]) is None:
        st.session_state.pop("sq_tpl_sel", None)
        _persist(templates, f"Removed '{label}' — it was the last report, so "
                            f"template '{tpl['name']}' was deleted.")
    else:
        _persist(templates, f"Removed report '{label}'.")


def _on_delete_template() -> None:
    name = _sel_name()
    if not st.session_state.get("sq_tpl_del_ok"):
        _set_msg("warning", "Tick 'Confirm delete' first.")
        return
    st.session_state.sq_tpl_del_ok = False
    st.session_state.pop("sq_tpl_sel", None)
    _persist(tpls.delete_template(st.session_state.sq_templates, name),
             f"Template '{name}' deleted.")


def _on_import_templates() -> None:
    up = st.session_state.get("sq_tpl_upload")
    if up is None:
        _set_msg("error", "Choose a templates.json file first.")
        return
    try:
        incoming = tpls.templates_from_json(up.getvalue())
    except ValueError as exc:
        _set_msg("error", f"Import failed: {exc}")
        return
    _persist(tpls.import_templates(st.session_state.sq_templates, incoming),
             f"Imported {len(incoming)} template(s).")


def _on_run_template() -> None:
    tpl, df = _sel_template(), st.session_state.sq_df
    start, end = st.session_state.sq_start, st.session_state.sq_end
    if tpl is None or df is None:
        return
    if start > end:
        _set_msg("error", "'From' date must be on or before the 'To' date.")
        return

    results = tpls.run_template(tpl, df, start, end, get_outlets(df))
    # Steps with no data already carry a warning explaining where the rows went
    sheets = [(res["label"], [res["reports"]]) for res in results
              if not res["error"] and tpls.has_data(res)]

    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in tpl["name"]).strip("_")
    st.session_state.sq_tpl_results = {"name": tpl["name"], "results": results}
    st.session_state.sq_tpl_excel   = build_template_workbook(sheets) if sheets else None
    st.session_state.sq_tpl_fname   = f"Square_{safe}_{start:%d-%m-%y}_to_{end:%d-%m-%y}.xlsx"
    # Template output replaces any single report on screen
    st.session_state.sq_active_report = None
    st.session_state.sq_reports       = {}
    st.session_state.sq_excel_bytes   = None
    st.session_state["_sq_last_key"]  = None
    st.session_state.sq_tpl_msg       = None


templates = st.session_state.sq_templates
tpl_names = [t["name"] for t in templates]

# Keep widget values valid before the widgets render
if st.session_state.get("sq_tpl_sel") not in tpl_names + [_NEW_TPL]:
    st.session_state.sq_tpl_sel = tpl_names[0] if tpl_names else _NEW_TPL
if "_sync_step_type" in st.session_state:       # set by the report buttons below
    st.session_state.sq_step_type = st.session_state.pop("_sync_step_type")
if st.session_state.get("sq_step_type") not in tpls.STEP_CHOICES:
    st.session_state.sq_step_type = tpls.choice_for(
        st.session_state.sq_active_report or "top10", st.session_state.sq_top_n)

with st.expander(f"📁 Templates ({len(tpl_names)} saved) — run your whole routine in one click",
                 expanded=True):
    msg = st.session_state.sq_tpl_msg
    st.session_state.sq_tpl_msg = None          # show each message once
    if msg:
        getattr(st, msg[0])(msg[1])

    tc1, tc2 = st.columns([3, 2], gap="large")

    # ── Left: the template and its reports ───────────────────────────────────
    with tc1:
        st.markdown('<div class="section-label">🗂 Template</div>', unsafe_allow_html=True)
        st.selectbox("Template", tpl_names + [_NEW_TPL], key="sq_tpl_sel",
                     label_visibility="collapsed")
        is_new = st.session_state.sq_tpl_sel == _NEW_TPL
        if is_new:
            st.text_input("New template name", key="sq_tpl_new",
                          placeholder="e.g. Weekly routine")
            st.caption("Set the filters above, then use **➕ Add this report** on the right. "
                       "The template is saved with its first report.")
        cur_tpl = None if is_new else _sel_template()

        if cur_tpl:
            steps = cur_tpl["reports"]
            for i, step in enumerate(steps):
                with st.container(border=True):
                    r1, r2 = st.columns([5, 3])
                    with r1:
                        st.markdown(f"**{i + 1}. {step['label']}**")
                        st.caption(_step_summary(step))
                    with r2:
                        b = st.columns(5)
                        b[0].button("↑", key=f"sq_step_up_{i}", help="Move up",
                                    disabled=i == 0, on_click=_on_step_move, args=(i, -1),
                                    use_container_width=True)
                        b[1].button("↓", key=f"sq_step_dn_{i}", help="Move down",
                                    disabled=i == len(steps) - 1, on_click=_on_step_move,
                                    args=(i, 1), use_container_width=True)
                        b[2].button("📥", key=f"sq_step_load_{i}",
                                    help="Load this report's filters into the page",
                                    disabled=not file_ready, on_click=_on_step_load, args=(i,),
                                    use_container_width=True)
                        b[3].button("💾", key=f"sq_step_upd_{i}",
                                    help="Replace this report's filters with the current page "
                                         "filters (keeps its name and report type)",
                                    on_click=_on_step_update, args=(i,),
                                    use_container_width=True)
                        b[4].button("🗑", key=f"sq_step_rm_{i}", help="Remove this report",
                                    on_click=_on_step_remove, args=(i,),
                                    use_container_width=True)

            st.button(
                f"▶  Run '{cur_tpl['name']}' → one Excel ({len(steps)} sheet(s))",
                type="primary", use_container_width=True, key="sq_tpl_run",
                disabled=not file_ready, on_click=_on_run_template,
            )
            if not file_ready:
                st.caption("Upload a Square CSV file above to run the template.")
            d1, d2 = st.columns([1, 1])
            with d1:
                st.checkbox("Confirm delete", key="sq_tpl_del_ok")
            with d2:
                st.button("Delete template", use_container_width=True, key="sq_tpl_del",
                          on_click=_on_delete_template)
        elif not is_new:
            st.info("Pick a template.", icon="💡")

    # ── Right: add the current settings as a report ──────────────────────────
    with tc2:
        st.markdown('<div class="section-label">➕ Add this report</div>', unsafe_allow_html=True)
        st.selectbox("Report", list(tpls.STEP_CHOICES), key="sq_step_type",
                     format_func=tpls.STEP_CHOICE_LABELS.__getitem__)
        preview_step = tpls.normalise_step(
            _current_step(*tpls.STEP_CHOICES[st.session_state.sq_step_type]))
        st.text_input("Name (sheet name in Excel)", key="sq_step_label",
                      placeholder=preview_step["label"],
                      help="Leave empty to use the suggested name.")
        st.caption("Saves the current page filters — " + _step_summary(preview_step))
        target = _sel_name()
        st.button(
            f"➕  Add to '{target}'" if target else "➕  Add to template",
            use_container_width=True, key="sq_step_add",
            disabled=not target, on_click=_on_add_step,
        )

        st.markdown('<div class="section-label" style="margin-top:14px;">🔁 Backup</div>',
                    unsafe_allow_html=True)
        st.download_button(
            "⬇️ Download templates.json",
            data=tpls.templates_to_json(templates),
            file_name="templates.json", mime="application/json",
            use_container_width=True, key="sq_tpl_dl", disabled=not templates,
        )
        st.file_uploader("Upload templates.json", type=["json"], key="sq_tpl_upload")
        st.button("Import uploaded templates", use_container_width=True,
                  key="sq_tpl_import", on_click=_on_import_templates)
        st.caption("On a hosted server saved templates are lost on redeploy. "
                   "Download this file and commit it to the repo, or set "
                   "`SQ_TEMPLATES_PATH` to a persistent volume.")

st.markdown("---")

# ─────────────────────────────────────────────────────────────────────────────
# REPORT BUTTONS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown('<div class="section-label">📋 Select Report</div>', unsafe_allow_html=True)
active = st.session_state.sq_active_report

# Top-N switch (Top 10 / Top 5) for the best-sellers report
sq_top_n = st.radio("🏆 Best sellers size", [10, 5], horizontal=True, key="sq_top_n",
                    format_func=lambda v: f"Top {v}")

bc1, bc2, bc3, bc4, bc5 = st.columns(5)
_REPORTS = {
    "top10":           (f"🏆  Top {sq_top_n}", "sq_btn_top10"),
    "worst5":          ("📉  Worst 5", "sq_btn_worst5"),
    "all_items":       ("📋  All Items", "sq_btn_all"),
    "category_totals": ("📊  Category Totals", "sq_btn_cat"),
    "weekly_by_day":   ("📅  Weekly by Day", "sq_btn_wk"),
}
for col, (rtype, (label, key)) in zip([bc1, bc2, bc3, bc4, bc5], _REPORTS.items()):
    with col:
        btype = "primary" if active == rtype else "secondary"
        if st.button(label, type=btype, use_container_width=True,
                     key=key, disabled=not file_ready):
            st.session_state.sq_active_report = rtype
            st.session_state.sq_tpl_results   = None   # single report replaces template output
            st.session_state["_sync_step_type"] = tpls.choice_for(   # template "Report" picker follows
                rtype, st.session_state.sq_top_n)
            st.rerun()

if not file_ready:
    st.caption("Upload a Square CSV file above to enable report generation.")

# ─────────────────────────────────────────────────────────────────────────────
# REPORT GENERATION
# ─────────────────────────────────────────────────────────────────────────────
def _generate(report_type: str) -> None:
    if start_date > end_date:
        st.error("'From' date must be on or before the 'To' date.")
        return

    with st.spinner("Generating report…"):
        try:
            reports = tpls.build_reports(
                sq_df, report_type, start_date, end_date,
                outlets=selected_outlets, all_outlets=all_outlets,
                categories=selected_cats, exclude_items=excluded_items,
                include_items=only_items, exclude_keywords=exclude_keywords,
                visible_cols=selected_cols, top_n=st.session_state.sq_top_n,
            )
        except Exception as exc:
            st.error(f"Report error: {exc}")
            return

        # All results empty?
        if all(len(df) <= 1 for df, _ in reports.values()):
            st.warning("No data found for the selected filters and date range.")
            return

        try:
            excel_bytes = build_square_excel(reports)
        except Exception as exc:
            st.error(f"Excel export error: {exc}")
            return

        st.session_state.sq_reports     = reports
        st.session_state.sq_excel_bytes = excel_bytes


# Trigger only when inputs change
if st.session_state.sq_active_report and file_ready:
    run_key = (
        st.session_state.sq_active_report,
        st.session_state.sq_top_n,
        str(start_date), str(end_date),
        tuple(sorted(selected_outlets)),
        tuple(sorted(selected_cats)),
        tuple(sorted(excluded_items)),
        tuple(sorted(only_items)),
        tuple(exclude_keywords),
        tuple(sorted(selected_cols)),
        id(sq_df),
    )
    if run_key != st.session_state["_sq_last_key"]:
        _generate(st.session_state.sq_active_report)
        st.session_state["_sq_last_key"] = run_key

# ─────────────────────────────────────────────────────────────────────────────
# REPORT OUTPUT
# ─────────────────────────────────────────────────────────────────────────────
def _preview(df: pd.DataFrame, title: str) -> None:
    st.caption(title)
    if len(df) == 0:
        st.info("No data for this selection.")
        return
    n         = len(df) - 1
    data_rows = df.iloc[:n].copy()
    total_row = df.iloc[[n]].copy()

    if "#SL" in data_rows.columns:
        data_rows["#SL"] = pd.to_numeric(
            data_rows["#SL"], errors="coerce"
        ).astype("Int64")

    if "Net Sales £" in data_rows.columns:
        data_rows["Net Sales £"] = pd.to_numeric(
            data_rows["Net Sales £"], errors="coerce"
        ).map("£{:,.2f}".format)
        total_row["Net Sales £"] = pd.to_numeric(
            total_row["Net Sales £"], errors="coerce"
        ).map("£{:,.2f}".format)

    st.dataframe(data_rows, use_container_width=True, hide_index=True)
    st.dataframe(total_row, use_container_width=True, hide_index=True)


def _short(label: str, limit: int = 28) -> str:
    return label if len(label) <= limit else label[:limit - 3] + "…"


if st.session_state.sq_tpl_results:
    # ── Template run output ───────────────────────────────────────────────────
    run     = st.session_state.sq_tpl_results
    results = run["results"]
    st.markdown("---")
    ok_count = sum(1 for r in results if not r["error"])
    st.success(f"Ran **{run['name']}**: {ok_count} of {len(results)} report(s) for "
               f"{st.session_state.sq_start:%d/%m/%y} – {st.session_state.sq_end:%d/%m/%y}.")
    failed = [r["label"] for r in results if r["error"]]
    if failed:
        st.error("Not in the Excel file (see their tabs): " + ", ".join(failed))

    outer = st.tabs([_short(f"{'⚠️' if r['error'] else '📄'} {i + 1}. {r['label']}", 34)
                     for i, r in enumerate(results)])
    for tab, res in zip(outer, results):
        with tab:
            if res["error"]:
                st.error(f"Could not run this report: {res['error']}")
                continue
            for w in res["warnings"]:
                st.warning(w)
            keys = list(res["reports"])
            if not keys:
                st.info("No reports produced.")
                continue
            for inner, key in zip(st.tabs([_short(k) for k in keys]), keys):
                with inner:
                    _preview(*res["reports"][key])

    st.markdown("---")
    dl_col, _ = st.columns([2, 3])
    with dl_col:
        if st.session_state.sq_tpl_excel:
            st.download_button(
                label="⬇️  Download Excel (.xlsx, one sheet per report)",
                data=st.session_state.sq_tpl_excel,
                file_name=st.session_state.sq_tpl_fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="sq_tpl_dl_xlsx",
            )
        else:
            st.warning("None of the reports had data for these dates, so there's no file to download.")

elif st.session_state.sq_excel_bytes and st.session_state.sq_reports:
    reports    = st.session_state.sq_reports
    first_title = next(iter(reports.values()))[1]
    safe_name  = (
        first_title
        .replace(" – ", "_").replace(" → ", "_to_")
        .replace(" ", "_").replace("/", "-")
    )
    fname = f"Square_{safe_name}.xlsx"

    st.markdown("---")
    st.success(f"Report ready: **{first_title}**")

    # ── Dynamic tabs (Combined + one per outlet) ──────────────────────────────
    tab_keys   = list(reports.keys())
    tab_labels = [_short(k) for k in tab_keys]

    tabs = st.tabs(tab_labels)
    for tab, key in zip(tabs, tab_keys):
        with tab:
            df, title = reports[key]
            _preview(df, title)

    # ── Download ──────────────────────────────────────────────────────────────
    st.markdown("---")
    dl_col, _ = st.columns([2, 3])
    with dl_col:
        st.download_button(
            label="⬇️  Download Excel Report (.xlsx)",
            data=st.session_state.sq_excel_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="sq_dl_btn",
        )

elif not file_ready:
    st.markdown("""
<div style="
    background: rgba(74,20,114,0.25);
    border: 1px solid #6b21a8;
    border-radius: 12px;
    padding: 28px 32px;
    margin-top: 8px;">
  <h3 style="color:#e9d5ff; margin-top:0;">🚀 Getting started</h3>
  <ol style="color:#c4b5fd; line-height:2.2;">
    <li>Upload your <strong style="color:#e9d5ff;">Square POS CSV export</strong> above.</li>
    <li>Select the <strong style="color:#e9d5ff;">outlets</strong> you want (or leave empty for all).</li>
    <li>Set your <strong style="color:#e9d5ff;">date range</strong> and optional <strong style="color:#e9d5ff;">category</strong> filter.</li>
    <li>Click a <strong style="color:#e9d5ff;">report button</strong> to generate — or run a saved
        <strong style="color:#e9d5ff;">template</strong> to get your whole routine in one Excel file.</li>
    <li>Preview per-outlet tabs, then <strong style="color:#e9d5ff;">download</strong> the Excel report.</li>
  </ol>
  <p style="color:#7c3aed; margin:0; font-size:0.85rem;">
    Reports include both <strong>Quantity</strong> and <strong>Net Sales £</strong>.
    Each outlet gets its own tab in the preview and its own sheet in the Excel file.
  </p>
</div>
""", unsafe_allow_html=True)
