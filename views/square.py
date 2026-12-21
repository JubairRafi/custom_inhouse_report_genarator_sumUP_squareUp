"""
views/square.py
===============
Square POS reports: one CSV export, many outlets.

Layout (compact, one page):
  header · settings card (CSV, dates, outlets, categories, "More filters")
  · status chips · 📁 Templates (run a saved routine; pop-up editor per report)
  · ⚡ Quick report (one report from the page filters) · output card
"""
from __future__ import annotations

import datetime

import streamlit as st

import square_templates as tpls
import ui
from square_excel_exporter import build_square_excel, build_template_workbook
from square_loader import (
    get_categories_sq,
    get_items_sq,
    get_outlets,
    load_square_csv,
    match_keywords,
    parse_keywords,
)

ss = st.session_state
NEW_TPL = "➕ New template…"
CHOICES = tpls.STEP_CHOICE_LABELS            # 'top5' -> '🏆 Top 5', …

for _k, _v in {
    "sq_df": None, "sq_fid": None,
    "sq_outlets": [], "sq_cats": [], "sq_excl": [], "sq_only": [],
    "sq_kw": tpls.DEFAULT_KEYWORDS, "sq_vis_cols": list(tpls.VISIBLE_COL_OPTIONS),
    "sq_view": None,                          # "quick" | "templates"
    "sq_result": None, "_sq_key": None,       # quick report output
    "sq_tpl_results": None, "sq_tpl_excel": None, "sq_tpl_fname": "",
    "sq_tpl_msg": None,                       # (level, text) feedback
}.items():
    ss.setdefault(_k, _v)

if "sq_templates" not in ss:
    try:
        ss.sq_templates = tpls.load_templates()
    except (OSError, ValueError) as _exc:
        ss.sq_templates = []
        ss.sq_tpl_msg = ("error", f"Could not read saved templates: {_exc}")


# ─────────────────────────────────────────────────────────────────────────────
# Helpers & callbacks
# ─────────────────────────────────────────────────────────────────────────────
def _period(start, end) -> str:
    return f"{start:%d %b} – {end:%d %b %Y}"


def _set_msg(level: str, text: str) -> None:
    ss.sq_tpl_msg = (level, text)


def _persist(templates: list[dict], done_msg: str) -> None:
    """Keep templates in the session and try to write them to disk."""
    ss.sq_templates = templates
    try:
        tpls.save_templates(templates)
        _set_msg("success", done_msg)
    except OSError as exc:
        _set_msg("warning", f"{done_msg} — but it could not be written to disk ({exc}). "
                            "Use ⋯ → Download templates.json to keep it.")


def _sel_name() -> str:
    """Name of the template being worked on ('' if a new one has no name yet)."""
    sel = ss.get("sq_tpl_sel") or NEW_TPL
    return ss.get("sq_tpl_new", "").strip() if sel == NEW_TPL else sel


def _sel_template() -> dict | None:
    return tpls.get_template(ss.sq_templates, _sel_name())


def _step_summary(step: dict) -> str:
    parts = [
        tpls.report_name(step["report"], step["top_n"]),
        "Outlets: " + (", ".join(step["outlets"]) or "all"),
        "Categories: " + (", ".join(step["categories"]) or "all"),
    ]
    if step["include_items"]:
        parts.append(f"Only {len(step['include_items'])} product(s)")
    if step["exclude_items"]:
        parts.append(f"{len(step['exclude_items'])} excluded")
    if step["exclude_keywords"]:
        parts.append("Auto-exclude: " + ", ".join(step["exclude_keywords"]))
    parts.append("Columns: " + (", ".join(step["visible_cols"]) or "Item Name"))
    return " · ".join(parts)


def _on_step_move(idx: int, delta: int) -> None:
    _persist(tpls.move_step(ss.sq_templates, _sel_name(), idx, delta), "Order updated.")


def _on_step_remove(idx: int) -> None:
    tpl = _sel_template()
    if tpl is None:
        return
    label = tpl["reports"][idx]["label"]
    templates = tpls.remove_step(ss.sq_templates, tpl["name"], idx)
    if tpls.get_template(templates, tpl["name"]) is None:
        ss.pop("sq_tpl_sel", None)
        _persist(templates, f"Removed '{label}' — it was the last report, so "
                            f"template '{tpl['name']}' was deleted.")
    else:
        _persist(templates, f"Removed '{label}'.")


def _on_delete_template() -> None:
    name = _sel_name()
    ss.sq_tpl_del_ok = False
    ss.pop("sq_tpl_sel", None)
    _persist(tpls.delete_template(ss.sq_templates, name), f"Template '{name}' deleted.")


def _on_import_templates() -> None:
    up = ss.get("sq_tpl_upload")
    if up is None:
        _set_msg("error", "Choose a templates.json file first.")
        return
    try:
        incoming = tpls.templates_from_json(up.getvalue())
    except ValueError as exc:
        _set_msg("error", f"Import failed: {exc}")
        return
    _persist(tpls.import_templates(ss.sq_templates, incoming),
             f"Imported {len(incoming)} template(s).")


def _on_run_template() -> None:
    tpl, df = _sel_template(), ss.sq_df
    start, end = ss.sq_start, ss.sq_end
    if tpl is None or df is None:
        return
    if start > end:
        _set_msg("error", "'From' date must be on or before the 'To' date.")
        return
    results = tpls.run_template(tpl, df, start, end, get_outlets(df))
    # Reports with no data already carry a warning explaining where the rows went
    sheets = [(r["label"], [r["reports"]]) for r in results
              if not r["error"] and tpls.has_data(r)]
    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in tpl["name"]).strip("_")
    ss.sq_tpl_results = {"name": tpl["name"], "results": results, "period": _period(start, end)}
    ss.sq_tpl_excel   = build_template_workbook(sheets) if sheets else None
    ss.sq_tpl_fname   = f"Square_{safe}_{start:%d-%m-%y}_to_{end:%d-%m-%y}.xlsx"
    ss.sq_view  = "templates"
    ss.sq_quick = None                         # template output replaces the quick report


def _on_quick_change() -> None:
    ss.sq_view = "quick"


# ── Pop-up report editor ─────────────────────────────────────────────────────
def _prefill_dialog(step: dict | None) -> None:
    """Fill the editor. A new report starts from the current page filters."""
    if step is None:
        step = {"report": "top10", "top_n": 10, "label": "",
                "outlets": ss.sq_outlets, "categories": ss.sq_cats,
                "exclude_items": ss.sq_excl, "include_items": ss.sq_only,
                "exclude_keywords": parse_keywords(ss.sq_kw), "visible_cols": ss.sq_vis_cols}
        label = ""
    else:
        # An auto-generated name follows the settings; a custom one is kept
        label = "" if step["label"] == tpls.default_step_label(step) else step["label"]
    ss.dlg_type    = tpls.choice_for(step["report"], step.get("top_n", 10))
    ss.dlg_label   = label
    ss.dlg_outlets = list(step["outlets"])
    ss.dlg_cats    = list(step["categories"])
    ss.dlg_excl    = list(step["exclude_items"])
    ss.dlg_only    = list(step["include_items"])
    ss.dlg_kw      = ", ".join(step["exclude_keywords"])
    ss.dlg_cols    = list(step["visible_cols"])


@st.dialog("Report settings", width="large")
def _report_dialog(tpl_name: str, idx: int | None) -> None:
    df = ss.sq_df
    st.caption(("New report" if idx is None else f"Editing report {idx + 1}")
               + f" in **{tpl_name}**")

    top_l, top_r = st.columns([1, 2])
    with top_l:
        st.selectbox("Report", list(tpls.STEP_CHOICES), key="dlg_type", format_func=CHOICES.get)

    outlets_all = get_outlets(df)
    ui.prune_state("dlg_outlets", outlets_all)
    outlets = st.multiselect("Outlets", outlets_all, key="dlg_outlets", placeholder="All outlets")
    cats_all = get_categories_sq(df, outlets or None)
    ui.prune_state("dlg_cats", cats_all)
    cats = st.multiselect("Categories", cats_all, key="dlg_cats", placeholder="All categories")

    items_all = get_items_sq(df, cats or None, outlets or None)
    e1, e2 = st.columns(2)
    with e1:
        ui.prune_state("dlg_excl", items_all)
        excl = st.multiselect("Exclude products", items_all, key="dlg_excl",
                              placeholder="No products excluded")
    with e2:
        ui.prune_state("dlg_only", items_all)
        only = st.multiselect("Only these products", items_all, key="dlg_only",
                              placeholder="All products")
    k1, k2 = st.columns(2)
    with k1:
        kw = st.text_input("Auto-exclude words", key="dlg_kw",
                           help="Comma-separated whole words, case and accents ignored. "
                                "'bag' removes 'Paper Bag' but keeps 'Baguette'.")
    with k2:
        cols = st.multiselect("Columns", tpls.VISIBLE_COL_OPTIONS, key="dlg_cols",
                              placeholder="Item Name only")

    report, top_n = tpls.STEP_CHOICES[ss.dlg_type]
    step = {"report": report, "top_n": top_n, "outlets": outlets, "categories": cats,
            "exclude_items": excl, "include_items": only,
            "exclude_keywords": parse_keywords(kw), "visible_cols": cols}
    norm = tpls.normalise_step(step)
    with top_r:
        st.text_input("Name (Excel sheet)", key="dlg_label", max_chars=31,
                      placeholder=norm["label"], help="Leave empty to use the suggested name.")

    # Live check against the uploaded file and the page dates
    counts = tpls.diagnose_counts(norm, df, ss.sq_start, ss.sq_end)
    period = _period(ss.sq_start, ss.sq_end)
    if counts[-1][1]:
        st.success(f"{counts[-1][1]:,} sales rows match for {period}.", icon="✅")
    else:
        trail = " → ".join(f"{n:,} {lab}" for lab, n in counts)
        st.warning(f"No sales match for {period}: {trail}.", icon="⚠️")

    b1, b2 = st.columns(2)
    with b1:
        if st.button("Cancel", width="stretch", key="dlg_cancel"):
            st.rerun()
    with b2:
        if st.button("💾 Save report", type="primary", width="stretch", key="dlg_save"):
            label = ss.dlg_label.strip()
            if label:
                step["label"] = label
            if idx is None:
                templates = tpls.add_step(ss.sq_templates, tpl_name, step)
                count = len(tpls.get_template(templates, tpl_name)["reports"])
                done = f"Added report {count} to '{tpl_name}'."
            else:
                templates = tpls.replace_step(ss.sq_templates, tpl_name, idx, step)
                done = f"Report {idx + 1} saved."
            _persist(templates, done)
            ss["_select_tpl"] = tpl_name      # applied before the selectbox renders
            st.rerun()


# ─────────────────────────────────────────────────────────────────────────────
# Header + settings
# ─────────────────────────────────────────────────────────────────────────────
ui.page_header("🟪", "Square reports",
               "Upload the Square export, set the dates — then run a template or a quick report")

with st.container(border=True, key="card_sq_settings"):
    ui.section_title("Data & filters")
    c1, right = st.columns([1.25, 3])
    with c1:
        sq_file = st.file_uploader("Square export (.csv)", type=["csv"], key="sq_upload")
    with right:
        c2, c3, c4 = st.columns([1, 1, 2])
    if sq_file is not None and sq_file.file_id != ss.sq_fid:
        try:
            ss.sq_df = load_square_csv(sq_file)
            ss.sq_fid = sq_file.file_id
        except Exception as exc:
            ss.sq_df, ss.sq_fid = None, None
            st.error(f"Could not read the file: {exc}")
    sq_df = ss.sq_df
    file_ready = sq_df is not None
    all_outlets = get_outlets(sq_df) if file_ready else []

    today = datetime.date.today()
    with c2:
        start_date = st.date_input("From", value=today.replace(day=1), key="sq_start",
                                   format="DD/MM/YYYY")
    with c3:
        end_date = st.date_input("To", value=today, key="sq_end", format="DD/MM/YYYY")
    with c4:
        if file_ready:
            ui.prune_state("sq_outlets", all_outlets)
        selected_outlets = st.multiselect("Outlets", all_outlets, key="sq_outlets",
                                          placeholder="All outlets", disabled=not file_ready)

    all_cats = get_categories_sq(sq_df, selected_outlets or None) if file_ready else []
    if file_ready:
        ui.prune_state("sq_cats", all_cats)
    with right:                                # fills the space beside the uploader
        selected_cats = st.multiselect("Categories", all_cats, key="sq_cats",
                                       placeholder="All categories", disabled=not file_ready)

    all_items = (get_items_sq(sq_df, selected_cats or None, selected_outlets or None)
                 if file_ready else [])
    if file_ready:
        ui.prune_state("sq_excl", all_items)
        ui.prune_state("sq_only", all_items)
    exclude_keywords = parse_keywords(ss.sq_kw)
    auto_excluded = match_keywords(all_items, exclude_keywords)

    # Constant label: a changing label would make Streamlit re-create (and collapse)
    # the expander on every pick. The status chips below show what's active.
    with st.expander("More filters — exclude, only these products, auto-exclude words, columns"):
        m1, m2 = st.columns(2)
        m3, m4 = st.columns(2)
        with m1:
            excluded_items = st.multiselect("Exclude products", all_items, key="sq_excl",
                                            placeholder="None", disabled=not file_ready)
        with m2:
            only_items = st.multiselect("Only these products", all_items, key="sq_only",
                                        placeholder="All products", disabled=not file_ready)
        with m3:
            st.text_input("Auto-exclude words", key="sq_kw",
                          help="Comma-separated whole words, case and accents ignored. "
                               "'bag' removes 'Paper Bag' but keeps 'Baguette'.")
            if auto_excluded:
                shown = ", ".join(auto_excluded[:5])
                extra = f" +{len(auto_excluded) - 5} more" if len(auto_excluded) > 5 else ""
                st.caption(f"Removing: {shown}{extra}")
        with m4:
            selected_cols = st.multiselect("Columns", tpls.VISIBLE_COL_OPTIONS, key="sq_vis_cols",
                                           placeholder="Item Name only")

ui.chips([
    ("✅", f"{len(sq_df):,} sales rows", "ok") if file_ready else ("⏳", "Square CSV needed", "muted"),
    ("🏪", f"{len(selected_outlets)} of {len(all_outlets)} outlets" if selected_outlets
     else f"All {len(all_outlets)} outlets", "info") if file_ready else None,
    ("🏷️", f"{len(selected_cats)} categor{'y' if len(selected_cats) == 1 else 'ies'}"
     if selected_cats else "All categories", "info") if file_ready else None,
    ("🎯", f"Only {len(only_items)} products", "info") if only_items else None,
    ("🚫", f"{len(excluded_items) + len(auto_excluded)} excluded", "warn")
    if excluded_items or auto_excluded else None,
    ("📑", "Columns: " + (", ".join(selected_cols) or "Item Name"), "muted")
    if selected_cols != tpls.VISIBLE_COL_OPTIONS else None,
    ("⚠️", "'From' is after 'To'", "err") if start_date > end_date else None,
])

# ─────────────────────────────────────────────────────────────────────────────
# 📁 Templates
# ─────────────────────────────────────────────────────────────────────────────
templates = ss.sq_templates
names = [t["name"] for t in templates]

# Keep the template picker valid before it renders
if "_select_tpl" in ss:
    ss.sq_tpl_sel = ss.pop("_select_tpl")
    ss.sq_tpl_new = ""
if ss.get("sq_tpl_sel") not in names + [NEW_TPL]:
    ss.sq_tpl_sel = names[0] if names else NEW_TPL

msg = ss.sq_tpl_msg
ss.sq_tpl_msg = None                          # show each message once
if msg:
    if msg[0] == "success":
        st.toast(msg[1], icon="✅")
    else:
        getattr(st, msg[0])(msg[1])

open_dialog = None                            # (template name, step index | None)

with st.expander(f"📁 Templates · {len(names)} saved — run your whole routine in one click",
                 expanded=True):
    h1, h2, h3 = st.columns([2.6, 1.5, 0.45], vertical_alignment="bottom")
    with h1:
        st.selectbox("Template", names + [NEW_TPL], key="sq_tpl_sel")
    is_new = ss.sq_tpl_sel == NEW_TPL
    cur = None if is_new else _sel_template()
    with h2:
        n_rep = len(cur["reports"]) if cur else 0
        st.button(f"▶  Run → Excel ({n_rep} sheet{'s' if n_rep != 1 else ''})",
                  type="primary", width="stretch", key="sq_tpl_run",
                  disabled=not (file_ready and cur), on_click=_on_run_template,
                  help="Runs every report below for the dates above — one sheet per report.")
    with h3:
        with st.popover("⋯", help="Backup, import, delete", width="stretch"):
            st.markdown("**Template file**")
            st.download_button("⬇️ Download templates.json", data=tpls.templates_to_json(templates),
                               file_name="templates.json", mime="application/json",
                               width="stretch", key="sq_tpl_dl", disabled=not templates)
            st.file_uploader("Import templates.json", type=["json"], key="sq_tpl_upload")
            st.button("Import", width="stretch", key="sq_tpl_import",
                      on_click=_on_import_templates)
            st.caption("On a hosted server saved templates are lost on redeploy — download "
                       "this file and commit it to the repo, or set `SQ_TEMPLATES_PATH` to a "
                       "persistent volume.")
            if cur:
                st.divider()
                st.checkbox(f"Yes, delete '{cur['name']}'", key="sq_tpl_del_ok")
                st.button("🗑 Delete template", width="stretch", key="sq_tpl_del",
                          disabled=not ss.get("sq_tpl_del_ok"), on_click=_on_delete_template)

    if is_new:
        st.text_input("New template name", key="sq_tpl_new", placeholder="e.g. Weekly routine")
        st.caption("Give it a name, then add its first report — the template is saved with it.")

    if cur:
        for i, step in enumerate(cur["reports"]):
            with st.container(border=True, key=f"step_{i}"):
                a, b = st.columns([6, 1.9], vertical_alignment="center")
                with a:
                    ui.step_row_text(i + 1, step["label"], _step_summary(step))
                with b:
                    bc = st.columns(4, gap="small")
                    if bc[0].button("✏️", key=f"sq_step_edit_{i}", type="tertiary",
                                    help="Edit this report", disabled=not file_ready):
                        open_dialog = (cur["name"], i)
                    bc[1].button("↑", key=f"sq_step_up_{i}", type="tertiary", help="Move up",
                                 disabled=i == 0, on_click=_on_step_move, args=(i, -1))
                    bc[2].button("↓", key=f"sq_step_dn_{i}", type="tertiary", help="Move down",
                                 disabled=i == len(cur["reports"]) - 1,
                                 on_click=_on_step_move, args=(i, 1))
                    bc[3].button("🗑", key=f"sq_step_rm_{i}", type="tertiary",
                                 help="Remove this report", on_click=_on_step_remove, args=(i,))

    target = _sel_name()
    if st.button("➕ Add report", key="sq_step_add", disabled=not (file_ready and target)):
        if is_new and target in names:
            st.error(f"A template called '{target}' already exists — pick it in the list.")
        else:
            open_dialog = (target, None)
    if not file_ready:
        st.caption("Upload a Square CSV above to add, edit or run reports.")

if open_dialog:
    tpl_name, idx = open_dialog
    tpl = tpls.get_template(ss.sq_templates, tpl_name)
    _prefill_dialog(tpl["reports"][idx] if (tpl and idx is not None) else None)
    _report_dialog(tpl_name, idx)

# ─────────────────────────────────────────────────────────────────────────────
# ⚡ Quick report
# ─────────────────────────────────────────────────────────────────────────────
with st.container(border=True, key="card_sq_quick"):
    ui.section_title("⚡ Quick report", "one report from the filters above")
    quick = st.segmented_control("Quick report", list(tpls.STEP_CHOICES), format_func=CHOICES.get,
                                 key="sq_quick", label_visibility="collapsed",
                                 disabled=not file_ready, on_change=_on_quick_change)

if file_ready and quick and ss.sq_view != "templates" and start_date <= end_date:
    report, top_n = tpls.STEP_CHOICES[quick]
    run_key = (quick, str(start_date), str(end_date), tuple(selected_outlets),
               tuple(selected_cats), tuple(excluded_items), tuple(only_items),
               tuple(exclude_keywords), tuple(selected_cols), ss.sq_fid)
    if run_key != ss._sq_key:
        step = {"report": report, "top_n": top_n, "outlets": selected_outlets,
                "categories": selected_cats, "exclude_items": excluded_items,
                "include_items": only_items, "exclude_keywords": exclude_keywords,
                "visible_cols": selected_cols}
        with st.spinner("Building report…"):
            try:
                reports = tpls.build_reports(
                    sq_df, report, start_date, end_date,
                    outlets=selected_outlets, all_outlets=all_outlets,
                    categories=selected_cats, exclude_items=excluded_items,
                    include_items=only_items, exclude_keywords=exclude_keywords,
                    visible_cols=selected_cols, top_n=top_n)
                if all(len(df) <= 1 for df, _ in reports.values()):
                    ss.sq_result = {"empty": tpls.diagnose_step(
                        tpls.normalise_step(step), sq_df, start_date, end_date)}
                else:
                    title = f"{tpls.report_name(report, top_n)} · {_period(start_date, end_date)}"
                    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_"
                                   for ch in title).strip("_")
                    ss.sq_result = {"reports": reports, "title": title,
                                    "excel": build_square_excel(reports),
                                    "fname": f"Square_{safe}.xlsx"}
            except Exception as exc:
                ss.sq_result = {"error": str(exc)}
        ss._sq_key = run_key

# ─────────────────────────────────────────────────────────────────────────────
# Output
# ─────────────────────────────────────────────────────────────────────────────
if ss.sq_view == "templates" and ss.sq_tpl_results:
    run = ss.sq_tpl_results
    results = run["results"]
    with st.container(border=True, key="card_sq_output"):
        ok = sum(1 for r in results if not r["error"] and tpls.has_data(r))
        ui.download_row(f"{run['name']} · {ok} of {len(results)} reports · {run['period']}",
                        ss.sq_tpl_excel, ss.sq_tpl_fname, key="sq_tpl_dl_xlsx")
        ui.chips([
            ("⚠️", f"{len(results) - ok} report(s) have no data or an error — not in the Excel file",
             "warn") if ok < len(results) else None,
        ])
        outer = st.tabs([
            f"{'⚠️' if (r['error'] or not tpls.has_data(r)) else '📄'} {i + 1}. {r['label']}"
            for i, r in enumerate(results)
        ])
        for tab, res in zip(outer, results):
            with tab:
                if res["error"]:
                    st.error(f"Could not run this report: {res['error']}")
                    continue
                for w in res["warnings"]:
                    st.warning(w)
                keys = list(res["reports"])
                if keys and tpls.has_data(res):
                    for inner, key in zip(st.tabs(keys), keys):
                        with inner:
                            ui.preview_table(*res["reports"][key])

elif ss.sq_view != "templates" and quick and ss.sq_result and file_ready:
    res = ss.sq_result
    with st.container(border=True, key="card_sq_output"):
        if res.get("error"):
            st.error(f"Report error: {res['error']}")
        elif res.get("empty"):
            st.warning(f"No sales match these filters: {res['empty']}.", icon="🔎")
        else:
            ui.download_row(res["title"], res["excel"], res["fname"], key="sq_dl_btn")
            keys = list(res["reports"])
            for tab, key in zip(st.tabs(keys), keys):
                with tab:
                    ui.preview_table(*res["reports"][key])

elif not file_ready:
    ui.empty_state("Getting started", [
        "Upload your <b>Square POS export</b> (.csv) and set the <b>From</b> / <b>To</b> dates.",
        "<b>Templates:</b> pick your routine and press <b>▶ Run</b> — one Excel file, one sheet per report.",
        "New routine? Choose <b>➕ New template…</b>, name it, then <b>➕ Add report</b> for each report.",
        "<b>Quick report:</b> set outlets / categories above and pick a report for a one-off.",
    ])
