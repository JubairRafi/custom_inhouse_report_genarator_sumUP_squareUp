"""
views/sumup.py
==============
SumUp reports for Kings Road + St Martin (two Excel exports).

Layout (compact, one page):
  header · settings card (files, dates, categories, exclusions) · status chips
  · report picker · output card (title + download, tabs per outlet)
"""
from __future__ import annotations

import datetime

import streamlit as st

import ui
from data_loader import load_outlet_file, get_categories, get_items_for_categories
from excel_exporter import build_excel
from report_engine import (
    top10_combined, top10_single,
    worst5_combined, worst5_single,
    all_items_combined, all_items_single,
    category_totals_combined, category_totals_single,
)

REPORTS = {
    "top10":           "🏆 Top 10",
    "top5":            "🏆 Top 5",
    "worst5":          "📉 Worst 5",
    "all_items":       "📋 All Items",
    "category_totals": "📊 Category Totals",
}

for _k, _v in {
    "kings_df": None, "kings_fid": None,
    "stmartin_df": None, "stmartin_fid": None,
    "cat_filter": [], "item_filter": [],
    "su_result": None, "_su_key": None,
}.items():
    st.session_state.setdefault(_k, _v)


def _load(file, df_key: str, fid_key: str, label: str) -> None:
    """Parse an uploaded export once per file (not on every rerun)."""
    if file is None or file.file_id == st.session_state[fid_key]:
        return
    try:
        st.session_state[df_key] = load_outlet_file(file)
        st.session_state[fid_key] = file.file_id
    except ValueError as exc:
        st.session_state[df_key] = None
        st.session_state[fid_key] = None
        st.error(f"{label} file: {exc}")


def _run(choice: str, kdf, sdf, start, end, cats, excl) -> dict:
    """Build the three reports (combined + each outlet) and the Excel file."""
    kw = dict(categories=cats or None, exclude_items=excl or None)
    if choice in ("top10", "top5"):
        n = 5 if choice == "top5" else 10
        rc, tc = top10_combined(kdf, sdf, start, end, n=n, **kw)
        rk, tk = top10_single(kdf, "Kings", start, end, n=n, **kw)
        rs, ts = top10_single(sdf, "St Martin", start, end, n=n, **kw)
    elif choice == "worst5":
        rc, tc = worst5_combined(kdf, sdf, start, end, **kw)
        rk, tk = worst5_single(kdf, "Kings", start, end, **kw)
        rs, ts = worst5_single(sdf, "St Martin", start, end, **kw)
    elif choice == "all_items":
        rc, tc = all_items_combined(kdf, sdf, start, end, **kw)
        rk, tk = all_items_single(kdf, "Kings", start, end, **kw)
        rs, ts = all_items_single(sdf, "St Martin", start, end, **kw)
    else:
        rc, tc = category_totals_combined(kdf, sdf, start, end, **kw)
        rk, tk = category_totals_single(kdf, "Kings", start, end, **kw)
        rs, ts = category_totals_single(sdf, "St Martin", start, end, **kw)

    if all(len(df) <= 1 for df in (rc, rk, rs)):
        return {"empty": True}
    safe = tc.replace(" \u2013 ", "_").replace(" ", "_").replace("/", "-")
    return {
        "title": tc,
        "tabs": {"📊 Combined": (rc, tc), "🟣 Kings Road": (rk, tk), "🔵 St Martin": (rs, ts)},
        "excel": build_excel(rc, tc, rk, tk, rs, ts),
        "fname": f"{safe}.xlsx",
    }


# ── Header ───────────────────────────────────────────────────────────────────
ui.page_header("📊", "SumUp reports",
               "Kings Road & St Martin · upload both exports, pick the dates, choose a report")

# ── Settings ─────────────────────────────────────────────────────────────────
with st.container(border=True, key="card_su_settings"):
    ui.section_title("Data & filters")
    c1, c2, right = st.columns([1.05, 1.05, 2])
    with c1:
        kings_file = st.file_uploader("Kings Road export", type=["xlsx", "xls"], key="kings_upload")
    with c2:
        stm_file = st.file_uploader("St Martin export", type=["xlsx", "xls"], key="stmartin_upload")
    today = datetime.date.today()
    with right:                                # dates + filters beside the uploaders
        c3, c4 = st.columns(2)
    with c3:
        start_date = st.date_input("From", value=today.replace(day=1), key="start_date",
                                   format="DD/MM/YYYY")
    with c4:
        end_date = st.date_input("To", value=today, key="end_date", format="DD/MM/YYYY")

    _load(kings_file, "kings_df", "kings_fid", "Kings Road")
    _load(stm_file, "stmartin_df", "stmartin_fid", "St Martin")
    kdf, sdf = st.session_state.kings_df, st.session_state.stmartin_df

    all_cats = sorted(set(get_categories(kdf) if kdf is not None else [])
                      | set(get_categories(sdf) if sdf is not None else []))
    r1 = r2 = right
    with r1:
        ui.prune_state("cat_filter", all_cats)
        selected_cats = st.multiselect("Categories", all_cats, key="cat_filter",
                                       placeholder="All categories", disabled=not all_cats)
    all_items = sorted(
        set(get_items_for_categories(kdf, selected_cats or None) if kdf is not None else [])
        | set(get_items_for_categories(sdf, selected_cats or None) if sdf is not None else []))
    with r2:
        ui.prune_state("item_filter", all_items)
        excluded_items = st.multiselect("Exclude products", all_items, key="item_filter",
                                        placeholder="No products excluded", disabled=not all_items)

files_ready = kdf is not None and sdf is not None

ui.chips([
    ("✅", f"Kings Road · {len(kdf):,} rows", "ok") if kdf is not None
    else ("⏳", "Kings Road file needed", "muted"),
    ("✅", f"St Martin · {len(sdf):,} rows", "ok") if sdf is not None
    else ("⏳", "St Martin file needed", "muted"),
    ("🏷️", f"{len(selected_cats)} categor{'y' if len(selected_cats) == 1 else 'ies'}"
     if selected_cats else "All categories", "info") if files_ready else None,
    ("🚫", f"{len(excluded_items)} excluded", "warn") if excluded_items else None,
    ("⚠️", "'From' is after 'To'", "err") if start_date > end_date else None,
])

# ── Report picker ────────────────────────────────────────────────────────────
with st.container(border=True, key="card_su_report"):
    ui.section_title("Report", "pick one — it builds straight away")
    choice = st.segmented_control(
        "Report", list(REPORTS), format_func=REPORTS.get, key="su_report",
        label_visibility="collapsed", disabled=not files_ready,
    )
    if not files_ready:
        st.caption("Upload both exports above to enable the reports.")

# ── Generate (only when something changed) ───────────────────────────────────
if files_ready and choice and start_date <= end_date:
    run_key = (choice, str(start_date), str(end_date), tuple(sorted(selected_cats)),
               tuple(sorted(excluded_items)), st.session_state.kings_fid,
               st.session_state.stmartin_fid)
    if run_key != st.session_state._su_key:
        with st.spinner("Building report…"):
            try:
                st.session_state.su_result = _run(choice, kdf, sdf, start_date, end_date,
                                                  selected_cats, excluded_items)
            except Exception as exc:
                st.session_state.su_result = {"error": str(exc)}
        st.session_state._su_key = run_key

# ── Output ───────────────────────────────────────────────────────────────────
res = st.session_state.su_result
if files_ready and choice and res:
    with st.container(border=True, key="card_su_output"):
        if res.get("error"):
            st.error(f"Report error: {res['error']}")
        elif res.get("empty"):
            st.warning("No sales match these dates and filters.", icon="🔎")
        else:
            ui.download_row(res["title"], res["excel"], res["fname"], key="su_dl")
            for tab, (df, title) in zip(st.tabs(list(res["tabs"])), res["tabs"].values()):
                with tab:
                    ui.preview_table(df, title)
elif not files_ready:
    ui.empty_state("Getting started", [
        "Upload the <b>Kings Road</b> and <b>St Martin</b> SumUp exports (.xlsx).",
        "Set the <b>From</b> / <b>To</b> dates, and optionally categories or products to exclude.",
        "Pick a <b>report</b> — Top 10, Top 5, Worst 5, All Items or Category Totals.",
        "Check the preview, then <b>Download Excel</b>.",
    ])
