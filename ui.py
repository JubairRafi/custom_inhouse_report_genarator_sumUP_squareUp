"""
ui.py
=====
Shared look-and-feel for every page: one stylesheet plus small components
(header, status chips, section titles, empty state, report table, download row).

Colours come from .streamlit/config.toml (light theme, indigo accent);
this file only adds layout polish and effects.
"""
from __future__ import annotations

import html
import math

import pandas as pd
import streamlit as st

_CSS = """
<style>
@keyframes ui-fade-up { from { opacity: 0; transform: translateY(6px); } to { opacity: 1; transform: none; } }

/* Compact page */
[data-testid="stMainBlockContainer"], .block-container {
  padding-top: 1.4rem; padding-bottom: 3rem; max-width: 1400px;
}
[data-testid="stHeader"] { background: transparent; }
[data-testid="stHeaderActionElements"] { display: none; }
[data-testid="stSidebar"] { border-right: 1px solid #E5E7EB; }

/* Cards: bordered containers with a key starting "card" + expanders */
[class*="st-key-card"] {
  background: #FFFFFF; border: 1px solid #E5E7EB !important; border-radius: 14px;
  box-shadow: 0 1px 2px rgba(16,24,40,.04), 0 6px 18px rgba(16,24,40,.05);
  padding: 14px 18px 8px 18px; animation: ui-fade-up .35s ease both;
}
[data-testid="stExpander"] details {
  background: #FFFFFF; border: 1px solid #E5E7EB; border-radius: 14px;
  box-shadow: 0 1px 2px rgba(16,24,40,.04), 0 6px 18px rgba(16,24,40,.05);
  animation: ui-fade-up .35s ease both;
}
[data-testid="stExpander"] summary { font-weight: 600; padding-top: .7rem; padding-bottom: .7rem; }
[data-testid="stExpander"] summary:hover { color: #4F46E5; }

/* Inner rows (template steps) */
[class*="st-key-step"] {
  background: #FAFAFD; border: 1px solid #EEF0F6 !important; border-radius: 10px;
  padding: 6px 10px 2px 12px; transition: border-color .15s ease, box-shadow .15s ease;
}
[class*="st-key-step"]:hover { border-color: #C7D2FE !important; box-shadow: 0 2px 10px rgba(79,70,229,.08); }

/* Buttons: smooth hover lift */
.stButton > button, .stDownloadButton > button, [data-testid="stPopover"] > div > button {
  border-radius: 10px; font-weight: 600;
  transition: transform .15s ease, box-shadow .15s ease, background-color .15s ease, border-color .15s ease;
}
.stButton > button:hover, .stDownloadButton > button:hover, [data-testid="stPopover"] > div > button:hover {
  transform: translateY(-1px); box-shadow: 0 6px 16px rgba(79,70,229,.16);
}
.stButton > button:active, .stDownloadButton > button:active { transform: translateY(0); }
[data-testid="stBaseButton-primary"] {
  background: linear-gradient(135deg, #4F46E5 0%, #7C3AED 100%); border: none;
}
[data-testid="stBaseButton-primary"]:hover { box-shadow: 0 8px 20px rgba(79,70,229,.30) !important; }
[data-testid="stBaseButton-tertiary"]:hover { transform: none; box-shadow: none; background: #EEF2FF; }

/* Tabs as pills */
.stTabs [data-baseweb="tab-list"] { gap: 4px; background: #F1F3F9; padding: 4px; border-radius: 10px; flex-wrap: wrap; }
.stTabs [data-baseweb="tab"] { border-radius: 8px; padding: 6px 14px; height: auto; transition: background-color .15s ease; }
.stTabs [data-baseweb="tab"]:hover { background: rgba(255,255,255,.7); }
.stTabs [aria-selected="true"] { background: #FFFFFF; box-shadow: 0 1px 3px rgba(16,24,40,.10); }
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] { display: none; }

/* Compact file uploader */
[data-testid="stFileUploaderDropzone"] { padding: 10px 12px; border-radius: 10px; }
[data-testid="stFileUploaderDropzoneInstructions"] small { display: none; }

/* Header, sections, chips, empty state */
.ui-header { display: flex; align-items: center; gap: 12px; margin: 0 0 14px 0; animation: ui-fade-up .3s ease both; }
.ui-header .ui-icon {
  width: 42px; height: 42px; border-radius: 12px; display: grid; place-items: center; font-size: 21px;
  background: linear-gradient(135deg, #EEF2FF, #F5F3FF); border: 1px solid #E0E7FF;
}
.ui-header h1 { font-size: 1.35rem; line-height: 1.2; margin: 0; padding: 0; font-weight: 700; color: #111827; }
.ui-header p { margin: 2px 0 0 0; color: #6B7280; font-size: .86rem; }
.ui-section { display: flex; align-items: baseline; gap: 8px; margin: 2px 0 8px 0; }
.ui-section b { font-size: .74rem; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; color: #4F46E5; }
.ui-section span { font-size: .8rem; color: #9CA3AF; }
.ui-chips { display: flex; flex-wrap: wrap; gap: 6px; margin: 2px 0 12px 0; }
.ui-chip {
  display: inline-flex; align-items: center; gap: 6px; padding: 3px 10px; border-radius: 999px;
  font-size: .8rem; font-weight: 500; border: 1px solid; animation: ui-fade-up .3s ease both;
}
.ui-chip.ok    { background: #ECFDF5; color: #047857; border-color: #A7F3D0; }
.ui-chip.warn  { background: #FFFBEB; color: #B45309; border-color: #FDE68A; }
.ui-chip.info  { background: #EEF2FF; color: #4338CA; border-color: #C7D2FE; }
.ui-chip.muted { background: #F3F4F6; color: #6B7280; border-color: #E5E7EB; }
.ui-chip.err   { background: #FEF2F2; color: #B91C1C; border-color: #FECACA; }
.ui-empty {
  background: #FFFFFF; border: 1px dashed #C7D2FE; border-radius: 14px; padding: 18px 22px;
  animation: ui-fade-up .35s ease both;
}
.ui-empty h4 { margin: 0 0 8px 0; font-size: 1rem; color: #111827; }
.ui-empty ol { margin: 0; padding-left: 1.2rem; color: #4B5563; line-height: 1.9; font-size: .9rem; }
.ui-num {
  display: inline-grid; place-items: center; width: 24px; height: 24px; border-radius: 8px;
  background: #EEF2FF; color: #4338CA; font-weight: 700; font-size: .8rem;
}
.ui-step-title { font-weight: 600; color: #111827; font-size: .92rem; }
.ui-step-sub { color: #6B7280; font-size: .78rem; line-height: 1.35; }
</style>
"""


def inject_css() -> None:
    st.markdown(_CSS, unsafe_allow_html=True)


def page_header(icon: str, title: str, subtitle: str = "") -> None:
    sub = f"<p>{html.escape(subtitle)}</p>" if subtitle else ""
    st.markdown(
        f'<div class="ui-header"><div class="ui-icon">{icon}</div>'
        f'<div><h1>{html.escape(title)}</h1>{sub}</div></div>',
        unsafe_allow_html=True,
    )


def section_title(title: str, hint: str = "") -> None:
    hint_html = f"<span>{html.escape(hint)}</span>" if hint else ""
    st.markdown(f'<div class="ui-section"><b>{html.escape(title)}</b>{hint_html}</div>',
                unsafe_allow_html=True)


def chips(items) -> None:
    """items: iterable of (icon, text, tone) with tone in ok/warn/info/muted/err; None skipped."""
    parts = [
        f'<span class="ui-chip {tone}">{icon} {html.escape(text)}</span>'
        for item in items if item
        for icon, text, tone in [item]
    ]
    if parts:
        st.markdown(f'<div class="ui-chips">{"".join(parts)}</div>', unsafe_allow_html=True)


def empty_state(title: str, steps: list[str]) -> None:
    lis = "".join(f"<li>{s}</li>" for s in steps)   # steps may contain trusted <b> markup
    st.markdown(f'<div class="ui-empty"><h4>{html.escape(title)}</h4><ol>{lis}</ol></div>',
                unsafe_allow_html=True)


def step_row_text(num: int, title: str, subtitle: str) -> None:
    st.markdown(
        f'<div style="display:flex;gap:10px;align-items:flex-start;">'
        f'<span class="ui-num">{num}</span><div><div class="ui-step-title">{html.escape(title)}</div>'
        f'<div class="ui-step-sub">{html.escape(subtitle)}</div></div></div>',
        unsafe_allow_html=True,
    )


def prune_state(key: str, options: list) -> None:
    """Keep only values that are valid options (call before the widget renders)."""
    allowed = set(options)
    st.session_state[key] = [v for v in (st.session_state.get(key) or []) if v in allowed]


def download_row(title: str, data: bytes | None, file_name: str, key: str,
                 label: str = "Download Excel") -> None:
    c1, c2 = st.columns([4, 1.3], vertical_alignment="center")
    with c1:
        st.markdown(f"**{html.escape(title)}**")
    with c2:
        if data:
            st.download_button(
                f"⬇️ {label}", data=data, file_name=file_name, type="primary",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch", key=key,
            )


# ── Report tables ────────────────────────────────────────────────────────────

def _is_blank(v) -> bool:
    return v is None or (isinstance(v, float) and math.isnan(v)) or (isinstance(v, str) and not v.strip())


def _is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool) and not _is_blank(v)


def _fmt_num(v) -> str:
    if _is_blank(v):
        return ""
    if _is_number(v):
        return f"{int(v):,}" if float(v).is_integer() else f"{v:,.2f}"
    return str(v)


def _fmt_money(v) -> str:
    if _is_number(v):
        return f"£{v:,.2f}"
    return "" if _is_blank(v) else str(v)


def preview_table(df: pd.DataFrame, title: str = "", key: str | None = None) -> None:
    """One table per report: whole numbers without '.0', £ columns as money,
    the total row (and weekly subtotals) highlighted."""
    if title:
        st.caption(title)
    if df is None or len(df) == 0:
        st.info("No data for this selection.")
        return
    # Drop trailing all-blank spacer rows (kept in Excel, noise on screen)
    end = len(df)
    while end > 1 and all(_is_blank(v) for v in df.iloc[end - 1].values):
        end -= 1
    df = df.iloc[:end].reset_index(drop=True)

    label_col = next((c for c in df.columns if c != "#SL"), df.columns[0])
    labels = [str(v).strip() if not _is_blank(v) else "" for v in df[label_col]]
    # Subtotal rows ("Pastry Total") only stand out when mixed with item rows
    data_labels = [l for l in labels if l and l.upper() != "TOTAL"]
    mixed = any(l.endswith(" Total") for l in data_labels) and not all(
        l.endswith(" Total") for l in data_labels)
    last = len(df) - 1

    def row_style(row):
        i = row.name
        name = labels[i]
        has_num = any(_is_number(v) for v in row.values)
        if name.upper() == "TOTAL" or (i == last and not name and has_num):
            css = "background-color:#EEF2FF;color:#312E81;font-weight:700"
        elif mixed and name.endswith(" Total"):
            css = "background-color:#F5F3FF;font-weight:600"
        else:
            css = ""
        return [css] * len(row)

    show = df.reset_index(drop=True)
    money = [c for c in show.columns if "£" in str(c)]
    other = [c for c in show.columns if c not in money]
    styler = show.style.format(_fmt_num, subset=other)
    if money:
        styler = styler.format(_fmt_money, subset=money)
    styler = styler.apply(row_style, axis=1)

    col_cfg = {"#SL": st.column_config.Column(width="small")} if "#SL" in show.columns else None
    st.dataframe(styler, hide_index=True, width="stretch",
                 height=min(38 + 35 * len(show), 700), column_config=col_cfg, key=key)
