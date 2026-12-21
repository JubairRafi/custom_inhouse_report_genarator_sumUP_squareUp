"""
square_templates.py
===================
Saved report templates for the Square page, plus the shared
"build the reports for one report type" logic used by both the manual
report buttons and template runs.

No Streamlit code here — pure data logic, easy to test.

Storage
-------
Templates live in a JSON file:
    SQ_TEMPLATES_PATH env var (e.g. a Railway volume), else <project>/templates.json
On hosts with an ephemeral disk, download the file from the page and commit it.
"""
from __future__ import annotations

import functools
import json
import os
import pathlib
from datetime import date

import pandas as pd

from square_loader import (
    COL_CATEGORY, COL_ITEM, COL_OUTLET,
    match_keywords, parse_keywords,
)
from square_report_engine import (
    top10_sq, worst5_sq, all_items_sq, category_totals_sq, weekly_by_day_sq,
)

# ── Constants ────────────────────────────────────────────────────────────────
TEMPLATES_PATH = pathlib.Path(
    os.environ.get("SQ_TEMPLATES_PATH", "").strip()
    or pathlib.Path(__file__).parent / "templates.json"
)

REPORT_FNS = {
    "top10":           top10_sq,
    "worst5":          worst5_sq,
    "all_items":       all_items_sq,
    "category_totals": category_totals_sq,
    "weekly_by_day":   weekly_by_day_sq,
}

REPORT_LABELS = {
    "top10":           "🏆 Top N",
    "worst5":          "📉 Worst 5",
    "all_items":       "📋 All Items",
    "category_totals": "📊 Category Totals",
    "weekly_by_day":   "📅 Weekly by Day",
}

VISIBLE_COL_OPTIONS = ["#SL", "Category", "Qty", "Net Sales £"]
DEFAULT_KEYWORDS = "bag, annulé"

_LIST_KEYS = ("reports", "outlets", "categories", "exclude_items",
              "include_items", "exclude_keywords", "visible_cols")


# ── Template schema ──────────────────────────────────────────────────────────

def normalise_template(raw: dict) -> dict:
    """Validate one template dict; unknown keys are dropped. Raises ValueError."""
    if not isinstance(raw, dict):
        raise ValueError("Each template must be an object.")
    name = str(raw.get("name", "")).strip()
    if not name:
        raise ValueError("A template is missing its name.")

    tpl: dict = {"name": name}
    for key in _LIST_KEYS:
        val = raw.get(key) or []
        if isinstance(val, str):
            val = parse_keywords(val) if key == "exclude_keywords" else [val]
        if not isinstance(val, list):
            raise ValueError(f"Template '{name}': '{key}' must be a list.")
        tpl[key] = [str(v) for v in val if str(v).strip()]

    tpl["reports"] = [r for r in tpl["reports"] if r in REPORT_FNS]
    if not tpl["reports"]:
        raise ValueError(f"Template '{name}' has no valid report type.")

    try:
        top_n = int(raw.get("top_n", 10))
    except (TypeError, ValueError):
        top_n = 10
    tpl["top_n"] = top_n if top_n in (5, 10) else 10

    tpl["visible_cols"] = [c for c in tpl["visible_cols"] if c in VISIBLE_COL_OPTIONS]
    if "visible_cols" not in raw:
        tpl["visible_cols"] = list(VISIBLE_COL_OPTIONS)

    # Fixed key order keeps the JSON file tidy and diff-friendly
    order = ["name", "reports", "top_n", "outlets", "categories",
             "exclude_items", "include_items", "exclude_keywords", "visible_cols"]
    return {k: tpl[k] for k in order}


def templates_from_json(data: bytes | str) -> list[dict]:
    """Parse a templates.json payload. Raises ValueError on bad content."""
    try:
        obj = json.loads(data)
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        raise ValueError(f"Not a valid JSON file: {exc}") from exc
    items = obj.get("templates", []) if isinstance(obj, dict) else obj
    if not isinstance(items, list):
        raise ValueError("Expected a list of templates.")
    out: list[dict] = []
    seen: set[str] = set()
    for raw in items:
        tpl = normalise_template(raw)
        if tpl["name"] in seen:
            raise ValueError(f"Duplicate template name: '{tpl['name']}'.")
        seen.add(tpl["name"])
        out.append(tpl)
    return out


def templates_to_json(templates: list[dict]) -> bytes:
    payload = {"version": 1, "templates": [normalise_template(t) for t in templates]}
    return json.dumps(payload, indent=2, ensure_ascii=False).encode("utf-8")


def load_templates(path: pathlib.Path | None = None) -> list[dict]:
    """Load templates from disk; a missing file means no templates."""
    path = path or TEMPLATES_PATH
    if not path.exists():
        return []
    return templates_from_json(path.read_bytes())


def save_templates(templates: list[dict], path: pathlib.Path | None = None) -> None:
    path = path or TEMPLATES_PATH
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_bytes(templates_to_json(templates))
    tmp.replace(path)   # atomic swap so a crash never leaves a half-written file


def upsert_template(templates: list[dict], tpl: dict) -> list[dict]:
    """Return a new list with `tpl` added, or replacing the same-named one."""
    tpl = normalise_template(tpl)
    out = [t for t in templates if t["name"] != tpl["name"]]
    idx = next((i for i, t in enumerate(templates) if t["name"] == tpl["name"]), len(out))
    out.insert(idx, tpl)
    return out


# ── Resolving a template against the uploaded file ───────────────────────────

def resolve_template(tpl: dict, df: pd.DataFrame) -> tuple[dict, list[str]]:
    """
    Drop outlets / categories / products the uploaded file doesn't contain,
    returning (cleaned_template, warnings).
    """
    tpl = dict(tpl)
    warnings: list[str] = []

    def _keep(key: str, available: set[str], what: str) -> None:
        wanted = tpl.get(key) or []
        kept   = [v for v in wanted if v in available]
        if wanted and not kept:
            # An empty list means "all" — never silently widen the report.
            raise ValueError(f"None of the template's {what} are in this file.")
        missing = [v for v in wanted if v not in available]
        if missing:
            warnings.append(f"{what.capitalize()} not in this file, skipped: {', '.join(missing)}")
        tpl[key] = kept

    _keep("outlets",    set(df[COL_OUTLET].astype(str)),   "outlets")
    _keep("categories", set(df[COL_CATEGORY].astype(str)), "categories")
    items = set(df[COL_ITEM].astype(str))
    _keep("include_items", items, "only-these products")
    # Missing excluded products are harmless (nothing to exclude) — no warning.
    tpl["exclude_items"] = [v for v in tpl.get("exclude_items", []) if v in items]
    return tpl, warnings


# ── Report building ──────────────────────────────────────────────────────────

def prefilter_items(
    df: pd.DataFrame,
    include_items: list[str] | None = None,
    exclude_keywords: list[str] | str | None = None,
) -> pd.DataFrame:
    """Apply 'only these products' and auto-exclude word rules to the raw data."""
    out = df
    if include_items:
        out = out[out[COL_ITEM].isin(include_items)]
    if exclude_keywords:
        hits = match_keywords(out[COL_ITEM].unique(), exclude_keywords)
        if hits:
            out = out[~out[COL_ITEM].isin(hits)]
    return out


def apply_visibility(df: pd.DataFrame, visible_cols: list[str]) -> pd.DataFrame:
    """Drop the metric columns the user has hidden."""
    out = df.copy()
    if "#SL" not in visible_cols and "#SL" in out.columns:
        out = out.drop(columns=["#SL"])
    if "Category" not in visible_cols and "Category" in out.columns:
        out = out.drop(columns=["Category"])
    if "Qty" not in visible_cols:
        out = out.drop(columns=[c for c in out.columns if str(c).endswith("Qty")])
    if "Net Sales £" not in visible_cols:
        out = out.drop(columns=[c for c in out.columns if "Net" in str(c) or "£" in str(c)])
    return out


_OUTLET_ICONS = ["🟣", "🔵", "🟠", "🟢", "🔴", "🟡"]


def build_reports(
    df: pd.DataFrame,
    report_type: str,
    start: date,
    end: date,
    *,
    outlets: list[str] | None,
    all_outlets: list[str],
    categories: list[str] | None = None,
    exclude_items: list[str] | None = None,
    include_items: list[str] | None = None,
    exclude_keywords: list[str] | str | None = None,
    visible_cols: list[str] | None = None,
    top_n: int = 10,
) -> dict[str, tuple[pd.DataFrame, str]]:
    """
    Build one report type: a Combined entry (except Weekly by Day) plus one
    entry per outlet. Returns {tab_label: (DataFrame, title)}.
    """
    fn = REPORT_FNS[report_type]
    if report_type == "top10":
        fn = functools.partial(fn, n=top_n)
    visible_cols = VISIBLE_COL_OPTIONS if visible_cols is None else visible_cols

    data = prefilter_items(df, include_items, exclude_keywords)
    common = dict(categories=categories or None, exclude_items=exclude_items or None)
    reports: dict[str, tuple[pd.DataFrame, str]] = {}

    if report_type != "weekly_by_day":
        df_c, title_c = fn(data, "Combined", start, end, outlets=outlets or None, **common)
        reports["📊 Combined"] = (apply_visibility(df_c, visible_cols), title_c)

    for i, outlet in enumerate(outlets or all_outlets):
        df_o, title_o = fn(data, outlet, start, end, outlets=[outlet], **common)
        icon = _OUTLET_ICONS[i % len(_OUTLET_ICONS)]
        reports[f"{icon} {outlet}"] = (apply_visibility(df_o, visible_cols), title_o)

    return reports


def run_template(
    tpl: dict, df: pd.DataFrame, start: date, end: date, all_outlets: list[str],
) -> tuple[list[dict[str, tuple[pd.DataFrame, str]]], list[str]]:
    """
    Run every report type in a template.
    Returns (list of report dicts — one per report type, warnings).
    """
    tpl, warnings = resolve_template(tpl, df)
    blocks = []
    for rtype in tpl["reports"]:
        blocks.append(build_reports(
            df, rtype, start, end,
            outlets=tpl["outlets"], all_outlets=all_outlets,
            categories=tpl["categories"],
            exclude_items=tpl["exclude_items"],
            include_items=tpl["include_items"],
            exclude_keywords=tpl["exclude_keywords"],
            visible_cols=tpl["visible_cols"],
            top_n=tpl["top_n"],
        ))
    return blocks, warnings
