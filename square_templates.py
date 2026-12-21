"""
square_templates.py
===================
Saved report templates for the Square page, plus the shared
"build the reports for one report type" logic used by both the manual
report buttons and template runs.

A template is a whole reporting routine: an ordered list of report *steps*,
each with its own report type and filters. Running a template gives one
Excel file with one sheet per step.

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
    COL_CATEGORY, COL_DATE, COL_ITEM, COL_OUTLET,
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

# Choices for "Add this report": Top 10 and Top 5 are separate entries.
# choice -> (report type, top_n)
STEP_CHOICES = {
    "top10":           ("top10", 10),
    "top5":            ("top10", 5),
    "worst5":          ("worst5", 10),
    "all_items":       ("all_items", 10),
    "category_totals": ("category_totals", 10),
    "weekly_by_day":   ("weekly_by_day", 10),
}
STEP_CHOICE_LABELS = {
    "top10": "🏆 Top 10", "top5": "🏆 Top 5",
    **{k: v for k, v in REPORT_LABELS.items() if k != "top10"},
}


def choice_for(report: str, top_n: int = 10) -> str:
    """('top10', 5) -> 'top5'; other reports map to themselves."""
    if report == "top10":
        return "top5" if top_n == 5 else "top10"
    return report


VISIBLE_COL_OPTIONS = ["#SL", "Category", "Qty", "Net Sales £"]
DEFAULT_KEYWORDS = "bag, annulé"

_STEP_LIST_KEYS = ("outlets", "categories", "exclude_items",
                   "include_items", "exclude_keywords", "visible_cols")
_STEP_ORDER = ["label", "report", "top_n", "outlets", "categories",
               "exclude_items", "include_items", "exclude_keywords", "visible_cols"]


# ── Naming ───────────────────────────────────────────────────────────────────

def report_name(report: str, top_n: int = 10) -> str:
    """'top10' + 5 -> 'Top 5'; 'weekly_by_day' -> 'Weekly by Day'."""
    if report == "top10":
        return f"Top {top_n}"
    return REPORT_LABELS[report].split(" ", 1)[1]


def default_step_label(step: dict, limit: int = 31) -> str:   # 31 = Excel sheet-name limit
    """'Top 5 – Food Wine Bar', 'All Items – Pastry', 'Worst 5 – All categories'."""
    cats = step.get("categories") or []
    what = ", ".join(cats) if cats else "All categories"
    label = f"{report_name(step['report'], step.get('top_n', 10))} – {what}"
    return label if len(label) <= limit else label[:limit - 1].rstrip(", ") + "…"


# ── Schema ───────────────────────────────────────────────────────────────────

def normalise_step(raw: dict) -> dict:
    """Validate one report step; unknown keys are dropped. Raises ValueError."""
    if not isinstance(raw, dict):
        raise ValueError("Each report in a template must be an object.")
    report = str(raw.get("report", "")).strip()
    if report not in REPORT_FNS:
        raise ValueError(f"Unknown report type: '{report}'.")

    step: dict = {"report": report}
    for key in _STEP_LIST_KEYS:
        val = raw.get(key) or []
        if isinstance(val, str):
            val = parse_keywords(val) if key == "exclude_keywords" else [val]
        if not isinstance(val, list):
            raise ValueError(f"'{key}' must be a list.")
        step[key] = [str(v) for v in val if str(v).strip()]

    try:
        top_n = int(raw.get("top_n", 10))
    except (TypeError, ValueError):
        top_n = 10
    step["top_n"] = top_n if top_n in (5, 10) else 10

    if "visible_cols" in raw:
        step["visible_cols"] = [c for c in step["visible_cols"] if c in VISIBLE_COL_OPTIONS]
    else:
        step["visible_cols"] = list(VISIBLE_COL_OPTIONS)

    step["label"] = str(raw.get("label", "")).strip() or default_step_label(step)
    return {k: step[k] for k in _STEP_ORDER}


def normalise_template(raw: dict) -> dict:
    """
    Validate one template: {name, reports: [step, ...]}.
    Also converts the v1 shape (reports = list of type names + shared filters).
    """
    if not isinstance(raw, dict):
        raise ValueError("Each template must be an object.")
    name = str(raw.get("name", "")).strip()
    if not name:
        raise ValueError("A template is missing its name.")

    reports = raw.get("reports") or []
    if not isinstance(reports, list):
        raise ValueError(f"Template '{name}': 'reports' must be a list.")

    steps: list[dict] = []
    for item in reports:
        if isinstance(item, str):               # v1: shared filters on the template
            shared = {k: v for k, v in raw.items() if k not in ("name", "reports")}
            item = {**shared, "report": item}
        try:
            steps.append(normalise_step(item))
        except ValueError as exc:
            raise ValueError(f"Template '{name}': {exc}") from exc

    if not steps:
        raise ValueError(f"Template '{name}' has no reports.")
    return {"name": name, "reports": steps}


def templates_from_json(data: bytes | str) -> list[dict]:
    """Parse a templates.json payload (v1 or v2). Raises ValueError on bad content."""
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
    payload = {"version": 2, "templates": [normalise_template(t) for t in templates]}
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


# ── Editing (each returns a NEW list; caller saves it) ───────────────────────

def _index(templates: list[dict], name: str) -> int:
    for i, t in enumerate(templates):
        if t["name"] == name:
            return i
    raise ValueError(f"No template called '{name}'.")


def _with_steps(templates: list[dict], name: str, steps: list[dict]) -> list[dict]:
    out = [dict(t) for t in templates]
    out[_index(out, name)] = {"name": name, "reports": steps}
    return out


def get_template(templates: list[dict], name: str) -> dict | None:
    return next((t for t in templates if t["name"] == name), None)


def add_step(templates: list[dict], name: str, step: dict) -> list[dict]:
    """Append a step to template `name`, creating the template if needed."""
    name = name.strip()
    if not name:
        raise ValueError("Give the template a name.")
    step = normalise_step(step)
    tpl = get_template(templates, name)
    if tpl is None:
        return [*templates, {"name": name, "reports": [step]}]
    return _with_steps(templates, name, [*tpl["reports"], step])


def replace_step(templates: list[dict], name: str, idx: int, step: dict) -> list[dict]:
    steps = list(get_template(templates, name)["reports"])
    steps[idx] = normalise_step(step)
    return _with_steps(templates, name, steps)


def move_step(templates: list[dict], name: str, idx: int, delta: int) -> list[dict]:
    steps = list(get_template(templates, name)["reports"])
    j = idx + delta
    if not 0 <= j < len(steps):
        return templates
    steps[idx], steps[j] = steps[j], steps[idx]
    return _with_steps(templates, name, steps)


def remove_step(templates: list[dict], name: str, idx: int) -> list[dict]:
    """Remove a step; a template left with no reports is deleted."""
    steps = list(get_template(templates, name)["reports"])
    del steps[idx]
    if not steps:
        return delete_template(templates, name)
    return _with_steps(templates, name, steps)


def delete_template(templates: list[dict], name: str) -> list[dict]:
    return [t for t in templates if t["name"] != name]


def import_templates(templates: list[dict], incoming: list[dict]) -> list[dict]:
    """Merge: incoming templates replace same-named ones, others are appended."""
    out = list(templates)
    for tpl in incoming:
        tpl = normalise_template(tpl)
        names = [t["name"] for t in out]
        if tpl["name"] in names:
            out[names.index(tpl["name"])] = tpl
        else:
            out.append(tpl)
    return out


# ── Resolving a step against the uploaded file ───────────────────────────────

def resolve_step(step: dict, df: pd.DataFrame) -> tuple[dict, list[str]]:
    """
    Drop outlets / categories / products the uploaded file doesn't contain,
    returning (cleaned_step, warnings). Raises ValueError if a filter that
    was set matches nothing at all (an empty list would mean "all").
    """
    step = dict(step)
    warnings: list[str] = []

    def _keep(key: str, available: set[str], what: str) -> None:
        wanted = step.get(key) or []
        kept   = [v for v in wanted if v in available]
        if wanted and not kept:
            raise ValueError(f"None of this report's {what} are in this file.")
        missing = [v for v in wanted if v not in available]
        if missing:
            warnings.append(f"{what.capitalize()} not in this file, skipped: {', '.join(missing)}")
        step[key] = kept

    _keep("outlets",    set(df[COL_OUTLET].astype(str)),   "outlets")
    _keep("categories", set(df[COL_CATEGORY].astype(str)), "categories")
    items = set(df[COL_ITEM].astype(str))
    _keep("include_items", items, "only-these products")
    # Missing excluded products are harmless (nothing to exclude) — no warning.
    step["exclude_items"] = [v for v in step.get("exclude_items", []) if v in items]
    return step, warnings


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


def diagnose_step(step: dict, df: pd.DataFrame, start: date, end: date) -> str:
    """
    Explain where the rows go: '1,204 rows in the dates → 610 after outlets
    → 0 after categories'. Used when a step produces no data.
    """
    return " → ".join(f"{n:,} rows {label}" for label, n in diagnose_counts(step, df, start, end))


def diagnose_counts(step: dict, df: pd.DataFrame, start: date, end: date) -> list[tuple[str, int]]:
    """[(stage label, rows left), ...] for each filter the step uses, in order."""
    d = df[(df[COL_DATE].dt.date >= start) & (df[COL_DATE].dt.date <= end)]
    stages = [("in the date range", len(d))]
    if step.get("outlets"):
        d = d[d[COL_OUTLET].isin(step["outlets"])]
        stages.append(("after outlets", len(d)))
    if step.get("categories"):
        d = d[d[COL_CATEGORY].isin(step["categories"])]
        stages.append(("after categories", len(d)))
    if step.get("include_items"):
        d = d[d[COL_ITEM].isin(step["include_items"])]
        stages.append(("after 'only these products'", len(d)))
    if step.get("exclude_items"):
        d = d[~d[COL_ITEM].isin(step["exclude_items"])]
        stages.append(("after excluded products", len(d)))
    if step.get("exclude_keywords"):
        hits = match_keywords(d[COL_ITEM].unique(), step["exclude_keywords"])
        d = d[~d[COL_ITEM].isin(hits)]
        stages.append(("after auto-exclude words", len(d)))
    return stages


def run_step(step: dict, df: pd.DataFrame, start: date, end: date,
             all_outlets: list[str]) -> dict:
    """
    Run one step. Never raises: returns
    {"label", "reports": {tab: (df, title)}, "warnings": [...], "error": str|None}.
    """
    result = {"label": step["label"], "reports": {}, "warnings": [], "error": None}
    try:
        clean, warns = resolve_step(step, df)
        result["warnings"] = warns
        result["reports"] = build_reports(
            df, clean["report"], start, end,
            outlets=clean["outlets"], all_outlets=all_outlets,
            categories=clean["categories"],
            exclude_items=clean["exclude_items"],
            include_items=clean["include_items"],
            exclude_keywords=clean["exclude_keywords"],
            visible_cols=clean["visible_cols"],
            top_n=clean["top_n"],
        )
        if not has_data(result):
            result["warnings"].append(
                "No data, so this report is left out of the Excel file. "
                + diagnose_step(clean, df, start, end) + "."
            )
    except Exception as exc:   # one bad step must not stop the others
        result["error"] = str(exc)
    return result


def run_template(tpl: dict, df: pd.DataFrame, start: date, end: date,
                 all_outlets: list[str]) -> list[dict]:
    """Run every step of a template, in order. One result dict per step."""
    return [run_step(step, df, start, end, all_outlets) for step in tpl["reports"]]


def has_data(result: dict) -> bool:
    return any(len(rdf) > 1 for rdf, _ in result["reports"].values())
