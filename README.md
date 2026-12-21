# 📊 St George Sales Report Manager

Generate professional **Top 10 Sales Reports** for Kings Road and St Martin outlets with one click.

---

## ✅ Requirements

- Python 3.9 or later
- The following packages (see `requirements.txt`):

| Package | Purpose |
|---|---|
| `streamlit` | Web UI |
| `pandas` | Data processing |
| `openpyxl` | Excel formatting |

---

## 🚀 Quick Start

### 1 — Install dependencies

Open a terminal in this folder and run:

```powershell
pip install -r requirements.txt
```

### 2 — (Optional) Generate sample test data

```powershell
python create_sample_data.py
```

This creates `sample_kings_road.xlsx` and `sample_st_martin.xlsx` for testing.

### 3 — Launch the app

```powershell
streamlit run app.py
```

The app opens automatically at **http://localhost:8501**.

---

## 📥 Input File Format

Both outlet files must be Excel (`.xlsx` / `.xls`) with at least these columns:

| Column | Notes |
|---|---|
| `Date` | Any recognisable date format |
| `Item Name` | Product / menu item name |
| `Qty` | Units sold (numeric) |

Extra columns are ignored. Column names are matched case-insensitively.

---

## 📤 Output

A single `.xlsx` file with three sheets:

| Sheet | Content |
|---|---|
| **Combined** | Top 10 Best Seller St George (both outlets merged) |
| **Kings Road** | Top 10 Kings Road only |
| **St Martin** | Top 10 St Martin only |

Use the **Top 10 / Top 5** switch above the report buttons to choose how many best sellers to show.

Each sheet has:
- Merged, colour-coded title row
- Bold, coloured header row
- Bordered data cells with auto-fitted widths
- Bold grand-total summary row

---

## 📁 Templates (Square page)

A template is your whole reporting routine: a list of reports, **each with its own filters**.
Running it gives **one Excel file with one sheet per report**.

**Build one (once):**
1. Upload a Square CSV. In **📁 Templates**, choose **➕ New template…** and type a name (e.g. *Weekly routine*).
2. Set the filters on the page for the first report: outlets, categories, excluded / *only these*
   products, auto-exclude words, visible columns and Top 10/5.
3. Under **➕ Add this report**, pick the report type (and optionally a sheet name), then click **Add**.
4. Change the filters for the next report and click **Add** again. Repeat for every report.

**Run it (every time):** upload the CSV, pick the dates, select the template and click **▶ Run**.
Each report has its own tab, and the download has one sheet per report. Dates are never saved.

**Edit a report:** 📥 loads its filters into the page → change them → 💾 saves them back
(keeps its name and type). ↑ / ↓ reorder, 🗑 removes.

**Auto-exclude words** (default `bag, annulé`) remove any product whose name contains the word as a
whole word, ignoring case and accents. `bag` removes *Paper Bag* and *Bags* but keeps *Baguette*.

**Keeping templates on a hosted server:** templates are written to `templates.json`. Hosts like
Railway wipe the disk on every redeploy, so either:
- click **Download templates.json** and commit the file to this repo, or
- attach a persistent volume and set the env var `SQ_TEMPLATES_PATH` to a file on it
  (e.g. `/data/templates.json`).

**Upload templates.json** + **Import** merges templates back in (same name = replaced).

---

## 📁 File Structure

```
weekly sales reports genarator manager/
│
├── app.py                  ← Streamlit UI (run this)
├── data_loader.py          ← File I/O & date filtering
├── report_engine.py        ← Aggregation & ranking logic
├── excel_exporter.py       ← Excel formatting (openpyxl)
├── create_sample_data.py   ← Test data generator
├── requirements.txt        ← Python dependencies
└── README.md               ← This file
```

