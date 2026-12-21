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

A template saves a report setup so you don't rebuild it every time.

**Save one:** set the outlets, categories, excluded / *only these* products, auto-exclude words,
visible columns and Top 10/5 on the Square page. Then, in **📁 Templates**, type a name, pick one or
more report types (e.g. Top + Worst 5) and click **Save template**. Dates are not saved.

**Run them:** upload the Square CSV, pick the dates, choose the templates and click **Run**.
You get **one Excel file with one sheet per template**. When a template has several report types,
they stack on that sheet.

**Load into page** fills the settings with a template so you can tweak it, then save it again with *Overwrite* ticked.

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

