# 📊 St George Sales Report Manager

Sales reports for St George — **SumUp** (Kings Road + St Martin Excel exports) and **Square** (CSV export, any outlets) — with saved templates that build your whole routine into one Excel file.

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

After signing in, use the sidebar menu to switch between **📊 SumUp reports** and **🟪 Square reports**.
Each page has one settings card (files, dates, filters), a row of status chips, a report picker
(Top 10 · Top 5 · Worst 5 · All Items · Category Totals, plus Weekly by Day on Square) and a result
card with **Download Excel**.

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

Pick **Top 10** or **Top 5** in the report picker to choose how many best sellers to show.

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
2. Click **➕ Add report**. A pop-up opens with the report type (Top 10, Top 5, Worst 5, All Items,
   Category Totals, Weekly by Day), a sheet name, outlets, categories, excluded / *only these* products,
   auto-exclude words and columns. It starts from the page filters.
3. The pop-up shows a live check — "✅ 312 sales rows match" or where the rows drop to zero — so an
   empty report is caught before you save. Click **💾 Save report**.
4. Repeat **➕ Add report** for every report in the routine.

**Run it (every time):** upload the CSV, set the dates, pick the template and click **▶ Run → Excel**.
Each report gets its own tab, and the download has one sheet per report. Dates are never saved.

**Edit:** ✏️ opens the same pop-up for that report · ↑ / ↓ reorder · 🗑 removes.
The **⋯** menu next to Run has Download / Import templates.json and Delete template.

**Quick report:** for a one-off, set outlets / categories (and **More filters**) on the page and pick a
report under **⚡ Quick report**.

**Auto-exclude words** (default `bag, annulé`) remove any product whose name contains the word as a
whole word, ignoring case and accents. `bag` removes *Paper Bag* and *Bags* but keeps *Baguette*.

**Keeping templates on a hosted server:** templates are written to `templates.json`. Hosts like
Railway wipe the disk on every redeploy, so either:
- use **⋯ → Download templates.json** and commit the file to this repo, or
- attach a persistent volume and set the env var `SQ_TEMPLATES_PATH` to a file on it
  (e.g. `/data/templates.json`).

---

## 📁 File Structure

```
├── app.py                    ← entry point (streamlit run app.py): sign-in + sidebar menu
├── views/
│   ├── sumup.py              ← SumUp reports page
│   └── square.py             ← Square reports page (quick reports + templates)
├── ui.py                     ← shared look: styles, header, chips, report tables
├── .streamlit/config.toml    ← light theme (indigo accent)
├── auth.py                   ← sign-in, session expiry, sign out
├── data_loader.py / report_engine.py / excel_exporter.py              ← SumUp logic
├── square_loader.py / square_report_engine.py / square_excel_exporter.py ← Square logic
├── square_templates.py       ← templates: storage, editing, running
├── templates.json            ← saved Square templates
├── requirements.txt
└── README.md
```

