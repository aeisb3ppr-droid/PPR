# NRSE Power Purchase Billing Software (PSPCL)

Billing software for Solar & Non-Solar power purchase from generators —
replaces the current workflow of **one Excel file per plant (180+ files)**
plus one big compiled **"Monthwise Generation" sheet**.

## What it does

| Your Excel workflow | This software |
|---|---|
| One file per plant, tariff/capacity repeated everywhere | **Project Master** — each of the 177 generators entered once (installed/contracted MW, voltage, grid/substation, tariff, Solar/Non-Solar category) |
| Copy-paste monthly data into the compiled sheet | **Monthly Billing grid** — type only Export, Import, Prior-period amount & Adjustment; Net Units, Current Amount and Total calculate automatically with the *same formulas* as your sheet: `Net = Export − Import`, `Current = ROUND(Net × Tariff, 0)`, `Total = Current + Prior` |
| Manual SUM totals across 98 columns, easy to break | Automatic totals by **category** (A Solar Intrastate, B Non-Solar Intrastate incl. Bagasse/Biomass/Biogas/Waste/Hydel, C 2% OA Injection, D Solar Interstate, E Non-Solar Interstate, F Bundled NVVNL), by **voltage level** (11/33/66/132 kV) and grand total |
| No checks — missing plants go unnoticed | **Dashboard alerts** — pending entries (no data for the month) and zero-generation plants flagged automatically |
| MU / LU sheets maintained by hand | **One-click Excel export** recreates your exact monthwise sheet — 3 sheets (kWh, MU, LU), section totals, H1/H2/Cumulative blocks, with live formulas |
| Re-typing every year | **Excel import** — upload last year's sheet and all projects + monthly data load in seconds |

## How to run (office PC)

```bash
pip install -r requirements.txt
python3 app.py
```

Then open **http://127.0.0.1:5000** in the browser. No internet needed —
everything (including the Excel import/export) runs on your own PC.
Data is stored in `billing.db` (SQLite) next to `app.py`; back it up like any file.

> On Windows use `py app.py` if `python3` is not available.

## Monthly routine

1. Open **Monthly Billing**, pick the month.
2. For each plant enter **Export (kWh)** and **Import (kWh)** as per the meter/JMR data; add **Prior-period amount** only when there is a reversal/adjustment (negative allowed, as in your sheet).
3. Click **💾 Save month**. Totals, dashboard and charts update instantly.
4. At month-end, go to **Import / Export → Download** to get the monthwise Excel sheet (kWh + MU + LU) for submission/records.

## Data already loaded

The software comes pre-loaded with your attached sheet:
**177 projects, 1,217 monthly entries (Apr–Oct 2026)** — totals verified
against your Excel (e.g. Apr-26 Solar Intrastate ₹87.46 Cr ✓).
Use **Import / Export → Restore original data** anytime to reload it,
or upload a newer sheet to replace it.

## Files

- `app.py` — backend (Flask + SQLite), all calculations & Excel import/export
- `templates/index.html` — the whole user interface (single file, works offline)
- `seed_data.json` — your extracted project/billing data (first-run load)
- `billing.db` — your live database (auto-created, back this up)

## Notes & future scope

- Tariff is stored per project; the "Wtd. Avg." bundled NVVNL line keeps its
  manually-entered amount via the **Adjustment** column (as in your sheet).
- Suggested next steps if you want more: user login with roles (entry vs. approval),
  bill-print per generator, payment tracking, and automatic alerts for
  tariff revisions / PPA expiry.
