#!/usr/bin/env python3
"""
NRSE Power Purchase Billing Software (PSPCL)
=============================================
Tracks Solar & Non-Solar power purchase billing from generators for PSPCL.

Replaces the manual workflow of one Excel file per plant + one big compiled
"Monthwise Generation" sheet with a single database-backed application:

  * Project master   - all generators (installed/contracted MW, voltage,
                       grid/substation, tariff, Solar/Non-Solar category)
  * Monthly billing  - Export / Import units per month; Net units, Current
                       amount, Prior-period adjustment and Total are
                       calculated automatically (same formulas as the Excel)
  * Dashboard        - month & FY totals, category/voltage break-ups,
                       charts, zero-generation & pending-entry alerts
  * Excel import     - load an existing "Monthwise Generation" .xlsx sheet
  * Excel export     - download a monthwise sheet in the SAME layout as the
                       office Excel (kWh + MU + LU sheets, H1/H2/Cumulative)

Run:  python3 app.py            (then open http://127.0.0.1:5000)
Data is stored in a local SQLite file (billing.db) - no server setup needed.
"""
import json
import os
import sqlite3
from datetime import datetime

from flask import Flask, g, jsonify, render_template, request, send_file

BASE = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE, "billing.db")
SEED_PATH = os.path.join(BASE, "seed_data.json")

app = Flask(__name__)

# ----------------------------------------------------------------------------
# Constants - categories exactly as in the office Excel sheet
# ----------------------------------------------------------------------------
SECTIONS = {
    "A": "Solar (Intrastate/Within Punjab)",
    "B": "Non-Solar (Intrastate/Within Punjab)",
    "C": "2% Energy Injection by OA Consumers in lieu of Transmission & Wheeling Charges",
    "D": "Solar (Interstate/Outside Punjab)",
    "E": "Non Solar (Interstate/Outside Punjab)",
    "F": "Bundled NVVNL Coal",
}
FY_START_YEAR = 2026  # FY 2026-27 : Apr 2026 - Mar 2027


def fy_months(fy_start=FY_START_YEAR):
    """Return list of YYYY-MM strings for Apr..Mar of the financial year."""
    out = []
    for i in range(12):
        m = 4 + i
        y = fy_start
        if m > 12:
            m -= 12
            y += 1
        out.append(f"{y}-{m:02d}")
    return out


def month_label(ym):
    return datetime.strptime(ym, "%Y-%m").strftime("%b-%y")


# ----------------------------------------------------------------------------
# Database helpers
# ----------------------------------------------------------------------------
def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


@app.teardown_appcontext
def close_db(exc=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = sqlite3.connect(DB_PATH)
    db.executescript(
        """
        CREATE TABLE IF NOT EXISTS projects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sr INTEGER,
            name TEXT NOT NULL,
            inst_cap REAL,
            contracted_cap REAL,
            voltage REAL,
            grid TEXT DEFAULT '',
            tariff REAL,
            section TEXT DEFAULT 'A',
            sub_category TEXT,
            active INTEGER DEFAULT 1
        );
        CREATE TABLE IF NOT EXISTS billing (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
            month TEXT NOT NULL,               -- YYYY-MM
            export REAL DEFAULT 0,             -- kWh injected to grid
            import REAL DEFAULT 0,             -- kWh drawn from grid
            prior REAL DEFAULT 0,              -- prior-period amount (Rs.)
            adjustment REAL DEFAULT 0,         -- manual tweak (Rs.)
            UNIQUE(project_id, month)
        );
        """
    )
    db.commit()
    db.close()


def calc(entry, tariff):
    """Same arithmetic as the Excel sheet:
       Net = Export - Import
       Current Amount = ROUND(Net * Tariff, 0) + Adjustment
       Total Amount = Current + Prior Period
    """
    tariff = tariff or 0
    net = (entry["export"] or 0) - (entry["import"] or 0)
    current = round(net * tariff) + (entry.get("adjustment") or 0)
    total = current + (entry.get("prior") or 0)
    return net, current, total


def load_seed():
    """Populate DB from seed_data.json (extracted from the office Excel)."""
    if not os.path.exists(SEED_PATH):
        return 0, 0
    with open(SEED_PATH) as f:
        seed = json.load(f)
    db = sqlite3.connect(DB_PATH)
    db.execute("DELETE FROM billing")
    db.execute("DELETE FROM projects")
    db.execute("DELETE FROM sqlite_sequence WHERE name IN ('projects','billing')")
    id_map = {}
    for p in seed["projects"]:
        cur = db.execute(
            "INSERT INTO projects (sr,name,inst_cap,contracted_cap,voltage,grid,tariff,section,sub_category)"
            " VALUES (?,?,?,?,?,?,?,?,?)",
            (p["sr"], p["name"], p.get("inst_cap"), p.get("contracted_cap"),
             p.get("voltage"), p.get("grid", ""), p.get("tariff"),
             p.get("section", "A"), p.get("sub_category")),
        )
        id_map[p.get("key", p["sr"])] = cur.lastrowid
    n = 0
    for b in seed["billing"]:
        pid = id_map.get(b.get("project_key") or b.get("project_sr"))
        if not pid:
            continue
        db.execute(
            "INSERT OR REPLACE INTO billing (project_id,month,export,import,prior,adjustment)"
            " VALUES (?,?,?,?,?,?)",
            (pid, b["month"], b.get("export", 0), b.get("import", 0),
             b.get("prior", 0), b.get("adjustment", 0)),
        )
        n += 1
    db.commit()
    db.close()
    return len(seed["projects"]), n


def ensure_seeded():
    db = sqlite3.connect(DB_PATH)
    try:
        count = db.execute("SELECT COUNT(*) FROM projects").fetchone()[0]
    except sqlite3.Error:
        count = 0
    db.close()
    if count == 0:
        load_seed()


# ----------------------------------------------------------------------------
# Pages
# ----------------------------------------------------------------------------
@app.route("/")
def index():
    return render_template("index.html", months=fy_months(), sections=SECTIONS)


# ----------------------------------------------------------------------------
# Projects API
# ----------------------------------------------------------------------------
@app.route("/api/projects")
def api_projects():
    db = get_db()
    rows = db.execute(
        "SELECT * FROM projects WHERE active=1 ORDER BY section, sr, name"
    ).fetchall()
    return jsonify([dict(r) for r in rows])


@app.route("/api/projects", methods=["POST"])
def api_create_project():
    d = request.get_json(force=True)
    db = get_db()
    cur = db.execute(
        "INSERT INTO projects (sr,name,inst_cap,contracted_cap,voltage,grid,tariff,section,sub_category)"
        " VALUES (?,?,?,?,?,?,?,?,?)",
        (d.get("sr"), d.get("name", "").strip(), d.get("inst_cap"), d.get("contracted_cap"),
         d.get("voltage"), d.get("grid", ""), d.get("tariff"), d.get("section", "A"),
         d.get("sub_category")),
    )
    db.commit()
    return jsonify({"id": cur.lastrowid}), 201


@app.route("/api/projects/<int:pid>", methods=["PUT"])
def api_update_project(pid):
    d = request.get_json(force=True)
    db = get_db()
    db.execute(
        "UPDATE projects SET sr=?,name=?,inst_cap=?,contracted_cap=?,voltage=?,grid=?,tariff=?,section=?,sub_category=?"
        " WHERE id=?",
        (d.get("sr"), d.get("name", "").strip(), d.get("inst_cap"), d.get("contracted_cap"),
         d.get("voltage"), d.get("grid", ""), d.get("tariff"), d.get("section", "A"),
         d.get("sub_category"), pid),
    )
    db.commit()
    return jsonify({"ok": True})


@app.route("/api/projects/<int:pid>", methods=["DELETE"])
def api_delete_project(pid):
    db = get_db()
    db.execute("UPDATE projects SET active=0 WHERE id=?", (pid,))
    db.commit()
    return jsonify({"ok": True})


# ----------------------------------------------------------------------------
# Billing API
# ----------------------------------------------------------------------------
@app.route("/api/billing")
def api_billing():
    month = request.args.get("month")
    db = get_db()
    projects = db.execute(
        "SELECT * FROM projects WHERE active=1 ORDER BY section, sr, name"
    ).fetchall()
    entries = {}
    if month:
        for r in db.execute("SELECT * FROM billing WHERE month=?", (month,)):
            entries[r["project_id"]] = dict(r)
    out = []
    for p in projects:
        p = dict(p)
        e = entries.get(p["id"], {"export": 0, "import": 0, "prior": 0, "adjustment": 0})
        net, current, total = calc(e, p["tariff"])
        out.append({**p, "export": e["export"], "import": e["import"],
                    "prior": e["prior"], "adjustment": e["adjustment"],
                    "net": net, "current": current, "total": total,
                    "has_entry": p["id"] in entries})
    return jsonify(out)


@app.route("/api/billing", methods=["PUT"])
def api_save_billing():
    d = request.get_json(force=True)
    month = d["month"]
    db = get_db()
    for e in d["entries"]:
        db.execute(
            "INSERT INTO billing (project_id,month,export,import,prior,adjustment)"
            " VALUES (?,?,?,?,?,?)"
            " ON CONFLICT(project_id,month) DO UPDATE SET export=excluded.export,"
            " import=excluded.import, prior=excluded.prior, adjustment=excluded.adjustment",
            (e["project_id"], month, e.get("export", 0) or 0, e.get("import", 0) or 0,
             e.get("prior", 0) or 0, e.get("adjustment", 0) or 0),
        )
    db.commit()
    return jsonify({"ok": True, "saved": len(d["entries"])})


# ----------------------------------------------------------------------------
# Summary / Dashboard API
# ----------------------------------------------------------------------------
def summarize(month=None, fy_start=FY_START_YEAR):
    db = get_db()
    months = fy_months(fy_start)
    if month:
        months = [month]
    rows = db.execute(
        "SELECT p.*, b.export, b.import, b.prior, b.adjustment, b.month"
        " FROM projects p LEFT JOIN billing b ON b.project_id=p.id AND b.month IN (%s)"
        " WHERE p.active=1" % ",".join("?" * len(months)),
        months,
    ).fetchall()
    agg = {"export": 0, "import": 0, "net": 0, "current": 0, "prior": 0, "total": 0}
    by_section, by_voltage, by_sub = {}, {}, {}
    zero_gen, entered = [], set()
    for r in rows:
        if r["month"] is None:
            continue
        entered.add(r["id"])
        e = {"export": r["export"] or 0, "import": r["import"] or 0,
             "prior": r["prior"] or 0, "adjustment": r["adjustment"] or 0}
        net, current, total = calc(e, r["tariff"])
        for k, v in (("export", e["export"]), ("import", e["import"]), ("net", net),
                     ("current", current), ("prior", e["prior"]), ("total", total)):
            agg[k] += v
        s = by_section.setdefault(r["section"], {"export": 0, "net": 0, "total": 0, "count": 0})
        s["export"] += e["export"]; s["net"] += net; s["total"] += total; s["count"] += 1
        v = by_voltage.setdefault(str(int(r["voltage"])) if r["voltage"] else "?", {"net": 0, "total": 0, "count": 0})
        v["net"] += net; v["total"] += total; v["count"] += 1
        if r["section"] == "B" and r["sub_category"]:
            sc = by_sub.setdefault(r["sub_category"], {"net": 0, "total": 0, "count": 0})
            sc["net"] += net; sc["total"] += total; sc["count"] += 1
        if e["export"] == 0 and e["import"] == 0:
            zero_gen.append({"id": r["id"], "name": r["name"], "section": r["section"],
                             "contracted_cap": r["contracted_cap"]})
    all_projects = db.execute("SELECT id,name,section FROM projects WHERE active=1").fetchall()
    pending = [{"id": p["id"], "name": p["name"], "section": p["section"]}
               for p in all_projects if p["id"] not in entered]
    # month-wise trend for the full FY
    trend = []
    for m in fy_months(fy_start):
        t = db.execute(
            "SELECT COALESCE(SUM(b.export),0), COALESCE(SUM(b.import),0),"
            " COALESCE(SUM(b.prior),0), COALESCE(SUM(b.adjustment),0)"
            " FROM billing b WHERE b.month=?", (m,)).fetchone()
        # current amount needs tariff per project, so compute in python
        trows = db.execute(
            "SELECT b.export,b.import,b.prior,b.adjustment,p.tariff FROM billing b"
            " JOIN projects p ON p.id=b.project_id WHERE b.month=?", (m,)).fetchall()
        cur = sum(calc(dict(r), r["tariff"])[1] for r in trows)
        trend.append({"month": m, "export": t[0], "import": t[1],
                      "net": t[0] - t[1], "current": cur, "prior": t[2],
                      "total": cur + t[2]})
    totals = db.execute(
        "SELECT COUNT(*), COALESCE(SUM(contracted_cap),0), COALESCE(SUM(inst_cap),0)"
        " FROM projects WHERE active=1").fetchone()
    return {
        "month": month, "totals": agg, "by_section": by_section,
        "by_voltage": by_voltage, "by_sub": by_sub, "zero_gen": zero_gen,
        "pending": pending, "trend": trend,
        "project_count": totals[0], "contracted_mw": totals[1], "installed_mw": totals[2],
    }


@app.route("/api/summary")
def api_summary():
    return jsonify(summarize(month=request.args.get("month")))


# ----------------------------------------------------------------------------
# Excel import - parse the office "Monthwise Generation" sheet format
# ----------------------------------------------------------------------------
@app.route("/api/import-excel", methods=["POST"])
def api_import_excel():
    from openpyxl import load_workbook
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "No file uploaded"}), 400
    wb = load_workbook(f, data_only=True)
    ws = wb[wb.sheetnames[0]]
    # month columns: header row 1 holds dates, each block is 6 cols wide
    month_cols = []
    for c in range(8, ws.max_column + 1):
        v = ws.cell(1, c).value
        if hasattr(v, "strftime"):
            month_cols.append((c, v.strftime("%Y-%m")))
    if not month_cols:
        return jsonify({"error": "Could not find month columns in row 1. "
                                 "Is this the Monthwise Generation sheet?"}), 400
    db = get_db()
    # full-sheet import replaces all existing data
    db.execute("DELETE FROM billing")
    db.execute("DELETE FROM projects")
    section, subcat = None, None
    n_projects = n_entries = 0

    def is_total(name):
        return "total" in (name or "").lower()

    for r in range(3, ws.max_row + 1):
        a = ws.cell(r, 1).value
        b = ws.cell(r, 2).value
        a_s = str(a).strip() if a is not None else ""
        name = str(b).strip() if b else ""
        if a_s in SECTIONS:
            section, subcat = a_s, None
            continue
        if a_s in ("I", "J"):  # Other Charges / Abstract - not projects
            section = None
            continue
        if section is None or not name or is_total(name):
            continue
        if a_s.isalpha() and len(a_s) == 1:
            subcat = name
            continue
        if a_s.isdigit():
            sr = int(a_s)
        elif a is None:
            sr = None  # e.g. Bundled NVVNL (Coal component)
        else:
            continue
        def num(v):
            return float(v) if isinstance(v, (int, float)) else None
        cur = db.execute(
            "INSERT INTO projects (sr,name,inst_cap,contracted_cap,voltage,grid,tariff,section,sub_category)"
            " VALUES (?,?,?,?,?,?,?,?,?)",
            (sr, name, num(ws.cell(r, 3).value), num(ws.cell(r, 4).value),
             num(ws.cell(r, 5).value), str(ws.cell(r, 6).value or ""), num(ws.cell(r, 7).value),
             section or "A", subcat),
        )
        pid = cur.lastrowid
        n_projects += 1
        tariff = num(ws.cell(r, 7).value) or 0
        for col, m in month_cols:
            exp, imp = num(ws.cell(r, col).value), num(ws.cell(r, col + 1).value)
            prior, cur_amt = num(ws.cell(r, col + 4).value), num(ws.cell(r, col + 3).value)
            if exp is None and imp is None and prior is None:
                continue
            exp, imp, prior = exp or 0, imp or 0, prior or 0
            adj = round(cur_amt - round((exp - imp) * tariff)) if cur_amt is not None else 0
            db.execute(
                "INSERT OR REPLACE INTO billing (project_id,month,export,import,prior,adjustment)"
                " VALUES (?,?,?,?,?,?)", (pid, m, exp, imp, prior, adj))
            n_entries += 1
    db.commit()
    return jsonify({"ok": True, "projects": n_projects, "entries": n_entries,
                    "months": [m for _, m in month_cols]})


# ----------------------------------------------------------------------------
# Excel export - recreate the office monthwise sheet (kWh + MU + LU)
# ----------------------------------------------------------------------------
@app.route("/api/export-excel")
def api_export_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    fy_start = int(request.args.get("fy", FY_START_YEAR))
    months = fy_months(fy_start)
    db = get_db()
    projects = db.execute(
        "SELECT * FROM projects WHERE active=1 ORDER BY section, sr, name").fetchall()
    entries = {}
    for r in db.execute("SELECT * FROM billing WHERE month IN (%s)" % ",".join("?" * 12), months):
        entries[(r["project_id"], r["month"])] = dict(r)

    wb = Workbook()
    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    hdr_font = Font(bold=True, color="FFFFFF", size=10)
    sec_fill = PatternFill("solid", fgColor="D9E2F3")
    tot_font = Font(bold=True)
    thin = Border(*[Side(style="thin", color="BFBFBF")] * 4)

    def build_sheet(ws, title, divisor, is_main):
        ws.title = title
        headers = ["Sr.No", "Name of Project", "Inst.Cap. (MW)", "Contracted Capacity (MW)",
                   "Evacuation Voltage Levels", "Grid Attached", "Tariff Rate (Rs./KWH)"]
        ws.append(headers)
        for i, m in enumerate(months):
            ws.cell(1, 8 + i * 6, month_label(m))
        ws.cell(1, 8 + 72, "FY H1 Apr-Sep")
        ws.cell(1, 8 + 78, "FY H2 Oct-Mar")
        ws.cell(1, 8 + 84, "Cumulative FY")
        sub = ["", "Source", "", "", "", "", ""]
        # month blocks of 6 columns each
        blocks = [(m, m) for m in months]
        for m, _ in blocks:
            sub += ["Export Units", "Import Units", "Net Units",
                    "Current Month Amount (Rs.)", "Prior Period Amount (Rs.)", "Total Amount (Rs.)"]
        sub += ["Export Units", "Import Units", "Net Units", "Current Amount (Rs.)",
                "Prior Period Amount (Rs.)", "Total Amount (Rs.)"] * 3  # H1, H2, Cumulative
        ws.append(sub)
        for c in range(1, 8 + 6 * 15):
            cell = ws.cell(1, c)
            cell.fill, cell.font = hdr_fill, hdr_font
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
            ws.cell(2, c).font = Font(bold=True, size=9)
        ws.column_dimensions["B"].width = 55
        for c in range(3, 8):
            ws.column_dimensions[get_column_letter(c)].width = 13
        for c in range(8, 8 + 6 * 15):
            ws.column_dimensions[get_column_letter(c)].width = 15
        ws.freeze_panes = "C3"

        row = 3
        section_rows = {}
        cur_section = None
        first_row_of_section = {}
        for p in projects:
            if p["section"] != cur_section:
                cur_section = p["section"]
                ws.cell(row, 1, cur_section)
                ws.cell(row, 2, SECTIONS.get(cur_section, cur_section))
                for c in range(1, 8 + 6 * 15):
                    ws.cell(row, c).fill = sec_fill
                    ws.cell(row, c).font = Font(bold=True)
                first_row_of_section[cur_section] = row + 1
                row += 1
            e_by_month = []
            for m in months:
                e = entries.get((p["id"], m), {"export": 0, "import": 0, "prior": 0, "adjustment": 0})
                e_by_month.append(e)
            vals = [p["sr"], p["name"], p["inst_cap"], p["contracted_cap"],
                    p["voltage"], p["grid"], p["tariff"]]
            for e in e_by_month:
                vals += [e["export"], e["import"], None, None, e["prior"], None]
            vals += [None] * 18  # H1/H2/Cum placeholders
            ws.append(vals)
            # formulas for Net / Current / Total per month block
            for i in range(12):
                base = 8 + i * 6
                L = get_column_letter
                ws.cell(row, base + 2, f"={L(base)}{row}-{L(base+1)}{row}")
                ws.cell(row, base + 3,
                        f"=ROUND({L(base+2)}{row}*$G{row},0)+{e_by_month[i].get('adjustment') or 0}")
                ws.cell(row, base + 5, f"={L(base+3)}{row}+{L(base+4)}{row}")
            # H1 (Apr-Sep), H2 (Oct-Mar), Cumulative blocks
            for blk, idxs in ((0, range(0, 6)), (1, range(6, 12)), (2, range(12))):
                base = 8 + 72 + blk * 6
                for j in range(6):
                    parts = "+".join(f"{get_column_letter(8 + i * 6 + j)}{row}" for i in idxs)
                    ws.cell(row, base + j, f"={parts}")
            row += 1
            section_rows.setdefault(cur_section, []).append(row - 1)
        # section total rows
        for sec, rows_ in section_rows.items():
            ws.cell(row, 2, f"Total {SECTIONS.get(sec, sec)}")
            for c in range(1, 8 + 6 * 15):
                ws.cell(row, c).font = tot_font
            for c in range(3, 8 + 6 * 15):
                L = get_column_letter(c)
                ws.cell(row, c, f"=SUM({L}{rows_[0]}:{L}{rows_[-1]})")
            row += 1
        # grand total
        ws.cell(row, 2, "TOTAL NRSE POWER PURCHASE")
        for c in range(1, 8 + 6 * 15):
            ws.cell(row, c).font = Font(bold=True, size=11)
        for c in range(3, 8 + 6 * 15):
            L = get_column_letter(c)
            refs = "+".join(L + str(section_rows[s][-1]) for s in section_rows)
            ws.cell(row, c, f"={refs}")
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        return ws

    ws1 = wb.active
    build_sheet(ws1, f"FY {fy_start}-{str(fy_start+1)[-2:]}", 1, True)
    # MU and LU sheets mirror the main sheet scaled down (like the office file)
    for title, div in ((f"FY {fy_start}-{str(fy_start+1)[-2:]} (MU)", 100000),
                       (f"FY {fy_start}-{str(fy_start+1)[-2:]} (LU)", 10000000)):
        ws = wb.create_sheet(title)
        # copy structure by referencing main sheet cells
        src = ws1
        for r in range(1, src.max_row + 1):
            for c in range(1, src.max_column + 1):
                v = src.cell(r, c).value
                if v is None:
                    continue
                if isinstance(v, str) and v.startswith("="):
                    ws.cell(r, c, f"='{ws1.title}'!{get_column_letter(c)}{r}/{div}")
                elif c >= 8 and isinstance(v, (int, float)):
                    ws.cell(r, c, v / div)
                else:
                    ws.cell(r, c, v)
        ws.column_dimensions["B"].width = 55
        for c in range(3, 8 + 6 * 15):
            ws.column_dimensions[get_column_letter(c)].width = 15
        ws.freeze_panes = "C3"

    path = os.path.join(BASE, f"NRSE_Monthwise_{fy_start}-{str(fy_start+1)[-2:]}.xlsx")
    wb.save(path)
    return send_file(path, as_attachment=True, download_name=os.path.basename(path))


@app.route("/api/reset-seed", methods=["POST"])
def api_reset_seed():
    np_, nb = load_seed()
    return jsonify({"ok": True, "projects": np_, "entries": nb})


if __name__ == "__main__":
    init_db()
    ensure_seeded()
    app.run(host="0.0.0.0", port=5000, debug=False)
