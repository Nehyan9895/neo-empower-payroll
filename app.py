import os
import io
import calendar
from functools import wraps
from datetime import date, datetime

from flask import (Flask, request, jsonify, render_template,
                   send_file, session, redirect, url_for)
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from database import get_db, init_db

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-secret-change-me")

# Credentials — set via environment variables on Railway
APP_USERNAME = os.environ.get("APP_USERNAME", "admin")
APP_PASSWORD = os.environ.get("APP_PASSWORD", "payroll123")


# ── Auth ──────────────────────────────────────────────────────────────────

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login_page"))
        return f(*args, **kwargs)
    return decorated


@app.route("/login", methods=["GET"])
def login_page():
    if session.get("logged_in"):
        return redirect("/")
    return render_template("login.html")


@app.route("/login", methods=["POST"])
def do_login():
    data = request.json or {}
    if data.get("username") == APP_USERNAME and data.get("password") == APP_PASSWORD:
        session["logged_in"] = True
        return jsonify({"ok": True})
    return jsonify({"ok": False, "error": "Invalid credentials"}), 401


@app.route("/logout")
def logout():
    session.clear()
    return redirect("/login")


# ── helpers ──────────────────────────────────────────────────────────────────

def calc_monthly(emp_id, year, month):
    conn = get_db()
    emp = conn.execute("SELECT * FROM employees WHERE id=?", (emp_id,)).fetchone()

    rows = conn.execute(
        "SELECT status, ot_hours FROM attendance WHERE emp_id=? AND strftime('%Y-%m', date)=?",
        (emp_id, f"{year:04d}-{month:02d}")
    ).fetchall()

    basic = sum(
        emp["wage_per_day"] * (1.0 if r["status"] == "F" else 0.5 if r["status"] == "H" else 0.0)
        for r in rows
    )
    ot = sum(r["ot_hours"] * emp["ot_rate"] for r in rows)
    total = basic + ot

    adv = conn.execute(
        "SELECT COALESCE(SUM(amount),0) as s FROM advances WHERE emp_id=? AND strftime('%Y-%m', date)=?",
        (emp_id, f"{year:04d}-{month:02d}")
    ).fetchone()["s"]

    ob = conn.execute(
        "SELECT amount FROM opening_balances WHERE emp_id=? AND year=? AND month=?",
        (emp_id, year, month)
    ).fetchone()
    opening = ob["amount"] if ob else 0.0

    conn.close()
    return dict(basic_wage=basic, ot_wage=ot, total_wage=total,
                advance=adv, opening_balance=opening,
                net_payable=opening + total - adv)


# ── routes ───────────────────────────────────────────────────────────────────

@app.route("/")
@login_required
def index():
    return render_template("index.html")


# employees
@app.route("/api/employees", methods=["GET"])
@login_required
def list_employees():
    conn = get_db()
    rows = conn.execute("SELECT * FROM employees WHERE is_active=1 ORDER BY emp_no").fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.route("/api/employees/all", methods=["GET"])
@login_required
def list_all_employees():
    conn = get_db()
    rows = conn.execute("SELECT * FROM employees ORDER BY emp_no").fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.route("/api/employees", methods=["POST"])
@login_required
def add_employee():
    d = request.json
    conn = get_db()
    conn.execute(
        "INSERT INTO employees (emp_no, name, designation, wage_per_day, ot_rate) VALUES (?,?,?,?,?)",
        (d["emp_no"], d["name"].strip().upper(), d.get("designation", "").strip().upper(),
         float(d["wage_per_day"]), float(d.get("ot_rate", 100)))
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/employees/<int:eid>", methods=["PUT"])
@login_required
def update_employee(eid):
    d = request.json
    conn = get_db()
    conn.execute(
        "UPDATE employees SET name=?, designation=?, wage_per_day=?, ot_rate=?, is_active=? WHERE id=?",
        (d["name"].strip().upper(), d.get("designation", "").strip().upper(),
         float(d["wage_per_day"]), float(d.get("ot_rate", 100)), int(d.get("is_active", 1)), eid)
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/employees/<int:eid>", methods=["DELETE"])
@login_required
def delete_employee(eid):
    conn = get_db()
    conn.execute("UPDATE employees SET is_active=0 WHERE id=?", (eid,))
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


# attendance
@app.route("/api/attendance/<int:year>/<int:month>", methods=["GET"])
@login_required
def get_attendance(year, month):
    conn = get_db()
    prefix = f"{year:04d}-{month:02d}"
    rows = conn.execute(
        "SELECT * FROM attendance WHERE strftime('%Y-%m', date)=? ORDER BY emp_id, date",
        (prefix,)
    ).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.route("/api/attendance", methods=["POST"])
@login_required
def save_attendance():
    d = request.json
    conn = get_db()
    conn.execute(
        """INSERT INTO attendance (emp_id, date, status, job_no, ot_hours)
           VALUES (?,?,?,?,?)
           ON CONFLICT(emp_id, date) DO UPDATE SET
             status=excluded.status, job_no=excluded.job_no, ot_hours=excluded.ot_hours""",
        (d["emp_id"], d["date"], d["status"], d.get("job_no", ""), float(d.get("ot_hours", 0)))
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/attendance/bulk", methods=["POST"])
@login_required
def bulk_attendance():
    records = request.json
    conn = get_db()
    for d in records:
        conn.execute(
            """INSERT INTO attendance (emp_id, date, status, job_no, ot_hours)
               VALUES (?,?,?,?,?)
               ON CONFLICT(emp_id, date) DO UPDATE SET
                 status=excluded.status, job_no=excluded.job_no, ot_hours=excluded.ot_hours""",
            (d["emp_id"], d["date"], d["status"], d.get("job_no", ""), float(d.get("ot_hours", 0)))
        )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


# advances
@app.route("/api/advances/<int:year>/<int:month>", methods=["GET"])
@login_required
def get_advances(year, month):
    conn = get_db()
    prefix = f"{year:04d}-{month:02d}"
    rows = conn.execute(
        """SELECT a.*, e.name, e.emp_no FROM advances a
           JOIN employees e ON e.id=a.emp_id
           WHERE strftime('%Y-%m', a.date)=? ORDER BY a.date""",
        (prefix,)
    ).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.route("/api/advances", methods=["POST"])
@login_required
def add_advance():
    d = request.json
    conn = get_db()
    conn.execute(
        "INSERT INTO advances (emp_id, date, amount, note) VALUES (?,?,?,?)",
        (d["emp_id"], d["date"], float(d["amount"]), d.get("note", ""))
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/advances/<int:aid>", methods=["DELETE"])
@login_required
def delete_advance(aid):
    conn = get_db()
    conn.execute("DELETE FROM advances WHERE id=?", (aid,))
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


# opening balances
@app.route("/api/opening-balances/<int:year>/<int:month>", methods=["GET"])
@login_required
def get_opening_balances(year, month):
    conn = get_db()
    rows = conn.execute(
        "SELECT * FROM opening_balances WHERE year=? AND month=?", (year, month)
    ).fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])


@app.route("/api/opening-balances", methods=["POST"])
@login_required
def save_opening_balance():
    d = request.json
    conn = get_db()
    conn.execute(
        """INSERT INTO opening_balances (emp_id, year, month, amount) VALUES (?,?,?,?)
           ON CONFLICT(emp_id, year, month) DO UPDATE SET amount=excluded.amount""",
        (d["emp_id"], d["year"], d["month"], float(d["amount"]))
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


# summary
@app.route("/api/summary/<int:year>/<int:month>", methods=["GET"])
@login_required
def get_summary(year, month):
    conn = get_db()
    emps = conn.execute("SELECT * FROM employees WHERE is_active=1 ORDER BY emp_no").fetchall()
    conn.close()
    result = []
    for e in emps:
        calc = calc_monthly(e["id"], year, month)
        result.append({**dict(e), **calc})
    return jsonify(result)


@app.route("/api/employee/<int:eid>/detail/<int:year>/<int:month>", methods=["GET"])
@login_required
def employee_detail(eid, year, month):
    conn = get_db()
    emp = conn.execute("SELECT * FROM employees WHERE id=?", (eid,)).fetchone()
    prefix = f"{year:04d}-{month:02d}"
    att = conn.execute(
        "SELECT * FROM attendance WHERE emp_id=? AND strftime('%Y-%m', date)=? ORDER BY date",
        (eid, prefix)
    ).fetchall()
    adv = conn.execute(
        "SELECT * FROM advances WHERE emp_id=? AND strftime('%Y-%m', date)=? ORDER BY date",
        (eid, prefix)
    ).fetchall()
    ob = conn.execute(
        "SELECT amount FROM opening_balances WHERE emp_id=? AND year=? AND month=?",
        (eid, year, month)
    ).fetchone()
    conn.close()

    days = []
    for a in att:
        basic = emp["wage_per_day"] * (1.0 if a["status"]=="F" else 0.5 if a["status"]=="H" else 0.0)
        ot = a["ot_hours"] * emp["ot_rate"]
        days.append({**dict(a), "basic_wage": basic, "ot_amount": ot, "total": basic + ot})

    return jsonify({
        "employee": dict(emp),
        "days": days,
        "advances": [dict(a) for a in adv],
        "opening_balance": ob["amount"] if ob else 0.0,
        **calc_monthly(eid, year, month)
    })


@app.route("/api/carry-forward/<int:year>/<int:month>", methods=["POST"])
@login_required
def carry_forward(year, month):
    if month == 12:
        ny, nm = year + 1, 1
    else:
        ny, nm = year, month + 1

    conn = get_db()
    emps = conn.execute("SELECT id FROM employees WHERE is_active=1").fetchall()
    conn.close()

    for e in emps:
        calc = calc_monthly(e["id"], year, month)
        conn2 = get_db()
        conn2.execute(
            """INSERT INTO opening_balances (emp_id, year, month, amount) VALUES (?,?,?,?)
               ON CONFLICT(emp_id, year, month) DO UPDATE SET amount=excluded.amount""",
            (e["id"], ny, nm, calc["net_payable"])
        )
        conn2.commit()
        conn2.close()

    return jsonify({"ok": True, "carried_to": f"{ny:04d}-{nm:02d}"})


@app.route("/api/export/<int:year>/<int:month>", methods=["GET"])
@login_required
def export_excel(year, month):
    conn = get_db()
    emps = conn.execute("SELECT * FROM employees WHERE is_active=1 ORDER BY emp_no").fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"

    month_name = calendar.month_name[month]
    header_font = Font(name="Arial", bold=True, size=11)
    title_font = Font(name="Arial", bold=True, size=13)
    center = Alignment(horizontal="center", vertical="center")
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    alt_fill = PatternFill("solid", start_color="DEEAF1", end_color="DEEAF1")
    total_fill = PatternFill("solid", start_color="BDD7EE", end_color="BDD7EE")

    ws.merge_cells("A1:J1")
    ws["A1"] = "Neo Empower"
    ws["A1"].font = title_font
    ws["A1"].alignment = center

    ws.merge_cells("A2:J2")
    ws["A2"] = f"PAYROLL FOR THE MONTH OF {month_name.upper()} {year}"
    ws["A2"].font = Font(name="Arial", bold=True, size=11)
    ws["A2"].alignment = center

    headers = ["No.", "Emp No", "Name", "Designation",
               "Basic Wage", "OT Wages", "Total Wages",
               "Opening Balance", "Advance", "Net Payable"]
    ws.append([])
    ws.append(headers)
    hrow = ws.max_row
    for col, h in enumerate(headers, 1):
        cell = ws.cell(hrow, col)
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border

    totals = [0] * 6
    for i, emp in enumerate(emps, 1):
        calc = calc_monthly(emp["id"], year, month)
        row = [i, emp["emp_no"], emp["name"], emp["designation"],
               calc["basic_wage"], calc["ot_wage"], calc["total_wage"],
               calc["opening_balance"], calc["advance"], calc["net_payable"]]
        ws.append(row)
        r = ws.max_row
        fill = alt_fill if i % 2 == 0 else None
        for col in range(1, 11):
            cell = ws.cell(r, col)
            cell.font = Font(name="Arial", size=10)
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if col <= 2 else "left")
            if fill:
                cell.fill = fill
        for j, key in enumerate(["basic_wage", "ot_wage", "total_wage",
                                   "opening_balance", "advance", "net_payable"]):
            totals[j] += calc[key]

    ws.append(["", "", "TOTAL", ""] + totals)
    r = ws.max_row
    for col in range(1, 11):
        cell = ws.cell(r, col)
        cell.font = Font(name="Arial", bold=True, size=10)
        cell.fill = total_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 9
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 14
    for col in ["E", "F", "G", "H", "I", "J"]:
        ws.column_dimensions[col].width = 15

    for emp in emps:
        prefix = f"{year:04d}-{month:02d}"
        conn = get_db()
        att = conn.execute(
            "SELECT * FROM attendance WHERE emp_id=? AND strftime('%Y-%m', date)=? ORDER BY date",
            (emp["id"], prefix)
        ).fetchall()
        adv_rows = conn.execute(
            "SELECT date, amount FROM advances WHERE emp_id=? AND strftime('%Y-%m', date)=? ORDER BY date",
            (emp["id"], prefix)
        ).fetchall()
        ob = conn.execute(
            "SELECT amount FROM opening_balances WHERE emp_id=? AND year=? AND month=?",
            (emp["id"], year, month)
        ).fetchone()
        conn.close()

        opening = ob["amount"] if ob else 0.0
        adv_map = {}
        for a in adv_rows:
            adv_map.setdefault(a["date"], 0)
            adv_map[a["date"]] += a["amount"]

        sname = emp["name"][:31]
        ws2 = wb.create_sheet(sname)

        ws2.merge_cells("A1:J1")
        ws2["A1"] = f"{emp['emp_no']} - {emp['name']} ({emp['designation']})"
        ws2["A1"].font = Font(name="Arial", bold=True, size=11)

        ws2.merge_cells("A2:J2")
        ws2["A2"] = f"Payroll: {month_name} {year}"
        ws2["A2"].font = Font(name="Arial", size=10)

        h2 = ["Date", "Job No", "Wage/Day", "Attendance",
              "Basic Wage", "OT Hours", "OT Rate", "OT Amount", "Total Wage", "Advance"]
        ws2.append([])
        ws2.append(h2)
        r2 = ws2.max_row
        for col, h in enumerate(h2, 1):
            cell = ws2.cell(r2, col)
            cell.font = Font(name="Arial", bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = center
            cell.border = border

        att_map = {a["date"]: a for a in att}
        num_days = calendar.monthrange(year, month)[1]
        total_basic = total_ot_amt = total_adv = 0

        for day in range(1, num_days + 1):
            d_str = f"{year:04d}-{month:02d}-{day:02d}"
            a = att_map.get(d_str)
            if a:
                basic = emp["wage_per_day"] * (1.0 if a["status"]=="F" else 0.5 if a["status"]=="H" else 0.0)
                ot_amt = a["ot_hours"] * emp["ot_rate"]
                adv_day = adv_map.get(d_str, "")
                row2 = [d_str, a["job_no"], emp["wage_per_day"], a["status"],
                        basic, a["ot_hours"], emp["ot_rate"], ot_amt, basic + ot_amt,
                        adv_day if adv_day else ""]
                total_basic += basic
                total_ot_amt += ot_amt
                total_adv += adv_map.get(d_str, 0)
            else:
                row2 = [d_str, "", emp["wage_per_day"], "-", "", "", "", "", "", ""]
            ws2.append(row2)
            for col in range(1, 11):
                ws2.cell(ws2.max_row, col).border = border
                ws2.cell(ws2.max_row, col).font = Font(name="Arial", size=10)

        ws2.append([])
        ws2.append(["", "", "", "Opening Balance", opening, "", "", "", "", ""])
        ws2.append(["", "", "", "Grand Total", total_basic, "", "", total_ot_amt, total_basic + total_ot_amt, total_adv])
        ws2.append(["", "", "", "Net Payable", opening + total_basic + total_ot_amt - total_adv, "", "", "", "", ""])

        for col in ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"]:
            ws2.column_dimensions[col].width = 14

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"Payroll_{month_name}_{year}.xlsx"
    return send_file(output, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    init_db()
    app.run(debug=False, port=5000)
