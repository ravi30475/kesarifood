import os, sqlite3, smtplib, io, re, secrets
from collections import defaultdict
from email.message import EmailMessage
from datetime import date, datetime, timedelta
from urllib.parse import urlparse
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, session
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from werkzeug.security import check_password_hash, generate_password_hash

APP_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(APP_DIR, ".env"))
DB_PATH = os.path.join(APP_DIR, "maintenance.db")
IMPORT_FILE = os.path.join(APP_DIR, "UTILITY_SERVICE_REPORT_CLEANED.xlsx")

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY")
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax")

FIELDS = [
    "equipment", "part_name", "quantity", "set_name", "last_service",
    "amc_till", "next_service", "status", "service",
    "parts_changed", "material_cost", "service_cost"
]

MACHINE_ORDER = [
    "GENERATOR 1", "GENERATOR 2", "GENERATOR 3", "GENERATOR (COMMON / BOTH)",
    "RO 1", "RO 2", "RO PLANT (COMMON)",
    "COMPRESSOR 1", "COMPRESSOR 2", "COMPRESSOR (COMMON)",
    "UPS 1", "UPS 2", "UPS (COMMON)",
    "VCB 1", "VCB 2",
    "BOILER", "TRANSFORMER", "SERVO", "GEARBOX"
]

def db():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    return con

def norm(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%d-%m-%Y")
    return str(v).strip()

def num(v):
    try:
        return float(v) if v not in (None, "") else 0.0
    except Exception:
        return 0.0

def resolve_machine_name(equip_raw, set_raw="", part_raw="", changed_raw=""):
    eq = re.sub(r"\s+", " ", (equip_raw or "").strip()).upper()
    st = re.sub(r"\s+", " ", (set_raw or "").strip()).upper()
    ch = re.sub(r"\s+", " ", (changed_raw or "").strip()).upper()

    if eq in MACHINE_ORDER:
        return eq

    def extract_unit(text):
        if not text:
            return ""
        if "BOTH" in text:
            return "BOTH"
        m = re.search(r"(?:NO\.?|#|UNIT\s*|-|\bDG|\bD|\bRO|\bR\.O\.|\bCOMPR|\bCOMP|\bUPS|\bVCB|\bBCV)?\s*([123])\b", text)
        if m:
            return m.group(1)
        if re.search(r"\bNO\.?\s*E\b", text):
            return "1"
        return ""

    unit = extract_unit(eq) or extract_unit(st)

    if not unit:
        if re.search(r"\b(DG\s*NO\s*1|DG\s*1|COM\s*1|COMP\s*1|RO\s*1|UPS\s*1|VCB\s*1|BCV\s*1)\b", ch):
            unit = "1"
        elif re.search(r"\b(DG\s*NO\s*2|DG\s*2|COM\s*2|COMP\s*2|RO\s*2|UPS\s*2|VCB\s*2|BCV\s*2)\b", ch):
            unit = "2"
        elif re.search(r"\b(DG\s*NO\s*3|DG\s*3)\b", ch):
            unit = "3"

    if any(k in eq for k in ["GENRATOR", "GENERATOR", "DG"]) or eq.startswith("D "):
        return f"GENERATOR {unit}" if unit in ("1", "2", "3") else "GENERATOR (COMMON / BOTH)"
    if "R O" in eq or re.search(r"\bRO\b", eq) or eq.startswith("RO"):
        return f"RO {unit}" if unit in ("1", "2") else "RO PLANT (COMMON)"
    if any(k in eq for k in ["COPMPRESSOR", "COMPREESOR", "COMPRESSOR", "COMP"]):
        return f"COMPRESSOR {unit}" if unit in ("1", "2") else "COMPRESSOR (COMMON)"
    if "UPS" in eq:
        return f"UPS {unit}" if unit in ("1", "2") else "UPS (COMMON)"
    if "VCB" in eq or "BCV" in eq:
        return f"VCB {unit}" if unit in ("1", "2") else "VCB 1"
    if "BOILER" in eq:
        return "BOILER"
    if "TRANSFORMER" in eq:
        return "TRANSFORMER"
    if "SERVO" in eq:
        return "SERVO"
    if "GERABOX" in eq or "GEARBOX" in eq:
        return "GEARBOX"

    return eq if eq else "UNASSIGNED MACHINE"

def import_workbook(con):
    try:
        wb = load_workbook(IMPORT_FILE, data_only=True)
        ws = wb["UPDATED"]
    except Exception:
        return
    current_base_equip = ""
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=1, max_col=14, values_only=True):
        if not any(x is not None for x in row):
            continue
        sr, equip, part, qty, setn, last, amc, nxt, status, service, changed, mat, svc, total = row
        if equip:
            current_base_equip = norm(equip)
        if not part:
            continue
        resolved_equip = resolve_machine_name(current_base_equip, norm(setn), norm(part), norm(changed))
        mat_val = num(mat)
        svc_val = max(0.0, num(total) - mat_val) if svc in (None, "") else num(svc)
        con.execute("""INSERT INTO maintenance
            (equipment,part_name,quantity,set_name,last_service,amc_till,next_service,status,service,parts_changed,material_cost,service_cost)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
            (resolved_equip, norm(part), norm(qty), norm(setn), norm(last), norm(amc),
             norm(nxt), norm(status), norm(service), norm(changed), mat_val, svc_val))

def init_db():
    with db() as con:
        con.execute("""CREATE TABLE IF NOT EXISTS maintenance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            equipment TEXT, part_name TEXT, quantity TEXT, set_name TEXT,
            last_service TEXT, amc_till TEXT, next_service TEXT, status TEXT,
            service TEXT, parts_changed TEXT, material_cost REAL DEFAULT 0,
            service_cost REAL DEFAULT 0, created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )""")
        con.execute("""CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY, value TEXT
        )""")
        con.execute("""CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'admin'
        )""")
        count = con.execute("SELECT COUNT(*) FROM maintenance").fetchone()[0]
        if count == 0 and os.path.exists(IMPORT_FILE):
            import_workbook(con)

        user_count = con.execute("SELECT COUNT(*) FROM users").fetchone()[0]
        if user_count == 0:
            username = os.environ.get("ADMIN_USERNAME", "").strip()
            password = os.environ.get("ADMIN_PASSWORD", "")
            if username and password:
                if len(password) < 12:
                    raise RuntimeError("ADMIN_PASSWORD must be at least 12 characters.")
                con.execute(
                    "INSERT INTO users (username, password_hash, role) VALUES (?, ?, 'admin')",
                    (username, generate_password_hash(password)),
                )
            else:
                app.logger.warning(
                    "No admin account exists. Set ADMIN_USERNAME and ADMIN_PASSWORD "
                    "(at least 12 characters) before starting the dashboard."
                )

        if not app.secret_key:
            secret_row = con.execute(
                "SELECT value FROM settings WHERE key='flask_secret_key'"
            ).fetchone()
            if secret_row is None or not secret_row["value"]:
                app.secret_key = secrets.token_hex(32)
                con.execute(
                    "INSERT OR REPLACE INTO settings (key, value) VALUES ('flask_secret_key', ?)",
                    (app.secret_key,),
                )
            else:
                app.secret_key = secret_row["value"]

@app.before_request
def require_admin():
    if request.endpoint in ("login", "logout", "static"):
        return None
    if session.get("role") != "admin":
        return redirect(url_for("login", next=request.full_path))
    return None

@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("role") == "admin":
        return redirect(url_for("index"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        with db() as con:
            user = con.execute(
                "SELECT username, password_hash, role FROM users WHERE username=?",
                (username,),
            ).fetchone()

        if user and check_password_hash(user["password_hash"], password) and user["role"] == "admin":
            session.clear()
            session["username"] = user["username"]
            session["role"] = user["role"]
            next_url = request.args.get("next", "")
            parsed_next = urlparse(next_url)
            if next_url.startswith("/") and not next_url.startswith("//") and not parsed_next.netloc:
                return redirect(next_url)
            return redirect(url_for("index"))
        flash("Invalid username or password.")

    with db() as con:
        admin_configured = con.execute(
            "SELECT 1 FROM users WHERE role='admin' LIMIT 1"
        ).fetchone() is not None
    return render_template("login.html", admin_configured=admin_configured)

@app.post("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

def rows(search=""):
    with db() as con:
        if search:
            q = f"%{search}%"
            return con.execute("""SELECT * FROM maintenance WHERE equipment LIKE ? OR part_name LIKE ?
                OR set_name LIKE ? OR last_service LIKE ? OR amc_till LIKE ? OR next_service LIKE ?
                OR service LIKE ? OR parts_changed LIKE ? OR status LIKE ? OR created_at LIKE ?
                ORDER BY id""", (q, q, q, q, q, q, q, q, q)).fetchall()
        return con.execute("SELECT * FROM maintenance ORDER BY id").fetchall()

def parse_service_date(raw_str):
    if not raw_str:
        return None
    s = str(raw_str).strip()
    m = re.search(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", s)
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None

def get_record_date(r):
    """Best available date for period filtering (last_service -> service -> created_at)."""
    d = parse_service_date(r.get("last_service")) or parse_service_date(r.get("service"))
    if d:
        return d
    ca = str(r.get("created_at") or "")
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", ca)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            pass
    return None

def matches_period(rec_date, period, today, month=None, year=None):
    if period == "total" or not period:
        return True
    if rec_date is None:
        return False
    if period == "weekly":
        return (today - timedelta(days=7)) <= rec_date <= (today + timedelta(days=365)) and rec_date >= (today - timedelta(days=7)) and (today - rec_date).days <= 7
    if period == "monthly":
        target_year = year if year else today.year
        target_month = month if month else today.month
        return rec_date.year == target_year and rec_date.month == target_month
    if period == "yearly":
        target_year = year if year else today.year
        return rec_date.year == target_year
    return True

def status_for(r):
    nxt = (r["next_service"] or "").strip()
    if not nxt:
        return (r["status"] or "").strip() or "Not set"
    d = parse_service_date(nxt)
    if d is not None:
        delta = (d - date.today()).days
        if delta < 0:
            return "Overdue"
        if 0 <= delta <= 7:
            return "Due soon"
        return "OK"
    return (r["status"] or "").strip() or "Check hours"

def calc_reliability_metrics(items):
    """
    Calculates MTBF, MTTR (estimated from service/repair events) and Parts Replaced/Bought summary.
    """
    dated_events = []
    repair_events = 0
    parts_replaced_items = []
    total_qty_replaced = 0.0

    for x in items:
        d = get_record_date(x)
        if d:
            dated_events.append(d)

        svc_txt = (x.get("service") or "").lower()
        chg_txt = (x.get("parts_changed") or "").strip()
        is_repair = bool(chg_txt) or any(k in svc_txt for k in ["change", "repair", "breakdown", "replace", "service"])
        if is_repair:
            repair_events += 1

        if chg_txt or (x.get("material_cost", 0) > 0):
            qty_val = num(x.get("quantity"))
            total_qty_replaced += qty_val if qty_val > 0 else 1
            parts_replaced_items.append({
                "part": x.get("part_name") or "-",
                "changed": chg_txt or "Material Purchased / Serviced",
                "qty": x.get("quantity") or "1",
                "cost": x.get("material_cost", 0.0)
            })

    # MTBF calculation: span between earliest and latest recorded event divided by failure/service intervals
    dated_events.sort()
    if len(dated_events) >= 2:
        span_days = max(1, (dated_events[-1] - dated_events[0]).days)
        intervals = max(1, len(dated_events) - 1)
        mtbf_days = round(span_days / intervals, 1)
        mtbf_hours = round(mtbf_days * 24, 0)
        mtbf_display = f"{mtbf_days} Days ({int(mtbf_hours)} hrs)"
    elif len(dated_events) == 1:
        days_since = max(1, (date.today() - dated_events[0]).days)
        mtbf_display = f"{days_since} Days (1 event)"
    else:
        mtbf_display = "N/A (Add Dates)"

    # MTTR estimate: standard industrial utility repair benchmark weighted by repair complexity
    if repair_events > 0:
        # Check if any explicit hours mentioned in service text (e.g. "2 hrs", "4 hours")
        explicit_hrs = []
        for x in items:
            m = re.search(r"(\d+(?:\.\d+)?)\s*(?:hr|hrs|hour|hours)\b", (x.get("service") or "").lower())
            if m and "1500" not in m.group(1) and "287" not in m.group(1) and "958" not in m.group(1):
                explicit_hrs.append(float(m.group(1)))
        if explicit_hrs:
            avg_mttr = round(sum(explicit_hrs) / len(explicit_hrs), 1)
            mttr_display = f"{avg_mttr} Hrs"
        else:
            # Avg 2.5 hrs per corrective/part-change intervention, 1.5 hrs routine
            total_hrs = sum(2.5 if (x.get("parts_changed") or "").strip() else 1.5 for x in items if (x.get("parts_changed") or "").strip() or (x.get("service") or "").strip())
            denom = max(1, repair_events)
            mttr_display = f"~{round(total_hrs / denom, 1)} Hrs / event"
    else:
        mttr_display = "0 Hrs (No Breakdown)"

    return {
        "mtbf": mtbf_display,
        "mttr": mttr_display,
        "repair_count": repair_events,
        "parts_by_count": len(parts_replaced_items),
        "parts_by_qty": int(total_qty_replaced),
        "parts_by_list": parts_replaced_items
    }

def build_machine_blocks(data, period="total", month=None, year=None):
    today = date.today()
    grouped_items = defaultdict(list)

    for r in data:
        d = dict(r)
        machine = resolve_machine_name(d.get("equipment"), d.get("set_name"), d.get("part_name"), d.get("parts_changed"))
        d["equipment"] = machine
        d["computed_status"] = status_for(r)
        d["material_cost"] = num(d.get("material_cost"))
        d["service_cost"] = num(d.get("service_cost"))
        d["total_cost"] = d["material_cost"] + d["service_cost"]
        rec_date = get_record_date(d)
        d["in_period"] = matches_period(rec_date, period, today, month=month, year=year)
        grouped_items[machine].append(d)

    ordered_keys = [m for m in MACHINE_ORDER if m in grouped_items]
    extra_keys = sorted(m for m in grouped_items if m not in MACHINE_ORDER)
    final_order = ordered_keys + extra_keys

    machine_blocks = []
    for machine in final_order:
        all_machine_items = grouped_items[machine]
        period_items = [x for x in all_machine_items if x["in_period"]] if period != "total" else all_machine_items

        mat_sum = sum(x["material_cost"] for x in period_items)
        svc_sum = sum(x["service_cost"] for x in period_items)
        overdue_cnt = sum(1 for x in all_machine_items if x["computed_status"] == "Overdue")
        duesoon_cnt = sum(1 for x in all_machine_items if x["computed_status"] == "Due soon")
        rel = calc_reliability_metrics(period_items if period != "total" else all_machine_items)

        machine_blocks.append({
            "machine": machine,
            "records": period_items if period != "total" else all_machine_items,
            "count": len(period_items if period != "total" else all_machine_items),
            "total_parts_all": len(all_machine_items),
            "overdue": overdue_cnt,
            "due_soon": duesoon_cnt,
            "material_cost": mat_sum,
            "service_cost": svc_sum,
            "total_cost": mat_sum + svc_sum,
            "reliability": rel
        })
    return machine_blocks

@app.route("/")
def index():
    search = request.args.get("q", "").strip()
    selected_machine = request.args.get("machine", "").strip()
    period = request.args.get("period", "total").strip().lower()
    if period not in ("weekly", "monthly", "yearly", "total"):
        period = "total"

    try:
        selected_month = int(request.args.get("month", ""))
    except (TypeError, ValueError):
        selected_month = None
    if selected_month not in range(1, 13):
        selected_month = None

    try:
        selected_year = int(request.args.get("year", ""))
    except (TypeError, ValueError):
        selected_year = None
    if selected_year is not None and not (2000 <= selected_year <= 2100):
        selected_year = None

    if selected_month:
        period = "monthly"
    elif selected_year:
        period = "yearly"

    data = rows(search)
    all_blocks = build_machine_blocks(data, period=period, month=selected_month, year=selected_year)
    all_machine_names = [b["machine"] for b in all_blocks]

    available_years = sorted({
        d.year for d in (get_record_date(dict(r)) for r in data)
        if d is not None
    }, reverse=True)
    if date.today().year not in available_years:
        available_years.insert(0, date.today().year)

    visible_blocks = all_blocks
    if selected_machine:
        visible_blocks = [b for b in all_blocks if b["machine"].lower() == selected_machine.lower()]

    flat_rows = [item for b in visible_blocks for item in b["records"]]

    # Aggregate KPIs based on selected period & machine filter
    kpi_count = sum(b["count"] for b in visible_blocks)
    kpi_material = sum(b["material_cost"] for b in visible_blocks)
    kpi_service = sum(b["service_cost"] for b in visible_blocks)
    kpi_total = sum(b["total_cost"] for b in visible_blocks)
    overall_rel = calc_reliability_metrics(flat_rows)

    period_labels = {
        "weekly": "Weekly (Last 7 Days)",
        "monthly": f"Monthly ({date.today().strftime('%B %Y')})",
        "yearly": f"Yearly ({date.today().year})",
        "total": "All-Time Total"
    }
    if period == "monthly" and selected_month:
        month_label = date(selected_year or date.today().year, selected_month, 1).strftime("%B %Y")
        period_labels["monthly"] = f"Monthly ({month_label})"
    if period == "yearly" and selected_year:
        period_labels["yearly"] = f"Yearly ({selected_year})"

    return render_template(
        "index.html",
        rows=flat_rows,
        machines=visible_blocks,
        all_machines=all_machine_names,
        selected_machine=selected_machine,
        period=period,
        period_label=period_labels[period],
        machine_count=len(all_blocks),
        totals={"count": kpi_count, "material": kpi_material, "service": kpi_service, "total": kpi_total},
        overall_rel=overall_rel,
        q=search,
        selected_month=selected_month,
        selected_year=selected_year,
        available_years=available_years
    )

@app.route("/add", methods=["GET", "POST"])
def add():
    if request.method == "POST":
        vals = [request.form.get(k, "").strip() for k in FIELDS]
        vals[0] = resolve_machine_name(vals[0], vals[3], vals[1], vals[9])
        vals[10] = num(vals[10])
        vals[11] = num(vals[11])
        with db() as con:
            con.execute("""INSERT INTO maintenance
            (equipment,part_name,quantity,set_name,last_service,amc_till,next_service,status,service,parts_changed,material_cost,service_cost)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""", vals)
        flash("Maintenance entry saved.")
        return redirect(url_for("index"))
    return render_template("form.html", item=None, fields=FIELDS, machine_options=MACHINE_ORDER)

@app.route("/edit/<int:item_id>", methods=["GET", "POST"])
def edit(item_id):
    with db() as con:
        item = con.execute("SELECT * FROM maintenance WHERE id=?", (item_id,)).fetchone()
        if not item:
            return redirect(url_for("index"))
        if request.method == "POST":
            vals = [request.form.get(k, "").strip() for k in FIELDS]
            vals[0] = resolve_machine_name(vals[0], vals[3], vals[1], vals[9])
            vals[10] = num(vals[10])
            vals[11] = num(vals[11])
            con.execute("""UPDATE maintenance SET equipment=?,part_name=?,quantity=?,set_name=?,last_service=?,
                amc_till=?,next_service=?,status=?,service=?,parts_changed=?,material_cost=?,service_cost=? WHERE id=?""",
                vals + [item_id])
            flash("Entry updated.")
            return redirect(url_for("index"))
    return render_template("form.html", item=item, fields=FIELDS, machine_options=MACHINE_ORDER)

@app.post("/delete/<int:item_id>")
def delete(item_id):
    with db() as con:
        con.execute("DELETE FROM maintenance WHERE id=?", (item_id,))
    flash("Entry deleted.")
    return redirect(url_for("index"))

def make_pdf():
    blocks = build_machine_blocks(rows(), period="total")
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=18, leftMargin=18, topMargin=22, bottomMargin=22)
    styles = getSampleStyleSheet()
    story = [Paragraph("KESARI FOOD PRODUCT - MACHINE-WISE UTILITY SERVICE REPORT", styles["Title"]), Spacer(1, 10)]

    headers = ["Sr", "Parts Name", "Qty", "Set", "Last Service", "AMC Till", "Next Service", "Status", "Service", "Parts Changed", "Material (Rs.)", "Service (Rs.)", "Total (Rs.)"]

    for b in blocks:
        rel = b["reliability"]
        story.append(Paragraph(
            f"MACHINE: {b['machine']} &nbsp;|&nbsp; Parts: {b['count']} &nbsp;|&nbsp; MTBF: {rel['mtbf']} &nbsp;|&nbsp; MTTR: {rel['mttr']} &nbsp;|&nbsp; Total: Rs.{b['total_cost']:,.0f}",
            styles["Heading3"]
        ))
        table_data = [headers]
        for idx, r in enumerate(b["records"], 1):
            m, s = r["material_cost"], r["service_cost"]
            table_data.append([
                idx, r["part_name"], r["quantity"], r["set_name"], r["last_service"],
                r["amc_till"], r["next_service"], r["computed_status"], r["service"],
                r["parts_changed"], f"{m:,.0f}", f"{s:,.0f}", f"{m+s:,.0f}"
            ])
        table_data.append(["", f"Subtotal - {b['machine']}", "", "", "", "", "", "", "", "", f"{b['material_cost']:,.0f}", f"{b['service_cost']:,.0f}", f"{b['total_cost']:,.0f}"])

        t = Table(table_data, repeatRows=1, colWidths=[22, 85, 28, 42, 55, 52, 55, 48, 75, 95, 48, 48, 48])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17365D")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E1F2")),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
            ("FONTNAME", (0, 1), (-1, -2), "Helvetica"),
            ("FONTSIZE", (0, 0), (-1, -1), 6.5),
            ("GRID", (0, 0), (-1, -1), 0.35, colors.grey),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F4F7FA")]),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(t)
        story.append(Spacer(1, 10))

    tot_m = sum(b["material_cost"] for b in blocks)
    tot_s = sum(b["service_cost"] for b in blocks)
    tot_c = sum(b["count"] for b in blocks)
    story.append(Paragraph(
        f"GRAND TOTAL &nbsp;|&nbsp; Machines: {len(blocks)} &nbsp;|&nbsp; Parts: {tot_c} &nbsp;|&nbsp; "
        f"Material: Rs.{tot_m:,.2f} &nbsp;|&nbsp; Service: Rs.{tot_s:,.2f} &nbsp;|&nbsp; Total: Rs.{tot_m+tot_s:,.2f}",
        styles["Heading3"]
    ))
    doc.build(story)
    buf.seek(0)
    return buf

@app.route("/report.pdf")
def report_pdf():
    return send_file(make_pdf(), mimetype="application/pdf", as_attachment=True, download_name="Kesari_Machine_Wise_Service_Report.pdf")

@app.route("/email", methods=["GET", "POST"])
def email_report():
    if request.method == "POST":
        host = request.form.get("smtp_host", "").strip()
        port = request.form.get("smtp_port", "587").strip()
        user = request.form.get("smtp_user", "").strip()
        password = request.form.get("smtp_password", "")
        recipient = request.form.get("recipient", "").strip()
        sender = request.form.get("sender", "").strip() or user
        try:
            msg = EmailMessage()
            msg["Subject"] = "Kesari Food Product - Machine-Wise Utility Service Report"
            msg["From"] = sender
            msg["To"] = recipient
            msg.set_content("Please find attached the latest Machine-Wise Utility Service Report.")
            msg.add_attachment(make_pdf().getvalue(), maintype="application", subtype="pdf", filename="Kesari_Machine_Wise_Service_Report.pdf")
            with smtplib.SMTP(host, int(port), timeout=20) as server:
                server.starttls()
                server.login(user, password)
                server.send_message(msg)
            flash("Report emailed successfully.")
            return redirect(url_for("index"))
        except Exception as e:
            flash("Email failed: " + str(e))
    return render_template("email.html")

def auto_fit_columns(ws, min_width=10, max_width=40):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.row <= 2:
                continue
            val = str(cell.value or "")
            if not val.startswith("="):
                max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 4))

@app.route("/export.xlsx")
def export_xlsx():
    blocks = build_machine_blocks(rows(), period="total")
    wb = Workbook()

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    title_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="244062")
    machine_font = Font(name="Calibri", size=11, bold=True, color="17365D")
    machine_fill = PatternFill("solid", fgColor="D9E1F2")
    subtotal_font = Font(name="Calibri", size=10, bold=True, color="000000")
    subtotal_fill = PatternFill("solid", fgColor="EDEDED")
    grand_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    grand_fill = PatternFill("solid", fgColor="17365D")

    thin_side = Side(style="thin", color="BFBFBF")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    currency_fmt = '₹#,##0.00'

    # SHEET 1: MACHINE SUMMARY + MTBF/MTTR/PARTS BY
    ws_sum = wb.active
    ws_sum.title = "MACHINE_SUMMARY"
    ws_sum.merge_cells("A1:K1")
    ws_sum["A1"] = "KESARI FOOD PRODUCT - MACHINE-WISE SUMMARY, MTBF, MTTR & COST"
    ws_sum["A1"].font = title_font
    ws_sum["A1"].fill = title_fill
    ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 28

    sum_headers = ["SR NO.", "MACHINE", "TOTAL PARTS", "OVERDUE", "DUE SOON", "MTBF", "MTTR", "PARTS BY (ITEMS)", "MATERIAL COST (₹)", "SERVICE COST (₹)", "TOTAL COST (₹)"]
    ws_sum.append(sum_headers)
    for col_idx in range(1, len(sum_headers) + 1):
        c = ws_sum.cell(row=2, column=col_idx)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = grid_border

    for idx, b in enumerate(blocks, 1):
        r_idx = idx + 2
        rel = b["reliability"]
        ws_sum.append([
            idx, b["machine"], b["count"], b["overdue"], b["due_soon"],
            rel["mtbf"], rel["mttr"], rel["parts_by_count"],
            b["material_cost"], b["service_cost"], f"=I{r_idx}+J{r_idx}"
        ])
        for c_idx in range(1, 12):
            cell = ws_sum.cell(row=r_idx, column=c_idx)
            cell.border = grid_border
            if c_idx in (1, 3, 4, 5, 8):
                cell.alignment = Alignment(horizontal="center")
            if c_idx in (9, 10, 11):
                cell.number_format = currency_fmt

    last_sum_row = ws_sum.max_row
    if last_sum_row >= 3:
        gt_row = last_sum_row + 1
        ws_sum.append([
            "", "GRAND TOTAL", f"=SUM(C3:C{last_sum_row})", f"=SUM(D3:D{last_sum_row})", f"=SUM(E3:E{last_sum_row})",
            "-", "-", f"=SUM(H3:H{last_sum_row})",
            f"=SUM(I3:I{last_sum_row})", f"=SUM(J3:J{last_sum_row})", f"=SUM(K3:K{last_sum_row})"
        ])
        for c_idx in range(1, 12):
            cell = ws_sum.cell(row=gt_row, column=c_idx)
            cell.font = grand_font
            cell.fill = grand_fill
            cell.border = grid_border
            if c_idx in (9, 10, 11):
                cell.number_format = currency_fmt

    auto_fit_columns(ws_sum)
    ws_sum.freeze_panes = "A3"

    # SHEET 2: MACHINE-WISE DATA
    ws = wb.create_sheet(title="MACHINE_WISE_DATA")
    ws.merge_cells("A1:N1")
    ws["A1"] = "KESARI FOOD PRODUCT - MACHINE-WISE UTILITY SERVICE REPORT"
    ws["A1"].font = title_font
    ws["A1"].fill = title_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    headers = [
        "SR NO.", "EQUIPMENT", "PARTS NAME", "QTY", "SET", "LAST SERVICE",
        "AMC TILL", "NEXT SERVICE", "STATUS", "SERVICE",
        "PART CHANGED / INSTALLED", "MATERIAL COST (₹)", "SERVICE COST (₹)", "TOTAL COST (₹)"
    ]
    ws.append(headers)
    for col_idx in range(1, 15):
        c = ws.cell(row=2, column=col_idx)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = grid_border

    subtotal_rows = []
    for b in blocks:
        rel = b["reliability"]
        ws.append([f"MACHINE: {b['machine']}  |  Parts: {b['count']}  |  MTBF: {rel['mtbf']}  |  MTTR: {rel['mttr']}"])
        m_row = ws.max_row
        ws.merge_cells(start_row=m_row, start_column=1, end_row=m_row, end_column=14)
        for col_idx in range(1, 15):
            c = ws.cell(row=m_row, column=col_idx)
            c.font = machine_font
            c.fill = machine_fill
            c.border = grid_border

        start_row = ws.max_row + 1
        for i, r in enumerate(b["records"], 1):
            cur_row = ws.max_row + 1
            ws.append([
                i, b["machine"], r["part_name"], r["quantity"], r["set_name"],
                r["last_service"], r["amc_till"], r["next_service"],
                r["computed_status"], r["service"], r["parts_changed"],
                r["material_cost"], r["service_cost"], f"=L{cur_row}+M{cur_row}"
            ])
            for col_idx in range(1, 15):
                cell = ws.cell(row=cur_row, column=col_idx)
                cell.border = grid_border
                if col_idx in (1, 4, 6, 7, 8, 9):
                    cell.alignment = Alignment(horizontal="center")
                if col_idx in (12, 13, 14):
                    cell.number_format = currency_fmt

        end_row = ws.max_row
        sub_row = ws.max_row + 1
        ws.append(["", f"SUBTOTAL - {b['machine']}", "", "", "", "", "", "", "", "", "", f"=SUM(L{start_row}:L{end_row})", f"=SUM(M{start_row}:M{end_row})", f"=SUM(N{start_row}:N{end_row})"])
        subtotal_rows.append(sub_row)
        for col_idx in range(1, 15):
            cell = ws.cell(row=sub_row, column=col_idx)
            cell.font = subtotal_font
            cell.fill = subtotal_fill
            cell.border = grid_border
            if col_idx in (12, 13, 14):
                cell.number_format = currency_fmt
        ws.append([])

    if subtotal_rows:
        gt_row = ws.max_row + 1
        ws.append([
            "", "GRAND TOTAL (ALL MACHINES)", "", "", "", "", "", "", "", "", "",
            "=" + "+".join(f"L{r}" for r in subtotal_rows),
            "=" + "+".join(f"M{r}" for r in subtotal_rows),
            "=" + "+".join(f"N{r}" for r in subtotal_rows)
        ])
        for col_idx in range(1, 15):
            cell = ws.cell(row=gt_row, column=col_idx)
            cell.font = grand_font
            cell.fill = grand_fill
            cell.border = grid_border
            if col_idx in (12, 13, 14):
                cell.number_format = currency_fmt

    auto_fit_columns(ws)
    ws.freeze_panes = "A3"

    outbuf = io.BytesIO()
    wb.save(outbuf)
    outbuf.seek(0)
    return send_file(outbuf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name="Kesari_Machine_Wise_Service_Report.xlsx")

init_db()

if __name__ == "__main__":
    app.run(host=os.environ.get("APP_HOST", "127.0.0.1"), port=5050, debug=False)
