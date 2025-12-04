# app.py
import os
import datetime as dt
from decimal import Decimal
from functools import wraps
from io import BytesIO

from flask import (
    Flask, request, redirect, url_for, render_template_string,
    session, flash, send_file
)
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename

# Excel support
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.drawing.image import Image as XLImage
except Exception:
    Workbook = None
    load_workbook = None
    XLImage = None

# Added imports for email notifications
import smtplib
import threading
from email.message import EmailMessage
from sqlalchemy import event, inspect
import ssl

# -----------------------------
# App and DB setup (PostgreSQL only)
# -----------------------------
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "static", "signatures")
os.makedirs(UPLOAD_DIR, exist_ok=True)

app = Flask(__name__)
app.config["SECRET_KEY"] = "dev-secret-change-me"

# PostgreSQL database config (Render/local)
db_url = os.environ.get("DATABASE_URL")

# Render sometimes gives postgres://, SQLAlchemy expects postgresql://
if db_url and db_url.startswith("postgres://"):
    db_url = db_url.replace("postgres://", "postgresql://", 1)

# Local fallback if DATABASE_URL isn’t set (adjust to your local PG)
if not db_url:
    db_url = "postgresql+psycopg2://postgres:Together328@localhost:5432/payroll_db"

app.config["SQLALCHEMY_DATABASE_URI"] = db_url
app.config["SQLALCHEMY_ENGINE_OPTIONS"] = {"pool_pre_ping": True}

# Force SSL on Render if sslmode isn’t already present
if "sslmode" not in db_url and os.environ.get("RENDER"):
    app.config["SQLALCHEMY_ENGINE_OPTIONS"]["connect_args"] = {"sslmode": "require"}

app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 8 * 1024 * 1024  # 8MB

db = SQLAlchemy(app)

# -----------------------------
# Constants and helpers
# -----------------------------
CITIES = ["Lahore", "Karachi"]

STATUS = {
    "DRAFT": "Draft (Accounts)",
    "SUBMITTED_HR": "Submitted to HR",
    "REJECTED_BY_HR": "Rejected by HR (Back to Accounts)",
    "APPROVED_BY_HR": "Approved by HR (Pending Country Head)",
    "APPROVED_BY_CH": "Approved by Country Head (Final)",
    # kept for backward compatibility if any historical payroll exists
    "APPROVED_BY_CEO": "Approved by CEO (Final)"
}

def money(val):
    try:
        q = Decimal(val).quantize(Decimal("0.01"))
        s = f"{q:,.2f}"
        if s.endswith(".00"):
            s = s[:-3]
        else:
            s = s.rstrip("0").rstrip(".")
        return s
    except Exception:
        return "0"

app.jinja_env.filters["money"] = money

def now():
    return dt.datetime.utcnow()

def d(val, default=0):
    try:
        if val is None or val == "":
            return Decimal(default)
        return Decimal(str(val))
    except Exception:
        return Decimal(default)

def current_user():
    if "user_id" in session:
        return User.query.get(session["user_id"])
    return None

def login_required(f):
    @wraps(f)
    def _wrap(*args, **kwargs):
        if not current_user():
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return _wrap

def role_required(*roles):
    def deco(f):
        @wraps(f)
        def _wrap(*args, **kwargs):
            user = current_user()
            if not user:
                return redirect(url_for("login"))
            if user.role not in roles:
                flash("You do not have permission for that action.", "danger")
                return redirect(url_for("dashboard"))
            return f(*args, **kwargs)
        return _wrap
    return deco

def logo_url():
    return url_for("static", filename="logo.png")

# -----------------------------
# Models
# -----------------------------
class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(64), unique=True, index=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(32), nullable=False)
    signature_filename = db.Column(db.String(255))
    email = db.Column(db.String(255))

    def set_password(self, pwd):
        self.password_hash = generate_password_hash(pwd)

    def check_password(self, pwd):
        return check_password_hash(self.password_hash, pwd)

    def signature_url(self):
        if self.signature_filename:
            path = os.path.join(UPLOAD_DIR, self.signature_filename)
            if os.path.exists(path):
                return url_for("static", filename=f"signatures/{self.signature_filename}")
        user_path = os.path.join(UPLOAD_DIR, f"{self.username}.png")
        if os.path.exists(user_path):
            return url_for("static", filename=f"signatures/{self.username}.png")
        role_path = os.path.join(UPLOAD_DIR, f"{self.role}.png")
        if os.path.exists(role_path):
            return url_for("static", filename=f"signatures/{self.role}.png")
        return None

    def signature_path(self):
        if self.signature_filename:
            p = os.path.join(UPLOAD_DIR, self.signature_filename)
            if os.path.exists(p): return p
        p = os.path.join(UPLOAD_DIR, f"{self.username}.png")
        if os.path.exists(p): return p
        p = os.path.join(UPLOAD_DIR, f"{self.role}.png")
        if os.path.exists(p): return p
        return None

class Employee(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sr = db.Column(db.Integer, index=True)  # auto-assigned
    name = db.Column(db.String(128), nullable=False)
    designation = db.Column(db.String(128), nullable=False)
    date_of_joining = db.Column(db.Date, nullable=False)
    gross_salary = db.Column(db.Numeric(12, 2), nullable=False, default=0)
    tax = db.Column(db.Numeric(12, 2), nullable=False, default=0)
    city = db.Column(db.String(64), nullable=False, default="Lahore")
    is_active = db.Column(db.Boolean, nullable=False, default=True, server_default=db.text("true"))

class Payroll(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.Integer, nullable=False)
    year = db.Column(db.Integer, nullable=False)
    city = db.Column(db.String(64), nullable=False, default="Lahore")
    status = db.Column(db.String(64), nullable=False, default="DRAFT")
    created_by_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    created_at = db.Column(db.DateTime, default=now)
    updated_at = db.Column(db.DateTime, default=now, onupdate=now)

    accounts_signed_at = db.Column(db.DateTime)
    hr_signed_at = db.Column(db.DateTime)
    ch_signed_at = db.Column(db.DateTime)
    ceo_signed_at = db.Column(db.DateTime)
    hr_reject_reason = db.Column(db.Text)

    items = db.relationship("PayrollItem", backref="payroll", cascade="all,delete-orphan")

    def title(self):
        date_obj = dt.date(self.year, self.month, 1)
        city_up = (self.city or "Lahore").upper()
        return f"{city_up} SALARY SHEET (TOGETHER) - For the Month of {date_obj.strftime('%B-%Y')}"

class PayrollItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    payroll_id = db.Column(db.Integer, db.ForeignKey("payroll.id"), nullable=False)
    employee_id = db.Column(db.Integer, db.ForeignKey("employee.id"), nullable=False)

    # Inputs (editable by Accounts)
    gross_salary = db.Column(db.Numeric(12, 2), nullable=False, default=0)
    hours_absent_count = db.Column(db.Numeric(12, 2), default=0)
    day_absent_count = db.Column(db.Numeric(12, 2), default=0)
    mobile_deduction = db.Column(db.Numeric(12, 2), default=0)
    dispatch_return_deduction = db.Column(db.Numeric(12, 2), default=0)
    tax_deduction = db.Column(db.Numeric(12, 2), default=0)
    advance_loan_deduction = db.Column(db.Numeric(12, 2), default=0)
    last_month_salary = db.Column(db.Numeric(12, 2), default=0)
    remarks_accounts = db.Column(db.String(255))
    remarks_hr = db.Column(db.String(255))

    # Manual PF override (nullable numeric). If set (not NULL) it will be used instead of calculated 5%.
    pf_manual = db.Column(db.Numeric(12, 2), nullable=True)

    # Calculations cache
    basic = db.Column(db.Numeric(12, 2), default=0)
    house_rent = db.Column(db.Numeric(12, 2), default=0)
    utility = db.Column(db.Numeric(12, 2), default=0)
    net_payable = db.Column(db.Numeric(12, 2), default=0)
    pf_contribution = db.Column(db.Numeric(12, 2), default=0)
    per_day_salary = db.Column(db.Numeric(12, 4), default=0)
    per_hour_salary = db.Column(db.Numeric(12, 4), default=0)
    hours_absent_deduction = db.Column(db.Numeric(12, 2), default=0)
    day_absent_deduction = db.Column(db.Numeric(12, 2), default=0)
    net_paid = db.Column(db.Numeric(12, 2), default=0)
    final_net_paid = db.Column(db.Numeric(12, 2), default=0)

    employee = db.relationship("Employee")

    def recalc(self):
        gross = d(self.gross_salary)
        basic = (gross * Decimal("0.60")).quantize(Decimal("0.01"))
        house_rent = (gross * Decimal("0.30")).quantize(Decimal("0.01"))
        utility = (gross * Decimal("0.10")).quantize(Decimal("0.01"))
        net_payable = gross.quantize(Decimal("0.01"))

        # Calculated PF (5% of basic)
        pf_calc = (basic * Decimal("0.05")).quantize(Decimal("0.01"))

        # If a manual PF value was provided (not NULL), use it. Otherwise use the calculated value.
        if self.pf_manual is not None:
            pf = d(self.pf_manual)
        else:
            pf = pf_calc

        per_day = (gross / Decimal("30")).quantize(Decimal("0.0001"))
        per_hour = (per_day / Decimal("8.5")).quantize(Decimal("0.0001"))

        hours_abs = d(self.hours_absent_count)
        days_abs = d(self.day_absent_count)

        hours_abs_ded = (per_hour * hours_abs).quantize(Decimal("0.01"))
        day_abs_ded = (net_payable / Decimal("30") * days_abs).quantize(Decimal("0.01"))

        mobile_ded = d(self.mobile_deduction).quantize(Decimal("0.01"))
        dispatch_ded = d(self.dispatch_return_deduction).quantize(Decimal("0.01"))

        net_paid = (net_payable - pf - hours_abs_ded - day_abs_ded - mobile_ded - dispatch_ded).quantize(Decimal("0.01"))

        tax_ded = d(self.tax_deduction).quantize(Decimal("0.01"))
        loan_ded = d(self.advance_loan_deduction).quantize(Decimal("0.01"))

        final_net_paid = (net_paid - loan_ded - tax_ded).quantize(Decimal("0.01"))

        self.basic = basic
        self.house_rent = house_rent
        self.utility = utility
        self.net_payable = net_payable
        self.pf_contribution = pf
        self.per_day_salary = per_day
        self.per_hour_salary = per_hour
        self.hours_absent_deduction = hours_abs_ded
        self.day_absent_deduction = day_abs_ded
        self.net_paid = net_paid
        self.final_net_paid = final_net_paid

# -----------------------------
# Seed
# -----------------------------
def seed():
    if User.query.count() == 0:
        users = [
            ("superadmin", "admin123", "superadmin", "admin@example.com"),
            ("accounts", "password", "accounts", "accounts@example.com"),
            ("hr", "password", "hr", "hr@example.com"),
            ("countryhead", "password", "countryhead", "ch@example.com"),
            ("ceo", "password", "ceo", "ceo@example.com")
        ]
        for u, p, r, em in users:
            user = User(username=u, role=r, email=em)
            user.set_password(p)
            db.session.add(user)
        db.session.commit()

    if Employee.query.count() == 0:
        e1 = Employee(sr=1, name="Azeem Sarwar", designation="Design Manager",
                      date_of_joining=dt.date(2022, 5, 1), gross_salary=Decimal("250000"),
                      tax=Decimal("0"), city="Lahore", is_active=True)
        e2 = Employee(sr=2, name="Fahad Mehmood", designation="Manager Accounts",
                      date_of_joining=dt.date(2021, 1, 15), gross_salary=Decimal("220000"),
                      tax=Decimal("0"), city="Lahore", is_active=True)
        db.session.add_all([e1, e2])
        db.session.commit()

with app.app_context():
    db.create_all()
    seed()

# -----------------------------
# Totals helper
# -----------------------------
def compute_totals(items):
    totals = dict(
        basic=Decimal("0"), hr=Decimal("0"), util=Decimal("0"), gross=Decimal("0"),
        np=Decimal("0"), pf=Decimal("0"), perday=Decimal("0"), perhour=Decimal("0"),
        had=Decimal("0"), dad=Decimal("0"), net=Decimal("0"), tax=Decimal("0"),
        loan=Decimal("0"), lms=Decimal("0"), final=Decimal("0"),
        hours_cnt=Decimal("0"), days_cnt=Decimal("0"), mobile=Decimal("0"), dispatch=Decimal("0"),
    )
    for it in items:
        totals["basic"] += d(it.basic)
        totals["hr"] += d(it.house_rent)
        totals["util"] += d(it.utility)
        totals["gross"] += d(it.gross_salary)
        totals["np"] += d(it.net_payable)
        totals["pf"] += d(it.pf_contribution)
        totals["perday"] += d(it.per_day_salary)
        totals["perhour"] += d(it.per_hour_salary)
        totals["had"] += d(it.hours_absent_deduction)
        totals["dad"] += d(it.day_absent_deduction)
        totals["net"] += d(it.net_paid)
        totals["tax"] += d(it.tax_deduction)
        totals["loan"] += d(it.advance_loan_deduction)
        totals["lms"] += d(it.last_month_salary)
        totals["final"] += d(it.final_net_paid)
        totals["hours_cnt"] += d(it.hours_absent_count)
        totals["days_cnt"] += d(it.day_absent_count)
        totals["mobile"] += d(it.mobile_deduction)
        totals["dispatch"] += d(it.dispatch_return_deduction)
    return totals

# -----------------------------
# Templates (styling includes)
# -----------------------------
BASE_STYLE = """
<style>
:root{
  --bg:#f5f9ff; --card:#ffffff; --primary:#1aa3ff; --primary-2:#0b6ddb;
  --text:#0f172a; --muted:#6b7280; --ok:#10b981; --bad:#ef4444; --warn:#f59e0b;
  --border:#e5e7eb; --chip:#eef6ff; --chiptext:#0b6ddb;
  --shadow: 0 20px 50px rgba(16,24,40,0.08);
  --sr-w: 60px; --name-w: 240px; --desig-w: 200px; --doj-w: 150px;
}
*{box-sizing:border-box}
html,body{height:100%}
body{
  margin:0;
  background:radial-gradient(1200px 700px at 20% -10%, #e6f5ff 0, transparent 60%),
             radial-gradient(1200px 700px at 110% 110%, #eef9ff 0, transparent 60%),
             linear-gradient(180deg,#eef6ff, #f9fbff);
  font-family:Inter,system-ui,-apple-system,Segoe UI,Roboto,Helvetica,Arial,sans-serif;color:var(--text)
}
a{color:#0b6ddb;text-decoration:none}
a:hover{text-decoration:underline}
.container{max-width:1480px;margin:0 auto;padding:24px}
.app-topbar{display:grid;grid-template-columns:1fr auto 1fr;align-items:center;margin-bottom:10px}
.app-topbar .center{justify-self:center}
.app-topbar .center a{display:inline-flex;align-items:center;justify-content:center}
.app-topbar .center img{height:56px;width:auto;border-radius:10px;box-shadow:0 4px 12px rgba(2,6,23,.1)}
.app-topbar .right-row{justify-self=end;display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.app-topbar .who{color:#64748b;font-size:12px}
.hero{display:flex;justify-content:space-between;align-items:center;margin-bottom:14px}
.hero-title{font-weight:900;font-size:30px;letter-spacing:.2px}
.top-pill{background:#e7f3ff;color:#0b6ddb;border-radius:999px;padding:8px 12px;font-weight:800;box-shadow:0 6px 14px rgba(26,163,255,.18)}
.card{background:var(--card);border:1px solid var(--border);border-radius:22px;box-shadow:var(--shadow)}
.btn{appearance:none;border:none;border-radius:12px;background:var(--primary);color:#fff;padding:10px 16px;font-weight:800;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;white-space:nowrap;box-shadow:0 6px 14px rgba(26,163,255,.24)}
.btn:hover{background:var(--primary-2)}
.btn.secondary{background:#e2e8f0;color:#111827;box-shadow:none}
.btn.success{background:var(--ok)}
.btn.warn{background:var(--warn)}
.btn.danger{background:var(--bad)}
.btn.sm{padding:6px 10px;font-size:12px;border-radius:10px}
.btn-row{display:flex;gap:8px;align-items:center;justify-content:flex-end;flex-wrap:nowrap}
.badge{display:inline-flex;align-items:center;padding:4px 10px;border-radius:999px;background:var(--chip);color:var(--chiptext);font-weight:700;font-size:12px}
.table-wrap{border-radius:18px;border:1px solid var(--border);overflow:hidden;background:#fff}
.table-wrap.y-scroll{max-height:72vh;overflow:auto}
table{width:100%;border-collapse:separate;border-spacing:0;background:#fff;table-layout:auto}
table.salary{table-layout:fixed}
th,td{
  padding:12px 14px;border-bottom:1px solid var(--border);
  text-align:center;font-size:13px;line-height:1.25;
  white-space:nowrap; text-overflow:ellipsis; overflow:hidden;
  vertical-align:middle; position:relative;
}
thead th{
  white-space:normal; word-break:normal; overflow-wrap:anywhere;
  background:#f1f5fb; font-weight:900; color:#0f172a;
  border-bottom:2px solid #d7dfeb;
}
tfoot td{font-weight:800;background:#fcfcff;border-top:2px solid #d1d5db}
tfoot td, tfoot .num{ overflow:visible !important; text-overflow:initial !important; white-space:nowrap !important; }
.num{ text-align:center; font-variant-numeric:tabular-nums; white-space:nowrap !important; }
.wrapcol{white-space:normal !important; overflow-wrap:anywhere;}
.nowrap{white-space:nowrap !important}
tr.row-final td{ background:#ecfdf5 !important; }
tr.row-pending td{ background:#fff7ed !important; }
tr.row-rejected td{ background:#fee2e2 !important; }
.salary tbody tr:nth-child(odd){ background:#fafcff; }
.col-resize{position:absolute;right:0;top:0;height:100%;width:6px;cursor:col-resize;user-select:none}
.col-resize:hover{background:rgba(15,23,42,0.08)}
input:not([type="checkbox"]):not([type="radio"]), select, textarea {
  width:100%;padding:10px 12px;border:1px solid var(--border);border-radius:12px;
  background:#fff;box-shadow:0 1px 0 rgba(2,6,23,0.03) inset, 0 1px 2px rgba(2,6,23,0.04);
  transition:border .15s, box-shadow .15s; font-size:14px; text-align:center;
}
input:focus, select:focus, textarea:focus{border-color:#93c5fd; outline:none; box-shadow:0 0 0 3px rgba(147,197,253,.35)}
label{font-size:12px;color:#475569;font-weight:700;margin-bottom:6px;display:block}
.grid{display:grid;gap:18px}
.grid-2{grid-template-columns:1fr 1fr}
.grid-3{grid-template-columns:repeat(3,1fr)}
.flex{display:flex;gap:12px;align-items:center}
.right{justify-content:flex-end}
.flash{
  padding:12px 14px;border-radius:10px;margin:12px 0;
  transition: opacity .3s ease, max-height .3s ease, margin .3s ease, padding .3s ease, border-width .3s ease;
}
.flash.info{background:#eff6ff;color:#0b6ddb}
.flash.danger{background:#fee2e2;color:#991b1b}
.flash.success{background:#ecfdf5;color:#065f46}
.fade-out{opacity:0 !important; max-height:0 !important; margin:0 !important; padding:0 !important; border-width:0 !important}
.small{font-size:12px;color:#6b7280}
.mono{font-family:ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace;}
.signature-area{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-top:8px}
.sig-box{border:1px solid var(--border);border-radius:12px;padding:8px;height:110px;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;background:#fff}
.sig-img{height:45px;object-fit:contain;margin-bottom:6px;opacity:0.95}
.sig-label{font-size:10px;color:#111;text-align:center}
.status-stripe{padding:10px 12px;border-radius:12px;border:1px dashed var(--border);background:#f7fbff;margin:10px 0;display:flex;align-items:center;gap:10px}
.stat-cards{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin:12px 0 18px}
.stat{background:#fff;border:1px solid var(--border);border-radius:16px;padding:18px;box-shadow:0 10px 24px rgba(16,24,40,.06)}
.stat .k{font-size:12px;color:#64748b}
.stat .v{font-weight:900;font-size:24px}
.salary-full { margin-left: calc(50% - 50vw); margin-right: calc(50% - 50vw); padding-left:24px; padding-right:24px; }
.salary thead th { position: sticky; top: 0; z-index: 6; }
.salary .freeze-1, .salary .freeze-2, .salary .freeze-3 { position: sticky; background:#fff; }
.salary thead .freeze-1, .salary thead .freeze-2, .salary thead .freeze-3 { background:#eef4ff; z-index: 9; }
.salary .freeze-1 { left: 0; z-index: 5; min-width: var(--sr-w); }
.salary .freeze-2 { left: var(--sr-w); z-index: 4; min-width: var(--name-w); }
.salary .freeze-3 { left: calc(var(--sr-w) + var(--name-w)); z-index: 3; min-width: var(--desig-w); }
@media print {
  .btn, .top-pill, .flash, .stat-cards, .hero .btn, .status-stripe a, .app-topbar { display:none !important; }
  body { background:#fff; }
  .container { max-width:none; padding:0; }
  .salary-full { margin:0; padding:0; }
  th { background:#f4f4f4 !important; -webkit-print-color-adjust:exact; print-color-adjust:exact; }
}
</style>
<script>
(function(){
  function run(){
    document.querySelectorAll('.flash, .login-alert').forEach(el=>{
      setTimeout(()=>{ 
        el.classList.add('fade-out');
        el.addEventListener('transitionend', ()=>el.remove(), { once:true });
      }, 2000);
    });
  }
  document.readyState !== 'loading' ? run() : document.addEventListener('DOMContentLoaded', run);
})();
</script>
"""


TOPBAR = """
<div class="app-topbar" style="display:flex;align-items:center;justify-content:space-between;width:100%;">
  
  <!-- Left side -->
  <div class="left-row" style="display:flex;align-items:center;gap:8px;flex:1;justify-content:flex-start;">
    <a class="btn secondary sm" href="{{url_for('profile')}}">Manage User</a>
    <a class="btn secondary sm" href="{{url_for('logout')}}">Logout</a>
    {% if payroll is defined %}
      <span class="badge" title="Payroll Status">{{STATUS[payroll.status]}}</span>
    {% endif %}
  </div>
  
  <!-- Center logo -->
  <div class="center" style="flex:1;display:flex;justify-content:center;">
    <a href="{{url_for('dashboard')}}" title="Go to Dashboard">
      <img src="{{logo_url}}" alt="logo" style="max-height:70px;">
    </a>
  </div>
  
  <!-- Right side -->
  <div class="right-row" style="display:flex;align-items:center;gap:8px;flex:1;justify-content:flex-end;">
    <span class="who mono">{{user.username}} ({{user.role}})</span>
    {% if user.role == 'superadmin' %}
      <a class="btn secondary sm" href="{{url_for('admin_users')}}">Users</a>
    {% endif %}
    <a class="btn secondary sm" href="{{url_for('dashboard')}}">Back</a>
    
  </div>
</div>
"""
LOGIN_TEMPLATE = BASE_STYLE + """
<style>
/* Stage with exact blue gradient + low-poly texture overlay */
.lp-stage{
  min-height:100vh; display:flex; align-items:center; justify-content:center;
  padding:28px;
  background:
    linear-gradient(135deg, #58a9ff 0%, #2c85e6 30%, #1470d9 55%, #0e63cc 72%, #0b57bb 86%, #0a4faa 100%);
  position:relative; overflow:hidden;
}
.lp-stage:before{
  content:""; position:absolute; inset:0; pointer-events:none; opacity:.26;
  background-image:url("data:image/svg+xml;utf8,\
<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 1600 900'>\
  <g fill='%23ffffff'>\
    <polygon opacity='0.20' points='0,0 520,0 320,260'/>\
    <polygon opacity='0.16' points='520,0 980,0 760,280'/>\
    <polygon opacity='0.14' points='980,0 1600,0 1240,260'/>\
    <polygon opacity='0.18' points='0,0 0,420 320,260'/>\
    <polygon opacity='0.12' points='0,420 300,600 320,260'/>\
    <polygon opacity='0.18' points='320,260 760,280 540,540'/>\
    <polygon opacity='0.14' points='760,280 1240,260 980,520'/>\
    <polygon opacity='0.12' points='1240,260 1600,0 1600,360'/>\
    <polygon opacity='0.20' points='540,540 980,520 800,860'/>\
    <polygon opacity='0.14' points='300,600 540,540 420,860'/>\
    <polygon opacity='0.16' points='980,520 1420,620 1140,900'/>\
  </g>\
</svg>");
  background-size:cover; background-position:center;
}

/* Three-column layout: left brand, center divider, right form */
.lp-wrap{
  z-index:1; width:min(1200px, 96vw);
  display:grid; grid-template-columns:1fr 1px 1fr; gap:36px; align-items:center;
}

/* Left brand block */
.lp-left{ color:#eaf3ff; padding:12px 8px; }
.lp-brand{
  display:flex; align-items:center; gap:12px; margin-bottom:14px; color:#fff;
  font-weight:800; letter-spacing:.5px;
}
.lp-brand .logo-dot{ width:12px; height:12px; border-radius:50%; background:#fff; box-shadow:0 0 0 6px rgba(255,255,255,.16) inset; }
.lp-left h1{ margin:0 0 6px 0; font-weight:900; font-size:30px; letter-spacing:1px; }
.lp-left .sub{ font-weight:700; font-size:12px; opacity:.92; margin-bottom:8px; letter-spacing:.4px; text-transform:uppercase; }
.lp-left .copy{ max-width:460px; font-size:12.5px; line-height:1.75; opacity:.92; }

/* Divider (no layout change; logo and credit added via pseudo-elements) */
.lp-divider{
  width:1px;
  background:linear-gradient(180deg, rgba(255,255,255,.0), rgba(255,255,255,.7), rgba(255,255,255,.0));
  height:380px; justify-self:center;
  position:relative; /* anchor for logo above and credit below */
}
/* Logo above the divider */
.lp-divider::before{
  content:"";
  position:absolute; bottom:100%; left:50%; transform:translate(-50%, -14px);
  width:200px; height:100px;
  background-image:url("{{ url_for('static', filename='logo.png') }}");
  background-repeat:no-repeat; background-position:center; background-size:contain;
  pointer-events:none;
}
/* Credit line below the divider (unchanged) */
.lp-divider::after{
  content:"This Software is Designed & Developed by Muneeb.";
  position:absolute; top:100%; left:50%; transform:translate(-50%, 10px);
  color:#ffffff; font-weight:800; font-size:13px; white-space:nowrap;
  text-shadow:0 1px 2px rgba(0,0,0,.25); pointer-events:none;
}

/* Right login card area */
.lp-right{ display:flex; justify-content:center; }
.sign-card{
  width:360px; background:rgba(255,255,255,.12); border:1px solid rgba(255,255,255,.28);
  backdrop-filter: blur(6px);
  border-radius:16px; padding:18px 18px 14px 18px; color:#fff;
  box-shadow:0 16px 40px rgba(4,29,75,.25);
}
.sign-head{ display:flex; align-items:center; gap:10px; margin-bottom:12px; }
.sign-icon{
  width:34px; height:34px; display:inline-block;
  background-image:url("data:image/svg+xml;utf8,\
<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' fill='none' stroke='%23ffffff' stroke-width='3'>\
  <circle cx='22' cy='22' r='8'/><path d='M7 50c2-8 10-12 15-12s13 4 15 12'/>\
  <circle cx='46' cy='20' r='6'/><path d='M35 46c2-6 8-9 12-9 3 0 8 2 10 7'/>\
</svg>");
  background-size:contain; background-repeat:no-repeat; background-position:center;
}
.sign-title{ font-size:20px; font-weight:900; }
.sign-sub{ font-size:12px; opacity:.85; }

/* Fields (visible text + left alignment) */
.field{ margin-top:10px; position:relative; }
.lp-stage .input{
  width:100%; padding:12px 12px 12px 38px; border-radius:12px;
  border:1px solid rgba(255,255,255,.35);
  background:rgba(255,255,255,.96) !important;
  color:#0b2b57 !important; -webkit-text-fill-color:#0b2b57 !important;
  caret-color:#0b2b57; text-align:left !important; text-shadow:none !important;
}
.lp-stage .input::placeholder{ color:#5f7aa6; opacity:.95; }
.lp-stage .input:focus{ outline:none; border-color:#ffffff; box-shadow:0 0 0 3px rgba(255,255,255,.35); background:#ffffff !important; }

.ico{
  position:absolute; right:10px; top:50%; transform:translateY(-50%);
  width:18px; height:18px; opacity:.95; pointer-events:none; background-size:contain; background-repeat:no-repeat; background-position:center;
}
.ico.user{ background-image:url("data:image/svg+xml;utf8,\
<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23ffffff' stroke-width='2'>\
  <circle cx='12' cy='8' r='4'/><path d='M4 20c2-4 6-6 8-6s6 2 8 6'/></svg>"); }
.ico.lock{ background-image:url("data:image/svg+xml;utf8,\
<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23ffffff' stroke-width='2'>\
  <rect x='4' y='10' width='16' height='10' rx='2'/><path d='M8 10V7a4 4 0 0 1 8 0v3'/></svg>"); }

/* Row under fields */
.row{
  display:flex; align-items:center; justify-content:space-between; gap:10px;
  margin:10px 0 12px; font-size:12px; color:#fff;
}
.row label{ display:flex; align-items:center; gap:6px; cursor:pointer; }
.row a{ color:#fff; opacity:.95; text-decoration:none; font-weight:700; }
.row a:hover{ text-decoration:underline; }

/* Login button */
.btn-login{
  width:100%; padding:12px 16px; border:none; border-radius:12px;
  color:#fff; font-weight:900; letter-spacing:.3px; font-size:14px; cursor:pointer;
  background:linear-gradient(90deg, rgba(255,255,255,.18), rgba(255,255,255,.08));
  border:1px solid rgba(255,255,255,.35);
}
.btn-login:hover{ filter:brightness(1.05); }

/* Messages */
.login-alert{ background:rgba(255,255,255,.2); color:#001a3a; border-radius:10px; padding:8px 10px; margin:8px 0; backdrop-filter: blur(2px); }
.flash{ background:rgba(255,255,255,.2); color:#001a3a; border-radius:10px; padding:8px 10px; margin:8px 0; }

/* Smooth auto-hide animation */
.login-alert, .flash{ transition: opacity .35s ease, transform .35s ease, max-height .35s ease, margin .35s ease, padding .35s ease, border-width .35s ease; }
.fade-out{ opacity:0 !important; transform: translateY(-6px); max-height:0 !important; margin:0 !important; padding:0 !important; border-width:0 !important; }

/* Responsiveness */
@media (max-width: 980px){
  .lp-wrap{ grid-template-columns:1fr; gap:20px; }
  .lp-divider{ display:none; }
}
</style>

<div class="lp-stage">
  <div class="lp-wrap">
    <!-- Left brand area -->
    <div class="lp-left">
      <div class="lp-brand">
        <span class="logo-dot"></span>
        <div>MT Development Studio</div>
      </div>
      <h1>Payroll Software</h1>
      <span class="logo-dot"></span>
      <div class="copy">
        Designed and developed for TOGETHER.
      </div>
    </div>

    <!-- Divider (logo appears above via ::before; credit below via ::after) -->
    <div class="lp-divider"></div>

    <!-- Right login card -->
    <div class="lp-right">
      <form class="sign-card" method="post">
        <div class="sign-head">
          <span class="sign-icon"></span>
          <div>
            <div class="sign-title">Sign in</div>
            <div class="sign-sub">Enter your credentials to continue</div>
          </div>
        </div>

        {% if message %}<div class="login-alert">{{message}}</div>{% endif %}
        {% for cat,msg in get_flashed_messages(with_categories=true) %}
          <div class="flash {{cat}}">{{msg}}</div>
        {% endfor %}

        <div class="field">
          <span class="ico user"></span>
          <input class="input" type="text" name="username" placeholder="Username" autocomplete="username" required>
        </div>

        <div class="field">
          <span class="ico lock"></span>
          <input class="input" id="pw" type="password" name="password" placeholder="Password" autocomplete="current-password" required>
        </div>

        <div class="row">
        </div>

        <button class="btn-login" type="submit">LOGIN</button>
      </form>
    </div>
  </div>
</div>

<script>
(function(){
  // Auto-hide logout/flash notifications after 2 seconds
  function hide(el){
    if (!el) return;
    el.classList.add('fade-out');
    el.addEventListener('transitionend', function(){ try{ el.remove(); }catch(e){} }, {once:true});
  }
  const notices = document.querySelectorAll('.login-alert, .flash');
  if (notices.length){
    setTimeout(function(){ notices.forEach(hide); }, 2000);
  }
})();
</script>
"""

DASHBOARD_TEMPLATE = BASE_STYLE + """
<div class="container wide">
  """ + TOPBAR + """
  <style>
    body {
      background: linear-gradient(135deg, #f8fafc, #eef2f7);
      font-family: 'Inter', 'Segoe UI', sans-serif;
      color:#0f172a;
    }

    /* Hero */
    .hero {
      margin: 28px 0 20px;
      text-align:left;
    }
    .hero-title {
      font-size: 30px;
      font-weight: 700;
      color:#0f172a;
    }
    .top-pill {
      margin-top: 10px;
      display:inline-block;
      background: linear-gradient(135deg,#3b82f6,#2563eb);
      color:#fff;
      padding:6px 16px;
      border-radius:999px;
      font-size:14px;
      font-weight:500;
      box-shadow:0 3px 8px rgba(37,99,235,.3);
    }

    /* Stat cards container */
    .stat-cards{
      display:flex !important;
      flex-wrap:wrap !important; /* responsive */
      gap:16px;
      margin:24px 0 32px;
    }
    .stat-cards .stat{
      flex:1 1 220px;
      min-width:200px;
      padding:20px !important;
      border-radius:18px;
      background:linear-gradient(135deg,#ffffff,#f1f5f9);
      box-shadow:0 8px 20px rgba(0,0,0,.06);
      transition:all .3s ease;
      position:relative;
      overflow:hidden;
    }
    .stat::before {
      content:"";
      position:absolute;
      top:-50%;
      right:-50%;
      width:200%;
      height:200%;
      background: radial-gradient(circle at center, rgba(59,130,246,.08), transparent 70%);
      transform:rotate(25deg);
    }
    .stat.link { text-decoration:none; color:inherit; }
    .stat.link:hover{ 
      transform:translateY(-6px) scale(1.02); 
      box-shadow:0 16px 36px rgba(0,0,0,.12);
      background:linear-gradient(135deg,#f8fafc,#e2e8f0);
    }
    .stat-cards .stat .k{ 
      font-size:12px !important; 
      font-weight:600;
      text-transform:uppercase;
      color:#475569;
      margin-bottom:6px;
      letter-spacing:.6px;
    }
    .stat-cards .stat .v{ 
      font-size:26px !important; 
      font-weight:700;
      color:#1e293b;
    }
    .stat .v.mono{ font-feature-settings:"tnum"; }
    .stat .small {
      font-size:13px;
      color:#64748b;
      margin-top:6px;
    }

    /* Cards */
    .card {
      border-radius:20px;
      background:#fff;
      box-shadow:0 6px 20px rgba(0,0,0,.08);
      transition:transform .2s ease, box-shadow .2s ease;
    }
    .card:hover {
      transform:translateY(-3px);
      box-shadow:0 10px 24px rgba(0,0,0,.12);
    }

    h2 {
      font-size:20px;
      font-weight:600;
      color:#1e293b;
      margin:0;
    }

    /* Tables */
    table {
      width:100%;
      border-collapse:collapse;
      font-size:14px;
    }
    thead th {
      text-align:left;
      padding:12px 14px;
      background:#f1f5f9;
      font-weight:600;
      color:#334155;
      border-bottom:2px solid #e2e8f0;
    }
    tbody td {
      text-align:left;   /* ✅ left-align all body values */
      padding:12px 14px;
      border-bottom:1px solid #e2e8f0;
      color:#0f172a;
    }
    tr:hover td {
      background:#f8fafc;
    }
    .actions {
      text-align:right;  /* ✅ keeps Action column on the right */
    }

    /* Status highlights */
    .row-final td { background: #ecfdf5; }
    .row-pending td { background: #fefce8; }
    .row-rejected td { background: #fef2f2; }

    /* City group header row */
    tr.city-group td {
      background:#e2e8f0;
      color:#334155;
      font-weight:700;
    }

    /* Buttons */
    .btn {
      border-radius:10px;
      padding:7px 16px;
      font-size:14px;
      font-weight:500;
      transition:all .2s ease;
    }
    .btn:hover {
      transform: translateY(-2px);
      box-shadow:0 4px 12px rgba(0,0,0,.12);
    }
    .btn.danger { background:#ef4444; color:#fff; }
    .btn.secondary { background:#e2e8f0; color:#1e293b; }
    .btn.sm { font-size:13px; padding:5px 12px; }
  </style>

  <div class="hero">
    <div class="hero-title">Dashboard</div>
    <div class="top-pill">Logged in as: <span class="mono">{{user.username}}</span> ({{user.role}})</div>
  </div>

  <div class="stat-cards">
    <div class="stat"><div class="k">👤 Employees</div><div class="v">{{counts.employees}}</div></div>
    <div class="stat"><div class="k">💰 Payrolls</div><div class="v">{{counts.payrolls}}</div></div>
    <div class="stat"><div class="k">⏳ Pending HR</div><div class="v">{{counts.pending_hr}}</div></div>
    <div class="stat"><div class="k">✅ Finalized</div><div class="v">{{counts.finalized}}</div></div>

    {% for m in month_finals %}
      <a class="stat link" href="{{url_for('payroll_detail', pid=m.pid)}}" title="Open {{m.city}} {{m.label}}">
        <div class="k">This Month Total — {{m.city}}</div>
        <div class="v mono">{{m.total|money}}</div>
        <div class="small">{{m.label}}</div>
      </a>
    {% endfor %}
  </div>

  <div class="grid grid-2">
    <!-- Payrolls -->
    <div class="card" style="padding:20px;">
      <div class="flex" style="justify-content:space-between;align-items:center">
        <h2>Payrolls</h2>
        {% if user.role in ["accounts","superadmin"] %}
        <form action="{{url_for('new_payroll')}}" method="post" class="flex" style="gap:10px;align-items:center">
          <select name="month" required>
            {% for m in range(1,13) %}
            <option value="{{m}}" {% if m==now.month %}selected{% endif %}>{{m}} - {{ (now.replace(month=m)).strftime("%B") }}</option>
            {% endfor %}
          </select>
          <select name="year" required>
            {% for y in range(now.year-1, now.year+3) %}
            <option value="{{y}}" {% if y==now.year %}selected{% endif %}>{{y}}</option>
            {% endfor %}
          </select>
          <select name="city" required>
            {% for c in CITIES %}
              <option value="{{c}}">{{c}}</option>
            {% endfor %}
          </select>
          <!-- Optional: single employee -->
          <select name="employee_id" title="Optional: create for a single employee">
            <option value="">All employees (by city)</option>
            {% for e in employees if e.is_active %}
              <option value="{{e.id}}">{{e.sr}} — {{e.name}} ({{e.city}})</option>
            {% endfor %}
          </select>
          <button class="btn">Create</button>
        </form>
        {% endif %}
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr><th>ID</th><th>Month</th><th>Status</th><th class="actions">Action</th></tr>
          </thead>
          <tbody>
            {% for p in payrolls %}
            {% set row_class = 'row-final' if p.status=='APPROVED_BY_CH' else ('row-pending' if p.status in ['SUBMITTED_HR','APPROVED_BY_HR'] else ('row-rejected' if p.status=='REJECTED_BY_HR' else '')) %}
            <tr class="{{row_class}}">
              <td class="mono">{{p.id}}</td>
              <td>{{("%02d" % p.month)}}/{{p.year}} — {{p.city}}</td>
              <td>{{STATUS[p.status]}}</td>
              <td class="actions">
                <div class="btn-row">
                  <a class="btn secondary sm" href="{{url_for('payroll_detail', pid=p.id)}}">Open</a>
                  {% if user.role in ["accounts","superadmin"] and p.status == "DRAFT" %}
                  <form method="post" action="{{url_for('payroll_discard', pid=p.id)}}" style="display:inline" onsubmit="return confirm('Discard this draft payroll?');">
                    <button class="btn danger sm">Discard</button>
                  </form>
                  {% endif %}
                  {% if user.role == "superadmin" %}
                  <form method="post" action="{{url_for('payroll_delete', pid=p.id)}}" style="display:inline-flex;gap:8px;align-items:center" onsubmit="return confirm('Delete this payroll permanently? This cannot be undone.');">
                    <input type="password" name="password" placeholder="Password" required style="flex:0 0 auto;width:14ch">
                    <button class="btn danger sm">Delete</button>
                  </form>
                  {% endif %}
                </div>
              </td>
            </tr>
            {% else %}
            <tr><td colspan="4">No payrolls yet.</td></tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
    </div>

    <!-- Employees -->
    {% if user.role != 'ceo' %}
    <div class="card" style="padding:20px;">
      <div class="flex" style="justify-content:space-between;align-items:center">
        <h2>Employees</h2>
        {% if user.role in ["accounts","superadmin"] %}
          <a class="btn" href="{{url_for('employees')}}">Manage</a>
        {% endif %}
      </div>
      <div class="table-wrap y-scroll" style="max-height:50vh;">
        <table>
          <thead>
            <tr><th>Name</th><th>Designation</th><th>Joined</th></tr>
          </thead>
          <tbody>
            {% for g in employees|sort(attribute='city')|groupby('city') %}
              <tr class="city-group">
                <td colspan="3">{{ g.grouper }} ({{ g.list|length }})</td>
              </tr>
              {% for e in g.list|sort(attribute='date_of_joining') %}
                <tr>
                  <td class="nowrap">{{e.name}}</td>
                  <td class="nowrap">{{e.designation}}</td>
                  <td>{{e.date_of_joining}}</td>
                </tr>
              {% endfor %}
            {% else %}
              <tr><td colspan="3">No employees yet.</td></tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
    </div>
    {% endif %}
  </div>
</div>
"""


EMPLOYEES_TEMPLATE = BASE_STYLE + """
<div class="container wide">
  """ + TOPBAR + """
  <div class="flex" style="justify-content:space-between;align-items:center">
    <h2>Employees</h2>
    <form method="get" action="{{url_for('employees')}}" class="flex" style="gap:8px;align-items:center">
      <input type="text" name="q" placeholder="Search name or designation" value="{{q or ''}}" style="min-width:280px;text-align:left">
      <button class="btn secondary">Search</button>
      {% if q %}<a class="btn secondary" href="{{url_for('employees')}}">Clear</a>{% endif %}
    </form>
  </div>
  {% for cat,msg in get_flashed_messages(with_categories=true) %}
    <div class="flash {{cat}}">{{msg}}</div>
  {% endfor %}
  <div class="grid grid-2">
    <div class="card" style="padding:20px;">
      <h3 style="margin-top:0">Add Employee</h3>
      {% if user.role not in ["accounts","superadmin"] %}
        <div class="flash danger">Only Accounts or Super Admin can add employees.</div>
      {% else %}
      <form method="post" action="{{url_for('employees_add')}}">
        <div class="grid grid-2">
          <div><label>Name</label><input type="text" name="name" placeholder="Full name" required></div>
          <div><label>Designation</label><input type="text" name="designation" placeholder="e.g. Manager Accounts" required></div>
          <div><label>Date of Joining</label><input type="date" name="doj" placeholder="dd/mm/yyyy" required></div>
          <div><label>City</label>
            <select name="city" required>
              {% for c in CITIES %}
                <option value="{{c}}">{{c}}</option>
              {% endfor %}
            </select>
          </div>
          <div><label>Gross Salary</label><input type="number" step="0.01" name="gross" placeholder="0.00" required></div>
          <div><label>Tax (default)</label><input type="number" step="0.01" name="tax" placeholder="0.00" value="0"></div>
        </div>
        <div style="margin-top:14px"><button class="btn">Add</button></div>
      </form>
      <hr style="border:none;border-top:1px dashed #e5e7eb;margin:16px 0">
      <h3>Bulk Upload (Excel)</h3>
      <form method="post" action="{{url_for('employees_import_excel')}}" enctype="multipart/form-data">
        <div class="grid grid-2">
          <div><label>Select .xlsx file</label><input type="file" name="file" accept=".xlsx" required></div>
          <div><label>Default City (if empty)</label>
            <select name="default_city">
              {% for c in CITIES %}<option value="{{c}}">{{c}}</option>{% endfor %}
            </select>
          </div>
        </div>
        <div class="small" style="margin-top:6px;">
          Expected columns (case-insensitive): Name, Designation, Date of Joining, Gross Salary, Tax, City
        </div>
        <div style="margin-top:10px;"><button class="btn">Upload</button></div>
      </form>
      {% endif %}
    </div>
    <div class="card" style="padding:18px;">
      <div class="table-wrap">
        <table>
          <thead><tr><th>SR</th><th>Name</th><th>Designation</th><th>Joined</th><th>City</th><th>Gross</th><th>Tax</th><th>Status</th><th class="actions">Actions</th></tr></thead>
          <tbody>
            {% for e in employees %}
            <tr>
              <td>{{e.sr}}</td>
              <td class="nowrap">{{e.name}}</td>
              <td class="nowrap">{{e.designation}}</td>
              <td>{{e.date_of_joining}}</td>
              <td class="nowrap">{{e.city}}</td>
              <td class="num">{{e.gross_salary|money}}</td>
              <td class="num">{{e.tax|money}}</td>
              <td>
                {% if e.is_active %}
                  <span class="badge">Active</span>
                {% else %}
                  <span class="badge" style="background:#fee2e2;color:#b91c1c;">Offline</span>
                {% endif %}
              </td>
              <td class="actions">
                {% if user.role in ["accounts","superadmin"] %}
                  <div class="btn-row">
                    <a class="btn secondary sm" href="{{url_for('employees_edit', eid=e.id)}}">Edit</a>
                    <form method="post" action="{{url_for('employees_toggle_active', eid=e.id)}}" style="display:inline">
                      {% if e.is_active %}
                        <button class="btn warn sm" title="Set Offline">Offline</button>
                      {% else %}
                        <button class="btn success sm" title="Set Active">Activate</button>
                      {% endif %}
                    </form>
                    <form method="post" action="{{url_for('employees_delete', eid=e.id)}}" style="display:inline" onsubmit="return confirm('Delete this employee?');">
                      <button class="btn danger sm">Delete</button>
                    </form>
                  </div>
                {% else %}
                  -
                {% endif %}
              </td>
            </tr>
            {% else %}
              <tr><td colspan="9">No employees.</td></tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
    </div>
  </div>
</div>
"""

EMPLOYEE_EDIT_TEMPLATE = BASE_STYLE + """
<div class="container wide">
  """ + TOPBAR + """
  <div class="flex" style="justify-content:space-between;align-items:center">
    <h2>Edit Employee</h2>
    <div></div>
  </div>
  {% for cat,msg in get_flashed_messages(with_categories=true) %}
    <div class="flash {{cat}}">{{msg}}</div>
  {% endfor %}
  <div class="card" style="padding:20px;">
    <form method="post">
      <div class="grid grid-3">
        <div><label>Name</label><input type="text" name="name" value="{{e.name}}" required></div>
        <div><label>Designation</label><input type="text" name="designation" value="{{e.designation}}" required></div>
        <div><label>Date of Joining</label><input type="date" name="doj" value="{{e.date_of_joining}}" required></div>
        <div><label>City</label>
          <select name="city" required>
            {% for c in CITIES %}
              <option value="{{c}}" {% if e.city==c %}selected{% endif %}>{{c}}</option>
            {% endfor %}
          </select>
        </div>
        <div><label>Gross Salary</label><input type="number" step="0.01" name="gross" value="{{e.gross_salary}}" required></div>
        <div><label>Tax (default)</label><input type="number" step="0.01" name="tax" value="{{e.tax}}" required></div>
      </div>
      <div class="flex right" style="margin-top:14px;">
        <button class="btn">Save Changes</button>
      </div>
    </form>
  </div>
</div>
"""

PROFILE_TEMPLATE = BASE_STYLE + """
<div class="container wide">
  """ + TOPBAR + """
  <div class="flex" style="justify-content:space-between">
    <h2>Profile</h2>
    <div></div>
  </div>
  {% for cat,msg in get_flashed_messages(with_categories=true) %}
    <div class="flash {{cat}}">{{msg}}</div>
  {% endfor %}
  <div class="grid grid-2">
    <div class="card" style="padding:18px;">
      <h3>Account</h3>
      <form method="post" action="{{url_for('update_account')}}">
        <div class="grid grid-2">
          <div><label>Username</label><input type="text" name="username" value="{{user.username}}" required></div>
          <div><label>Email</label><input type="email" name="email" value="{{user.email or ''}}" placeholder="you@example.com"></div>
        </div>
        <div style="margin-top:10px;"><button class="btn">Save Account Info</button></div>
      </form>
      <form method="post" action="{{url_for('change_password')}}">
        <h4 style="margin-top:18px">Change Password</h4>
        <div class="grid grid-2">
          <div><label>Current Password</label><input type="password" name="cur" required></div>
          <div><label>New Password</label><input type="password" name="new" required></div>
        </div>
        <div style="margin-top:10px;"><button class="btn">Update Password</button></div>
      </form>
    </div>
    <div class="card" style="padding:18px;">
      <h3>Digital Signature</h3>
      {% if user.signature_url() %}
        <div><img class="sig-img" src="{{user.signature_url()}}"></div>
      {% else %}
        <div class="small">Place a PNG in static/signatures named {{user.username}}.png or {{user.role}}.png</div>
      {% endif %}
      <form method="post" enctype="multipart/form-data" action="{{url_for('upload_signature')}}">
        <div style="margin-top:8px;"><label>Upload PNG</label><input type="file" name="file" accept="image/png"></div>
        <div style="margin-top:10px;"><button class="btn">Upload</button></div>
      </form>
      <div class="small" style="margin-top:8px;">Max size 4MB. Transparent PNG recommended.</div>
    </div>
  </div>
</div>
"""

USERS_TEMPLATE = BASE_STYLE + """
<div class="container wide">
  """ + TOPBAR + """
  <style>
    .users-card{ padding:18px; }
    .users-table thead th{
      white-space:nowrap !important;
      word-break:keep-all !important;
      overflow-wrap:normal !important;
      background:#eaf2ff;
    }
    .users-table input, .users-table select{ width:100%; text-align:left; }
    .users-table col.c-id{ width:60px; }
    .users-table col.c-user{ width:260px; min-width:220px; }
    .users-table col.c-email{ width:320px; min-width:280px; }
    .users-table col.c-role{ width:160px; min-width:140px; }
    .users-table col.c-update{ width:120px; }
    .users-table col.c-reset{ width:240px; min-width:220px; }
  </style>

  <div class="hero">
    <div class="hero-title">Users</div>
    <div class="top-pill">Manage system users</div>
  </div>

  {% for cat,msg in get_flashed_messages(with_categories=true) %}
    <div class="flash {{cat}}">{{msg}}</div>
  {% endfor %}

  <div class="grid grid-2">
    <div class="card users-card">
      <h3 style="margin:0 0 10px 0;">Add New User</h3>
      <form method="post" action="{{url_for('admin_users_add')}}">
        <div class="grid grid-2">
          <div><label>Username</label><input type="text" name="username" required></div>
          <div><label>Email</label><input type="email" name="email" placeholder="user@example.com"></div>
          <div>
            <label>Role</label>
            <select name="role" required>
              {% for r in roles %}
                <option value="{{r}}">{{r}}</option>
              {% endfor %}
            </select>
          </div>
          <div><label>Password</label><input type="password" name="password" required></div>
        </div>
        <div style="margin-top:10px;"><button class="btn">Create User</button></div>
      </form>
    </div>

    <div class="card users-card">
      <h3 style="margin:0 0 10px 0;">All Users</h3>
      <div class="table-wrap">
        <table class="users-table">
          <colgroup><col class="c-id"><col class="c-user"><col class="c-email"><col class="c-role"><col class="c-update"><col class="c-reset"></colgroup>
          <thead>
            <tr><th>ID</th><th>Username</th><th>Email</th><th>Role</th><th>Update</th><th>Reset Password</th></tr>
          </thead>
          <tbody>
            {% for u in users %}
            <tr>
              <td class="mono">{{u.id}}</td>
              <td><input type="text" name="username" value="{{u.username}}" required form="up-{{u.id}}"></td>
              <td><input type="email" name="email" value="{{u.email or ''}}" placeholder="user@example.com" form="up-{{u.id}}"></td>
              <td>
                <select name="role" required form="up-{{u.id}}">
                  {% for r in roles %}<option value="{{r}}" {% if u.role==r %}selected{% endif %}>{{r}}</option>{% endfor %}
                </select>
              </td>
              <td>
                <form id="up-{{u.id}}" method="post" action="{{url_for('admin_users_update', uid=u.id)}}">
                  <button class="btn sm">Save</button>
                </form>
              </td>
              <td>
                <form method="post" action="{{url_for('admin_users_reset_password', uid=u.id)}}">
                  <div class="grid" style="grid-template-columns:1fr auto; gap:8px;">
                    <input type="password" name="new_password" placeholder="New password" required>
                    <button class="btn warn sm">Reset</button>
                  </div>
                </form>
              </td>
            </tr>
            {% else %}
              <tr><td colspan="6">No users.</td></tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
    </div>
  </div>
</div>
"""

PAYROLL_DETAIL_TEMPLATE = BASE_STYLE + """
<div class="container wide">
  """ + TOPBAR + """
  <div class="hero">
   <div class="hero-title" style="font-size: 20px;">{{ payroll.title() | replace(' (TOGETHER)', '') }}</div>
    <div class="flex" style="gap:8px;">
      <a class="btn secondary" href="{{url_for('payroll_slips', pid=payroll.id)}}" target="_blank">Salary Slips</a>
      <a class="btn secondary" href="{{url_for('payroll_print', pid=payroll.id)}}" target="_blank">Print</a>
      <a class="btn secondary" href="{{url_for('payroll_export_excel', pid=payroll.id)}}">Export Excel</a>
      {% if can_edit and payroll.status == "DRAFT" %}
      <form method="post" action="{{url_for('payroll_discard', pid=payroll.id)}}" style="display:inline" onsubmit="return confirm('Discard this draft payroll?');">
        <button class="btn danger">Discard</button>
      </form>
      {% endif %}
      {% if user.role == 'superadmin' %}
      <form method="post" action="{{url_for('payroll_delete', pid=payroll.id)}}" style="display:inline-flex;gap:8px;align-items:center" onsubmit="return confirm('Delete this payroll permanently? This cannot be undone.');">
        <input type="password" name="password" placeholder="Password" required style="flex:0 0 auto;width:16ch">
        <button class="btn danger">Delete</button>
      </form>
      {% endif %}
    </div>
  </div>

  {% for cat,msg in get_flashed_messages(with_categories=true) %} 
    <div class="flash {{cat}}">{{msg}}</div>
  {% endfor %}

  <div id="sheet-wrap-{{payroll.id}}" class="salary-full">
    <div class="card" style="padding:12px;">
      {% if can_edit %}
        <form method="post" action="{{url_for('payroll_save', pid=payroll.id)}}">
      {% endif %}
        <div class="table-wrap y-scroll">
          <table id="tbl-salary-{{payroll.id}}" class="salary">
            <colgroup>
              {% for i in range(0, 24) %}<col id="c{{i}}">{% endfor %}
            </colgroup>
            <thead>
              <tr>
                <th class="freeze-1" data-col="0">SR<div class="col-resize"></div></th>
                <th class="freeze-2" data-col="1">NAME<div class="col-resize"></div></th>
                <th class="freeze-3" data-col="2">DESIGNATION<div class="col-resize"></div></th>
                <th data-col="3">Date Of Joining<div class="col-resize"></div></th>

                <th data-col="4">BASIC SALARY<div class="col-resize"></div></th>
                <th data-col="5">HOUSE RENT ALLOWANCE<div class="col-resize"></div></th>
                <th data-col="6">UTILITY ALLOWANCE<div class="col-resize"></div></th>
                <th data-col="7">GROSS SALARY<div class="col-resize"></div></th>
                <th data-col="8">NET PAYABLE<div class="col-resize"></div></th>
                <th data-col="9">PF 5% of BASIC<div class="col-resize"></div></th>

                <th data-col="10">Per Day Salary<div class="col-resize"></div></th>
                <th data-col="11">Per Hour Salary<div class="col-resize"></div></th>

                <th data-col="12">Hours Absent Count<div class="col-resize"></div></th>
                <th data-col="13">Hours Absent Deduction<div class="col-resize"></div></th>

                <th data-col="14">Day Absent Count<div class="col-resize"></div></th>
                <th data-col="15">Day Absent Deduction<div class="col-resize"></div></th>

                <th data-col="16">Mobile Deduction<div class="col-resize"></div></th>
                <th data-col="17">Dispatch Returns Deduction<div class="col-resize"></div></th>

                <th data-col="18">Net Paid<div class="col-resize"></div></th>

                <th data-col="19">Tax Deduction<div class="col-resize"></div></th>
                <th data-col="20">Advance/Loan Deduction<div class="col-resize"></div></th>
                <th data-col="21">Last Month Salary<div class="col-resize"></div></th>

                <th data-col="22">Final Net Paid<div class="col-resize"></div></th>
                <th data-col="23">REMARKS<div class="col-resize"></div></th>
              </tr>
            </thead>
            <tbody>
              {% for it in items %}
                {% set emp = it.employee %}
                <tr>
                  <td class="freeze-1">{{emp.sr or loop.index}}</td>
                  <td class="nowrap freeze-2">{{emp.name}}</td>
                  <td class="nowrap freeze-3">{{emp.designation}}</td>
                  <td class="nowrap">{{emp.date_of_joining}}</td>

                  <td class="num">{{it.basic|money}}</td>
                  <td class="num">{{it.house_rent|money}}</td>
                  <td class="num">{{it.utility|money}}</td>

                  <td>
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01" name="item-{{it.id}}-gross" value="{{it.gross_salary}}">
                    {% else %}
                      <span class="num">{{it.gross_salary|money}}</span>
                    {% endif %}
                  </td>

                  <td class="num">{{it.net_payable|money}}</td>

                  <!-- PF column -->
                  <td class="num">
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01"
                             name="item-{{it.id}}-pf_manual"
                             value="{{ it.pf_manual if it.pf_manual is not none else '' }}"
                             placeholder="{{ it.pf_contribution|money }}">
                    {% else %}
                      <span class="num">{{it.pf_contribution|money}}</span>
                    {% endif %}
                  </td>

                  <td class="num">{{it.per_day_salary|money}}</td>
                  <td class="num">{{it.per_hour_salary|money}}</td>

                  <td class="num">
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01" name="item-{{it.id}}-hours_absent" value="{{it.hours_absent_count}}">
                    {% else %}
                      <span class="num">{{it.hours_absent_count|money}}</span>
                    {% endif %}
                  </td>
                  <td class="num">{{it.hours_absent_deduction|money}}</td>

                  <td class="num">
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01" name="item-{{it.id}}-days_absent" value="{{it.day_absent_count}}">
                    {% else %}
                      <span class="num">{{it.day_absent_count|money}}</span>
                    {% endif %}
                  </td>
                  <td class="num">{{it.day_absent_deduction|money}}</td>

                  <td class="num">
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01" name="item-{{it.id}}-mobile" value="{{it.mobile_deduction}}">
                    {% else %}
                      <span class="num">{{it.mobile_deduction|money}}</span>
                    {% endif %}
                  </td>
                  <td class="num">
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01" name="item-{{it.id}}-dispatch" value="{{it.dispatch_return_deduction}}">
                    {% else %}
                      <span class="num">{{it.dispatch_return_deduction|money}}</span>
                    {% endif %}
                  </td>

                  <td class="num">{{it.net_paid|money}}</td>

                  <td class="num">
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01" name="item-{{it.id}}-tax" value="{{it.tax_deduction}}">
                    {% else %}
                      <span class="num">{{it.tax_deduction|money}}</span>
                    {% endif %}
                  </td>
                  <td class="num">
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01" name="item-{{it.id}}-loan" value="{{it.advance_loan_deduction}}">
                    {% else %}
                      <span class="num">{{it.advance_loan_deduction|money}}</span>
                    {% endif %}
                  </td>
                  <td class="num">
                    {% if can_edit %}
                      <input class="num" type="number" step="0.01" name="item-{{it.id}}-last" value="{{it.last_month_salary}}">
                    {% else %}
                      <span class="num">{{it.last_month_salary|money}}</span>
                    {% endif %}
                  </td>

                  <!-- ✅ Final Net Paid now includes Last Month Salary -->
                  <td class="num">{{(it.final_net_paid + (it.last_month_salary or 0))|money}}</td>

                  <td class="wrapcol">
                    {% if can_edit %}
                      <input type="text" name="item-{{it.id}}-remarks" value="{{it.remarks_accounts or ''}}" placeholder="Accounts remarks">
                      {% if it.remarks_hr %}
                        <div class="small">HR: {{it.remarks_hr}}</div>
                      {% endif %}
                    {% elif is_hr and payroll.status == "SUBMITTED_HR" %}
                      <div class="small">Acc: {{it.remarks_accounts or ''}}</div>
                      <input type="text" class="hr-remark" name="hr-{{it.id}}-remarks" value="{{it.remarks_hr or ''}}" placeholder="HR remarks">
                    {% else %}
                      {% set acc = it.remarks_accounts or '' %}
                      {% set hr = it.remarks_hr or '' %}
                      {% if acc and hr %}{{acc}} | {{hr}}{% else %}{{acc or hr}}{% endif %}
                    {% endif %}
                  </td>
                </tr>
              {% endfor %}
            </tbody>
            <tfoot>
              <tr>
                <td colspan="4" style="text-align:right"><b>TOTAL</b></td>
                <td class="num">{{totals.basic|money}}</td>
                <td class="num">{{totals.hr|money}}</td>
                <td class="num">{{totals.util|money}}</td>
                <td class="num">{{totals.gross|money}}</td>
                <td class="num">{{totals.np|money}}</td>
                <td class="num">{{totals.pf|money}}</td>
                <td class="num">{{totals.perday|money}}</td>
                <td class="num">{{totals.perhour|money}}</td>

                <td class="num">{{totals.hours_cnt|money}}</td>
                <td class="num">{{totals.had|money}}</td>

                <td class="num">{{totals.days_cnt|money}}</td>
                <td class="num">{{totals.dad|money}}</td>

                <td class="num">{{totals.mobile|money}}</td>
                <td class="num">{{totals.dispatch|money}}</td>

                <td class="num">{{totals.net|money}}</td>

                <td class="num">{{totals.tax|money}}</td>
                <td class="num">{{totals.loan|money}}</td>
                <td class="num">{{totals.lms|money}}</td>

                <!-- ✅ Totals Final now include Last Month Salary -->
                <td class="num">{{(totals.final + (totals.lms or 0))|money}}</td>
                <td></td>
              </tr>
            </tfoot>
          </table>
        </div>
        {% if can_edit %}
          <div class="flex right" style="margin-top:10px;">
            <button class="btn" name="__action" value="save">Save</button>
          </div>
        {% endif %}
      {% if can_edit %}</form>{% endif %}
    </div>
  </div>

  <div class="card" style="padding:12px;margin-top:12px;">
    <div class="flex" style="gap:8px;flex-wrap:wrap;align-items:center">
      {% if show_submit_to_hr %}
        <form method="post" action="{{url_for('submit_to_hr', pid=payroll.id)}}" class="flex" style="gap:8px;align-items:center">
          <span class="small">Password</span>
          <input type="password" name="password" placeholder="Password" required>
          <label class="small" style="display:flex;align-items:center;gap:6px;">
            <input type="checkbox" name="bypass_hr" value="1"> Bypass HR (send to Country Head)
          </label>
          <button class="btn">Submit</button>
        </form>
      {% endif %}

      {% if show_hr_actions %}
        <div class="flex" style="gap:8px;align-items:center">
          <span class="small">Password</span>
          <input type="password" id="hr-action-pwd" placeholder="Password" required style="flex:0 0 auto; width:25ch" autocomplete="current-password">
          <form id="hr-approve-form" method="post" action="{{url_for('hr_approve', pid=payroll.id)}}">
            <input type="hidden" name="password" id="hr-approve-pw">
            <button class="btn success">Approve (send to CH)</button>
          </form>
          <form id="hr-reject-form" method="post" action="{{url_for('hr_reject', pid=payroll.id)}}" class="flex" style="gap:8px;align-items:center">
            <input type="text" name="reason" placeholder="Rejection reason" required size="90">
            <input type="hidden" name="password" id="hr-reject-pw">
            <button class="btn danger">Reject (back to Accounts)</button>
          </form>
        </div>
      {% endif %}

      {% if show_ch_action %}
        <form method="post" action="{{url_for('ch_approve', pid=payroll.id)}}" class="flex" style="gap:8px;align-items:center">
          <span class="small">Password</span>
          <input type="password" name="password" placeholder="Password" required>
          <button class="btn success">Approve (Finalize)</button>
        </form>
      {% endif %}
    </div>

    <div class="signature-area">
      <div class="sig-box">
        {% if accounts_sig %}
          <img class="sig-img" src="{{accounts_sig}}">
        {% endif %}
        <div class="sig-label">Prepared By<br>Manager Accounts</div>
      </div>
      <div class="sig-box">
        {% if hr_sig %}
          <img class="sig-img" src="{{hr_sig}}">
        {% endif %}
        <div class="sig-label">Checked By<br>Manager HR</div>
      </div>
      <div class="sig-box">
        {% if ch_sig %}
          <img class="sig-img" src="{{ch_sig}}">
        {% endif %}
        <div class="sig-label">Verified By<br>Country Head</div>
      </div>
      <div class="sig-box">
        <div class="sig-label">Approved By<br>CEO</div>
      </div>
    </div>
  </div>
</div>

<script>
(function(){
  const pid = {{payroll.id}};
  const table = document.getElementById('tbl-salary-' + pid);
  if(!table) return;

  const wrap = document.getElementById('sheet-wrap-' + pid);
  const headers = table.querySelectorAll('thead th');
  const key = 'sheetCols:v2:' + pid;

  function setColWidth(idx, px){
    const col = document.getElementById('c' + idx);
    if(col){ col.style.width = px + 'px'; }
  }
  const PRESET = {0:70,1:230,2:220,3:140,4:130,5:150,6:130,7:140,8:140,9:120,10:140,11:140,12:150,13:150,14:150,15:150,16:140,17:150,18:140,19:130,20:140,21:140,22:150,23:380};
  function updateStickyVars(){
    const c0 = document.getElementById('c0');
    const c1 = document.getElementById('c1');
    const c2 = document.getElementById('c2');
    if(c0) wrap.style.setProperty('--sr-w', c0.getBoundingClientRect().width + 'px');
    if(c1) wrap.style.setProperty('--name-w', c1.getBoundingClientRect().width + 'px');
    if(c2) wrap.style.setProperty('--desig-w', c2.getBoundingClientRect().width + 'px');
  }
  function applyInitialWidths(){
    for (let i = 0; i < 24; i++){ setColWidth(i, PRESET.hasOwnProperty(i)?PRESET[i]:140); }
    const cur = {};
    for (let i = 0; i < 24; i++){
      const col = document.getElementById('c' + i);
      if(col){ cur[String(i)] = Math.round(col.getBoundingClientRect().width) + 'px'; }
    }
    localStorage.setItem(key, JSON.stringify(cur));
  }
  applyInitialWidths();
  updateStickyVars();

  (function(){ let t; window.addEventListener('resize', ()=>{ clearTimeout(t); t=setTimeout(updateStickyVars, 120); }); })();

  headers.forEach(th => {
    const handle = th.querySelector('.col-resize'); if(!handle) return;
    const colIdx = th.getAttribute('data-col'); if(colIdx===null) return;
    let startX=0, startW=0, dragging=false;
    const onMove = (e)=>{ if(!dragging) return; const dx=e.pageX-startX; const newW=Math.max(90,startW+dx); setColWidth(colIdx,newW);
      const saved=JSON.parse(localStorage.getItem(key)||'{}'); saved[colIdx]=newW+'px'; localStorage.setItem(key,JSON.stringify(saved));
      if(colIdx==='0'||colIdx==='1'||colIdx==='2'){ updateStickyVars(); }
    };
    const onUp = ()=>{ dragging=false; document.removeEventListener('mousemove',onMove); document.removeEventListener('mouseup',onUp); document.body.style.userSelect=''; document.body.style.cursor=''; };
    handle.addEventListener('mousedown', (e)=>{ e.preventDefault(); dragging=true; const col=document.getElementById('c'+colIdx);
      startX=e.pageX; startW=col ? col.getBoundingClientRect().width : th.getBoundingClientRect().width;
      document.addEventListener('mousemove',onMove); document.addEventListener('mouseup',onUp); document.body.style.userSelect='none'; document.body.style.cursor='col-resize';
    });
  });

  const pwd = document.getElementById('hr-action-pwd');
  ['hr-approve-form','hr-reject-form'].forEach(id=>{
    const f=document.getElementById(id); if(!f) return;
    f.addEventListener('submit', (e)=>{
      const hidden=f.querySelector('input[name="password"]'); if(hidden && pwd){ hidden.value=pwd.value; }
      if(!pwd || !pwd.value){ e.preventDefault(); alert('Enter password'); }
    });
  });

  const hrInputs = table.querySelectorAll('input.hr-remark[name^="hr-"][name$="-remarks"]');
  function debounce(fn,ms){ let t; return (...a)=>{ clearTimeout(t); t=setTimeout(()=>fn(...a),ms); }; }
  function saveRemark(inp){
    const parts=inp.name.split('-'); const itemId=parts[1];
    fetch('{{url_for("hr_save_remarks_ajax", pid=payroll.id)}}', { method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({ item_id:itemId, remarks: inp.value }) })
      .then(r=>r.json()).then(_=>{ inp.style.outline='2px solid #22c55e'; setTimeout(()=>inp.style.outline='',700); })
      .catch(_=>{ inp.style.outline='2px solid #ef4444'; setTimeout(()=>inp.style.outline='',1200); });
  }
  hrInputs.forEach(inp=>{ const handler=debounce(()=>saveRemark(inp),500); inp.addEventListener('input',handler); inp.addEventListener('change', ()=>saveRemark(inp)); });
  table.classList.add('th-wrap');
})();
</script>
"""

PAYROLL_PRINT_TEMPLATE = BASE_STYLE + """

<div class="container wide"> """ + TOPBAR + """ </div>
<style>
@media print {
  @page {
    size: A4 landscape;
    margin-top: 8mm;
    margin-right: 8mm;
    margin-bottom: 2mm;
    margin-left: 8mm;
  }
  html, body { width: auto; height: auto; margin: 0; }
  .app-topbar { display: none !important; }
  .salary-full .card { padding: 0 !important; }
  .print-wrapper { width: 100%; margin: 0; }
}

/* Header with logo on left, centered title, buttons on right */
.print-header{ display:grid; grid-template-columns:auto 1fr auto; align-items:center; gap:10px; }
.print-header .hero-title{ text-align:center; width:auto !important; }
.print-header .btn-row{ display:flex; gap:8px; align-items:center; }
.print-logo{ height:10mm; width:auto; border-radius:6px; margin-left: 6mm; }

/* Table look (compact like screenshot) */
.sheet-print { width:100%; table-layout:fixed; border-collapse:collapse; }
.sheet-print, .sheet-print th, .sheet-print td { border: 0.25mm solid #bfc9d6; }
.sheet-print th{
  font-size:7pt; padding:1.2mm 0.8mm; line-height:1.15;
  white-space:normal !important; word-break:break-word; hyphens:auto; text-align:center;
}
.sheet-print td{
  font-size:7pt; padding:1.2mm 0.8mm; text-align:center;
  overflow:hidden;
}
.sheet-print .num{ white-space:nowrap !important; font-variant-numeric:tabular-nums; }
.sheet-print .name{ white-space:nowrap !important; line-height:1.1; white-space:normal !important; word-break:break-word; hyphens:auto; text-align:left; }
.sheet-print .remarks-cell{ font-size:6pt !important; line-height:1.1; white-space:normal !important; word-break:break-word; hyphens:auto; text-align:center; }

/* Column widths tuned to fit page */
.sheet-print col.sr{width:4.5mm;}
.sheet-print col.name{width:17mm;}
.sheet-print col.desig{width:22mm;}
.sheet-print col.doj{width:13mm;}
.sheet-print col.remarks{width:25mm;}

.sheet-print col:nth-child(5){ width:10.5mm; } /* BASIC */
.sheet-print col:nth-child(6){ width:10.5mm; } /* HRA */
.sheet-print col:nth-child(7){ width:10.5mm; } /* UTILITY */
.sheet-print col:nth-child(8){ width:11.2mm; } /* GROSS */
.sheet-print col:nth-child(9){ width:11mm; } /* NET PAYABLE */
.sheet-print col:nth-child(10){ width:9.6mm; } /* PF */
.sheet-print col:nth-child(11){ width:9.6mm; } /* Per Day */
.sheet-print col:nth-child(12){ width:9.6mm; } /* Per Hour */
.sheet-print col:nth-child(13){ width:9.4mm; } /* Hours Cnt */
.sheet-print col:nth-child(14){ width:10.2mm; } /* Hours Ded */
.sheet-print col:nth-child(15){ width:9.4mm; } /* Day Cnt */
.sheet-print col:nth-child(16){ width:10.2mm; } /* Day Ded */
.sheet-print col:nth-child(17){ width:9.6mm; } /* Mobile */
.sheet-print col:nth-child(18){ width:10.8mm; } /* Dispatch */
.sheet-print col:nth-child(19){ width:11mm; } /* Net Paid */
.sheet-print col:nth-child(20){ width:9.6mm; } /* Tax */
.sheet-print col:nth-child(21){ width:10.2mm; } /* Advance/Loan */
.sheet-print col:nth-child(22){ width:10.2mm; } /* Last Month */
.sheet-print col:nth-child(23){ width:12.6mm; } /* Final Net */

.sheet-print tfoot td{ font-weight:800; white-space:nowrap; }
.sheet-print tfoot tr{ page-break-inside:avoid; }

/* Signature area */
.print-wrapper .signature-area{ gap:10px; }
.print-wrapper .sig-box{ height:78px; padding:6px; border-radius:10px; }
.print-wrapper .sig-img{ height:30px; margin-bottom:4px; }
.print-wrapper .sig-label{ font-size:9px; }

/* Hide columns */
.hidecol { display:none !important; }

/* Developer credit */
.dev-credit{
  position: fixed;
  right: 8mm;
  bottom: 6mm;
  font-size: 5pt;
  color: #6b7280;
  opacity: 0.60;
  z-index: 9999;
  background: rgba(255,255,255,0.0);
  padding: 2px 4px;
  border-radius: 4px;
  pointer-events: none;
  text-align: right;
}
</style>

<div class="container wide print-wrapper">
  <div class="hero print-header" style="margin-bottom:4mm;">
    <div class="left">
      <img class="print-logo" src="{{logo_url}}" alt="logo">
    </div>
    <div class="hero-title">
      {% set _t = payroll.title()|replace(' (TOGETHER)', '') %}
      {% set _p = _t.split(' - For the Month of ') %}
      <div style="font-size:13pt; font-weight:800; line-height:1.15;">{{ _p[0] }}</div>
      <div style="font-size:10.5pt; font-weight:700; line-height:1.15;">For the Month of {{ _p[1] if _p|length>1 else '' }}</div>
    </div>
    <div class="btn-row">
      <a class="btn secondary" onclick="window.print()">Print</a>
      <a class="btn secondary" href="{{url_for('payroll_detail', pid=payroll.id)}}">Back</a>
    </div>
  </div>

  <div class="salary-full">
    <div class="card">
      <div class="table-wrap">
        {% macro dash(v) -%}
          {%- set s = (v|money) -%}
          {%- if s == '0' %}-{% else %}{{ s }}{% endif -%}
        {%- endmacro %}
        <table class="salary sheet-print">
          <colgroup>
            <col class="sr"><col class="name"><col class="desig"><col class="doj">
            <col class="n"><col class="n"><col class="n"><col class="m"><col class="m"><col class="n">
            <col class="n"><col class="n {{ 'hidecol' if hide_per_hour else '' }}">
            <col class="n {{ 'hidecol' if hide_hours_cnt else '' }}">
            <col class="n {{ 'hidecol' if hide_hours_ded else '' }}">
            <col class="n"><col class="n">
            <col class="n {{ 'hidecol' if hide_mobile else '' }}">
            <col class="m {{ 'hidecol' if hide_dispatch else '' }}">
            <col class="m"><col class="n"><col class="n"><col class="n"><col class="m"><col class="remarks">
          </colgroup>

          <thead>
            <tr>
              <th>SR.</th><th>NAME</th><th>DESIGNATION</th><th>Date Of Joining</th>
              <th>BASIC SALARY</th><th>HOUSE RENT ALLOWANCE</th><th>UTILITY ALLOWANCE</th>
              <th>GROSS SALARY</th><th>NET PAYABLE</th><th>PF Contr 5% B-Salary</th>
              <th>Per Day Salary</th>
              <th class="{{ 'hidecol' if hide_per_hour else '' }}">Per Hour Salary</th>
              <th class="{{ 'hidecol' if hide_hours_cnt else '' }}">Hours Absent Count</th>
              <th class="{{ 'hidecol' if hide_hours_ded else '' }}">Hours Absent Deduction</th>
              <th>Day Absent Count</th><th>Day Absent Deduction</th>
              <th class="{{ 'hidecol' if hide_mobile else '' }}">Mobile Deduction</th>
              <th class="{{ 'hidecol' if hide_dispatch else '' }}">Dispatch Returns Deduction</th>
              <th>Net Paid</th><th>Tax Deduction</th><th>Advance/Loan Deduction</th><th>Pending Dues</th>
              <th>Final Net Paid</th><th>REMARKS</th>
            </tr>
          </thead>

          <tbody>
            {% for it in items %}
              {% set emp = it.employee %}
              <tr>
                <td>{{emp.sr or loop.index}}</td>
                <td class="name">{{emp.name}}</td>
                <td class="name">{{emp.designation}}</td>
                <td>{{emp.date_of_joining}}</td>

                <td class="num">{{dash(it.basic)}}</td>
                <td class="num">{{dash(it.house_rent)}}</td>
                <td class="num">{{dash(it.utility)}}</td>

                <td class="num">{{dash(it.gross_salary)}}</td>
                <td class="num">{{dash(it.net_payable)}}</td>
                <td class="num">{{dash(it.pf_contribution)}}</td>

                <td class="num">{{dash(it.per_day_salary)}}</td>
                <td class="num {{ 'hidecol' if hide_per_hour else '' }}">{{dash(it.per_hour_salary)}}</td>

                <td class="num {{ 'hidecol' if hide_hours_cnt else '' }}">{{dash(it.hours_absent_count)}}</td>
                <td class="num {{ 'hidecol' if hide_hours_ded else '' }}">{{dash(it.hours_absent_deduction)}}</td>

                <td class="num">{{dash(it.day_absent_count)}}</td>
                <td class="num">{{dash(it.day_absent_deduction)}}</td>

                <td class="num {{ 'hidecol' if hide_mobile else '' }}">{{dash(it.mobile_deduction)}}</td>
                <td class="num {{ 'hidecol' if hide_dispatch else '' }}">{{dash(it.dispatch_return_deduction)}}</td>

                <td class="num">{{dash(it.net_paid)}}</td>
                <td class="num">{{dash(it.tax_deduction)}}</td>
                <td class="num">{{dash(it.advance_loan_deduction)}}</td>
                <td class="num">{{dash(it.last_month_salary)}}</td>

                <!-- ✅ Final Net Paid includes Last Month Salary -->
                <td class="num">{{dash(it.final_net_paid + (it.last_month_salary or 0))}}</td>

                <td class="remarks-cell">
                  {% set acc = it.remarks_accounts or '' %}
                  {% set hr = it.remarks_hr or '' %}
                  {% if acc and hr %}{{acc}} | {{hr}}{% else %}{{acc or hr}}{% endif %}
                </td>
              </tr>
            {% endfor %}
          </tbody>

          <tfoot>
            <tr>
              <td colspan="4" style="text-align:center"><b>TOTAL</b></td>
              <td class="num">{{dash(totals.basic)}}</td>
              <td class="num">{{dash(totals.hr)}}</td>
              <td class="num">{{dash(totals.util)}}</td>
              <td class="num">{{dash(totals.gross)}}</td>
              <td class="num">{{dash(totals.np)}}</td>
              <td class="num">{{dash(totals.pf)}}</td>
              <td class="num">{{dash(totals.perday)}}</td>

              <td class="num {{ 'hidecol' if hide_per_hour else '' }}">{{dash(totals.perhour)}}</td>
              <td class="num {{ 'hidecol' if hide_hours_cnt else '' }}">{{dash(totals.hours_cnt)}}</td>
              <td class="num {{ 'hidecol' if hide_hours_ded else '' }}">{{dash(totals.had)}}</td>

              <td class="num">{{dash(totals.days_cnt)}}</td>
              <td class="num">{{dash(totals.dad)}}</td>

              <td class="num {{ 'hidecol' if hide_mobile else '' }}">{{dash(totals.mobile)}}</td>
              <td class="num {{ 'hidecol' if hide_dispatch else '' }}">{{dash(totals.dispatch)}}</td>

              <td class="num">{{dash(totals.net)}}</td>
              <td class="num">{{dash(totals.tax)}}</td>
              <td class="num">{{dash(totals.loan)}}</td>
              <td class="num">{{dash(totals.lms)}}</td>

              <!-- ✅ Totals Final now include LMS -->
              <td class="num">{{dash(totals.final + (totals.lms or 0))}}</td>
              <td></td>
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  </div>

  <div class="salary-full">
    <div class="card" style="margin-top:8px;">
      <div class="signature-area">
        <div class="sig-box">{% if accounts_sig %}<img class="sig-img" src="{{accounts_sig}}">{% endif %}<div class="sig-label">Prepared By<br>Manager Accounts</div></div>
        <div class="sig-box">{% if hr_sig %}<img class="sig-img" src="{{hr_sig}}">{% endif %}<div class="sig-label">Checked By<br>Manager HR</div></div>
        <div class="sig-box">{% if ch_sig %}<img class="sig-img" src="{{ch_sig}}">{% endif %}<div class="sig-label">Verified By<br>Country Head</div></div>
        <div class="sig-box">{% if ceo_sig %}<img class="sig-img" src="{{ceo_sig}}">{% endif %}<div class="sig-label">Approved By<br>CEO</div></div>
      </div>
    </div>
  </div>

  <div class="dev-credit">This Software is Developed & Designed by MT Development Studio.</div>
</div>
"""
SALARY_SLIPS_TEMPLATE = BASE_STYLE + """
<div class="container wide">
  """ + TOPBAR + """
</div>
<style>
@media print { @page { size: A4 portrait; margin: 10mm; } }

/* Layout */
.slip-wrap{max-width:1000px;margin:0 auto}
.slip-actions{display:flex;gap:8px;justify-content:flex-end;margin-bottom:10px}
.slip{border:1px solid #cbd5e1;border-radius:10px;margin:10px 0;background:#fff;overflow:hidden}
.slip-head{background:#f1f5f9;padding:8px 12px;font-weight:900}
.slip-body{display:grid;grid-template-columns:1.2fr 1fr 1fr;gap:0;border-top:1px solid #e2e8f0}
.slip-body table{width:100%;border-collapse:collapse}
.slip-body th, .slip-body td{border:1px solid #e2e8f0;padding:6px 8px;font-size:13px;text-align:center;white-space:nowrap}
.slip-body th{background:#f8fafc}
.section-title{font-weight:800;text-align:center;background:#f8fafc}

/* PRINT: 5 slips per A4 page + hide the big header text only in print */
@media print {
  /* hide only the line “Salary Slips — Month Year”; keep everything else */
  .hero .hero-title { display:none !important; }

  /* page content width inside margins */
  .slip-wrap{ max-width:190mm; }

  /* each slip occupies fixed vertical space so 5 fit per page */
  .slip{
    margin: 1mm 0;                /* small vertical gap */
    height: 52mm;                 /* 52mm x 5 + gaps fits in 277mm printable height */
    page-break-inside: avoid; break-inside: avoid;
    overflow: hidden;
    border-radius: 6px;
  }
  .slip-head{ padding: 2mm 3mm; font-size: 10pt; background:#eef3fb !important; -webkit-print-color-adjust:exact; print-color-adjust:exact; }
  .slip-body th, .slip-body td{ padding: 1.4mm 2mm; font-size: 8.5pt; }
  .slip-body th{ background:#f0f4fb !important; -webkit-print-color-adjust:exact; print-color-adjust:exact; }

  /* Buttons won’t print because of base .btn print rules, but keep this as guard */
  .slip-actions{ display:none !important; }
}
</style>

<div class="container wide">
  <div class="slip-wrap">
    <div class="hero" style="margin-bottom:8px;">
      <div class="hero-title">Salary Slips — {{month_year}}</div>
      <div class="slip-actions">
        <a class="btn secondary" onclick="window.print()">Print</a>
        <a class="btn secondary" href="{{url_for('payroll_detail', pid=payroll.id)}}">Back</a>
      </div>
    </div>

    {% for it in items %}
    {% set emp = it.employee %}
    <div class="slip">
      <div class="slip-head">Salary Slip For The Month of {{month_year}}</div>
      <div class="slip-body">
        <table>
          <tr><th class="section-title" colspan="2">Employee</th></tr>
          <tr><th>Name</th><td>{{emp.name}}</td></tr>
          <tr><th>Designation</th><td>{{emp.designation}}</td></tr>
          <tr><th>Joined</th><td>{{emp.date_of_joining}}</td></tr>
          <tr><th>City</th><td>{{payroll.city}}</td></tr>
        </table>

        <table>
          <tr><th class="section-title" colspan="2">Salary Breakup</th></tr>
          <tr><th>Salary</th><td>{{it.gross_salary|money}}</td></tr>
          <tr><th>Basic</th><td>{{it.basic|money}}</td></tr>
          <tr><th>House Rent</th><td>{{it.house_rent|money}}</td></tr>
          <tr><th>Utility</th><td>{{it.utility|money}}</td></tr>
          <tr><th>Net Payable</th><td>{{it.net_payable|money}}</td></tr>
        </table>

        <table>
          <tr><th class="section-title" colspan="2">Adjustments</th></tr>
          <tr><th>Absents/Lates</th><td>{{(it.hours_absent_deduction + it.day_absent_deduction)|money}}</td></tr>
          <tr><th>PF Fund</th><td>{{it.pf_contribution|money}}</td></tr>
          <tr><th>Tax Ded.</th><td>{{it.tax_deduction|money}}</td></tr>
          <tr><th>Advance/Loan</th><td>{{it.advance_loan_deduction|money}}</td></tr>
          <tr><th><b>Net Paid</b></th><td><b>{{it.final_net_paid|money}}</b></td></tr>
        </table>
      </div>
    </div>
    {% endfor %}
  </div>
</div>
"""

# -----------------------------
# Email + Notifications (auto alerts on status changes)
# -----------------------------
# Hard-coded SMTP settings
EMAILS_ENABLED = True
SMTP_SERVER = "mail.together.com.pk"
SMTP_PORT = 587              # STARTTLS
SMTP_USERNAME = "Noreply@together.com.pk"
SMTP_PASSWORD = "Together@123456"
SMTP_FROM = "Noreply@together.com.pk"
SMTP_USE_TLS = True          # True for port 587

# Public URL used when building links outside a request context
APP_BASE_URL = "http://127.0.0.1:5000"

ROLE_TITLES = {
    "accounts": "Accounts",
    "hr": "HR",
    "countryhead": "Country Head",
    "ceo": "CEO",
}

def _external_url(endpoint, **values):
    # Try building a full absolute URL; fallback to APP_BASE_URL + path if not in a request
    try:
        return url_for(endpoint, _external=True, **values)
    except Exception:
        try:
            with app.app_context():
                path = url_for(endpoint, **values)
        except Exception:
            path = f"/{endpoint}"
        base = (APP_BASE_URL or "").rstrip("/")
        return f"{base}{path}"

def _send_email(to_emails, subject, body):
    try:
        recipients = list(to_emails) if isinstance(to_emails, (list, tuple, set)) else [to_emails]
        recipients = [e for e in recipients if e]
    except Exception:
        recipients = []

    if not recipients:
        app.logger.warning("Email not sent: no recipients")
        return False
    if not EMAILS_ENABLED:
        app.logger.info(f"(EMAILS DISABLED) Would send to {recipients}: {subject}")
        return False
    if not SMTP_SERVER:
        app.logger.warning("Email not sent: SMTP_SERVER not configured")
        return False

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = SMTP_FROM
    msg["To"] = ", ".join(recipients)
    msg.set_content(body)

    s = None
    try:
        # Use implicit SSL for port 465, otherwise plain/STARTTLS
        if SMTP_PORT == 465:
            s = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, timeout=60, context=ssl.create_default_context())
            s.ehlo()
        else:
            s = smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=60)
            s.ehlo()
            if SMTP_USE_TLS:
                s.starttls(context=ssl.create_default_context())
                s.ehlo()

        if SMTP_USERNAME:
            s.login(SMTP_USERNAME, SMTP_PASSWORD or "")

        # Optional debug
        # s.set_debuglevel(1)

        s.send_message(msg)
        return True
    except Exception as e:
        app.logger.exception(f"Failed sending email: {e}")
        return False
    finally:
        try:
            if s:
                s.quit()
        except Exception:
            pass

def _send_email_async(to_emails, subject, body):
    threading.Thread(target=_send_email, args=(to_emails, subject, body), daemon=True).start()

def _users_for_role(role):
    return User.query.filter_by(role=role).all()

def _accounts_recipients(payroll):
    # creator (accounts) + all accounts-role users, unique
    emails = []
    if payroll.created_by_id:
        creator = User.query.get(payroll.created_by_id)
        if creator and creator.email:
            emails.append(creator.email)
    emails.extend([u.email for u in _users_for_role("accounts") if u.email])
    seen = set()
    uniq = []
    for e in emails:
        if e and e not in seen:
            uniq.append(e); seen.add(e)
    return uniq

def _payroll_label(p):
    mon = dt.date(p.year, p.month, 1).strftime("%B %Y")
    return f"{p.city} — {mon}"

def _payroll_link(p):
    return _external_url("login")

def _notify_for_status_change(pid, old_status, new_status):
    p = Payroll.query.get(pid)
    if not p:
        return
    label = _payroll_label(p)
    link = _payroll_link(p)
    status_str = STATUS.get(p.status, p.status)

    if new_status == "SUBMITTED_HR":
        recipients = [u.email for u in _users_for_role("hr") if u.email]
        if recipients:
            subject = f"[Payroll] {label} awaiting HR approval (#{p.id})"
            body = (
                f"Hello {ROLE_TITLES['hr']},\n\n"
                f"The salary sheet {label} (Payroll #{p.id}) has been submitted by Accounts and is awaiting your approval.\n\n"
                f"Open: {link}\n"
                f"Current status: {status_str}\n"
            )
            _send_email_async(recipients, subject, body)

    elif new_status == "APPROVED_BY_HR":
        recipients = [u.email for u in _users_for_role("countryhead") if u.email]
        if recipients:
            subject = f"[Payroll] {label} awaiting Country Head approval (#{p.id})"
            body = (
                f"Hello {ROLE_TITLES['countryhead']},\n\n"
                f"HR has approved the salary sheet {label} (Payroll #{p.id}). It is awaiting your approval.\n\n"
                f"Open: {link}\n"
                f"Current status: {status_str}\n"
            )
            _send_email_async(recipients, subject, body)

    elif new_status == "APPROVED_BY_CH":
        # Finalized at CH now — notify Accounts (final)
        recipients = _accounts_recipients(p)
        if recipients:
            subject = f"[Payroll] {label} approved by Country Head — Finalized (#{p.id})"
            body = (
                f"Hello {ROLE_TITLES['accounts']},\n\n"
                f"The salary sheet {label} (Payroll #{p.id}) has been approved by the Country Head and is now finalized.\n\n"
                f"Open: {link}\n"
                f"Final status: {status_str}\n"
            )
            _send_email_async(recipients, subject, body)

    elif new_status == "REJECTED_BY_HR":
        recipients = _accounts_recipients(p)
        if recipients:
            reason = (p.hr_reject_reason or "").strip() or "No reason provided"
            subject = f"[Payroll] {label} rejected by HR — Action required (#{p.id})"
            body = (
                f"Hello {ROLE_TITLES['accounts']},\n\n"
                f"HR rejected the salary sheet {label} (Payroll #{p.id}).\n"
                f"Reason: {reason}\n\n"
                f"Open: {link}\n"
                f"Current status: {status_str}\n"
            )
            _send_email_async(recipients, subject, body)

# Collect status changes during a transaction, notify after commit
@event.listens_for(db.session.__class__, "after_flush")
def _collect_payroll_status_changes(session, flush_context):
    changes = session.info.setdefault("payroll_status_changes", {})
    for obj in session.dirty:
        if isinstance(obj, Payroll):
            hist = inspect(obj).attrs.status.history
            if hist.has_changes():
                old = hist.deleted[0] if hist.deleted else None
                new = hist.added[0] if hist.added else None
                if new and new != old:
                    changes[obj.id] = (old, new)

@event.listens_for(db.session.__class__, "after_commit")
def _notify_on_commit(session):
    changes = session.info.pop("payroll_status_changes", {})
    if not changes:
        return

    def _run(changes_dict):
        # Fresh app context/thread => fresh scoped session
        with app.app_context():
            try:
                for pid, (old, new) in changes_dict.items():
                    try:
                        _notify_for_status_change(pid, old, new)
                    except Exception as e:
                        app.logger.exception(f"Notification error for payroll {pid}: {e}")
            finally:
                try:
                    db.session.remove()
                except Exception:
                    pass

    threading.Thread(target=_run, args=(changes,), daemon=True).start()

@event.listens_for(db.session.__class__, "after_rollback")
def _clear_on_rollback(session):
    session.info.pop("payroll_status_changes", None)

# -----------------------------
# Routes
# -----------------------------
@app.route("/")
def root():
    return redirect(url_for("dashboard") if current_user() else url_for("login"))

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        user = User.query.filter_by(username=username).first()
        if user and user.check_password(password):
            session["user_id"] = user.id
            flash("Logged in.", "success")
            return redirect(url_for("dashboard"))
        else:
            flash("Invalid credentials.", "danger")
    message = request.args.get("m")
    return render_template_string(LOGIN_TEMPLATE, message=message, year=dt.datetime.now().year)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login", m="Logged out."))

@app.route("/dashboard")
@login_required
def dashboard():
    user = current_user()

    if user.role == "superadmin":
        payrolls = Payroll.query.order_by(Payroll.updated_at.desc()).all()
        employees = Employee.query.order_by(
            Employee.is_active.desc(),
            Employee.sr.asc().nulls_last(),
            Employee.name.asc()
        ).all()
    elif user.role == "hr":
        allowed_status = ["SUBMITTED_HR", "APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]
        payrolls = Payroll.query.filter(Payroll.status.in_(allowed_status)).order_by(Payroll.updated_at.desc()).all()
        employees = Employee.query.order_by(Employee.is_active.desc(), Employee.sr.asc().nulls_last(), Employee.name.asc()).all()
    elif user.role == "countryhead":
        allowed_status = ["APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]
        payrolls = Payroll.query.filter(Payroll.status.in_(allowed_status)).order_by(Payroll.updated_at.desc()).all()
        employees = Employee.query.order_by(Employee.is_active.desc(), Employee.sr.asc().nulls_last(), Employee.name.asc()).all()
    elif user.role == "ceo":
        # CEO is read-only, can view finalized (by CH or legacy CEO)
        allowed_status = ["APPROVED_BY_CH", "APPROVED_BY_CEO"]
        payrolls = Payroll.query.filter(Payroll.status.in_(allowed_status)).order_by(Payroll.updated_at.desc()).all()
        employees = []  # CEO: no Employees section on dashboard
    else:
        payrolls = Payroll.query.order_by(Payroll.updated_at.desc()).all()
        employees = Employee.query.order_by(Employee.is_active.desc(), Employee.sr.asc().nulls_last(), Employee.name.asc()).all()

    # Current month finalized per city (prefer CH-finalized; fallback to legacy CEO-finalized)
    today = dt.date.today()
    month_finals = []
    for city in CITIES:
        p = (Payroll.query.filter_by(year=today.year, month=today.month, city=city, status="APPROVED_BY_CH").first()
             or Payroll.query.filter_by(year=today.year, month=today.month, city=city, status="APPROVED_BY_CEO").first())
        if p:
            items = PayrollItem.query.filter_by(payroll_id=p.id).all()
            for it in items: it.recalc()
            t = compute_totals(items)
            month_finals.append({
                "city": city,
                "total": t["final"],
                "label": dt.date(p.year, p.month, 1).strftime("%B %Y"),
                "pid": p.id
            })

    counts = type("C", (), {})()
    counts.employees = Employee.query.count()
    counts.payrolls = Payroll.query.count()
    counts.pending_hr = Payroll.query.filter_by(status="SUBMITTED_HR").count()
    # Finalized now means approved by CH (and include old CEO-finalized for history)
    counts.finalized = Payroll.query.filter(Payroll.status.in_(["APPROVED_BY_CH", "APPROVED_BY_CEO"])).count()

    return render_template_string(DASHBOARD_TEMPLATE,
                                  user=user, payrolls=payrolls, employees=employees,
                                  STATUS=STATUS, now=dt.date.today().replace(day=1),
                                  counts=counts, logo_url=logo_url(), CITIES=CITIES,
                                  month_finals=month_finals)
                                  

# ----- Employees
# -----------------------------
# SR Number helpers
# -----------------------------
def next_sr(city):
    m = db.session.query(db.func.max(Employee.sr)) \
        .filter(Employee.city == city, Employee.is_active == True).scalar()
    return 1 if m is None else int(m) + 1

def resequence_city(city):
    emps = Employee.query.filter_by(city=city).filter(Employee.is_active == True) \
                .order_by(Employee.sr.asc(), Employee.name.asc()).all()
    for i, e in enumerate(emps, start=1):
        e.sr = i
    db.session.commit()


@app.route("/employees")
@login_required
def employees():
    user = current_user()
    if user.role == "ceo":
        flash("CEO can only access payrolls.", "danger")
        return redirect(url_for("dashboard"))

    q = (request.args.get("q") or "").strip()
    query = Employee.query
    if q:
        like = f"%{q}%"
        query = query.filter(db.or_(Employee.name.ilike(like), Employee.designation.ilike(like)))
    emps = query.order_by(Employee.is_active.desc(), Employee.sr.asc().nulls_last(), Employee.name.asc()).all()
    return render_template_string(EMPLOYEES_TEMPLATE, employees=emps, user=current_user(), logo_url=logo_url(), q=q, CITIES=CITIES)

@app.route("/employees/add", methods=["POST"])
@login_required
def employees_add():
    name = request.form.get("name")
    designation = request.form.get("designation")
    doj_date = dt.datetime.strptime(request.form.get("doj"), "%Y-%m-%d").date()
    city = request.form.get("city")
    gross = request.form.get("gross")
    tax = request.form.get("tax", "0")

    emp = Employee(
        sr=next_sr(city),   # ✅ city-wise sr
        name=name,
        designation=designation,
        date_of_joining=doj_date,
        gross_salary=Decimal(gross),
        tax=Decimal(tax or "0"),
        city=city,
        is_active=True
    )

    db.session.add(emp)
    db.session.commit()
    resequence_city(city)   # ✅ re-adjust numbers

    flash("Employee added.", "success")   # ✅ same indentation
    return redirect(url_for("employees")) # ✅ same indentation


def parse_date_flexible(v, default=None):
    if v is None or v == "":
        return default
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y", "%d.%m.%Y", "%d %b %Y", "%d %B %Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except Exception:
            pass
    try:
        n = float(s)
        base = dt.datetime(1899, 12, 30)
        return (base + dt.timedelta(days=n)).date()
    except Exception:
        return default

@app.route("/employees/import-excel", methods=["POST"])
@login_required
@role_required("accounts", "superadmin")
def employees_import_excel():
    if not load_workbook:
        flash("Install openpyxl to import Excel (pip install openpyxl).", "danger")
        return redirect(url_for("employees"))

    file = request.files.get("file")
    if not file or not file.filename.lower().endswith(".xlsx"):
        flash("Please upload a .xlsx file.", "danger")
        return redirect(url_for("employees"))
    default_city = request.form.get("default_city") or "Lahore"
    if default_city not in CITIES:
        default_city = "Lahore"

    try:
        wb = load_workbook(file, data_only=True)
        ws = wb.active
    except Exception as e:
        flash(f"Could not read Excel file. {e}", "danger")
        return redirect(url_for("employees"))

    headers = {}
    header_row = None
    for r in range(1, ws.max_row + 1):
        values = [str((ws.cell(r, c).value or "")).strip() for c in range(1, ws.max_column + 1)]
        if any(values):
            header_row = r
            for c, val in enumerate(values, start=1):
                key = val.lower().strip().replace(" ", "").replace("_", "").replace("-", "")
                headers[c] = key
            break
    if not header_row:
        flash("Header row not found.", "danger")
        return redirect(url_for("employees"))

    name_col = desig_col = doj_col = gross_col = tax_col = city_col = None
    for c, key in headers.items():
        if key in ("name","employeename","empname"): name_col = c
        elif key in ("designation","title","role"): desig_col = c
        elif key in ("dateofjoining","doj","joiningdate","joined"): doj_col = c
        elif key in ("grosssalary","gross","salary"): gross_col = c
        elif key in ("tax","taxdeduction","taxamount"): tax_col = c
        elif key in ("city","location","office"): city_col = c

    missing = [lbl for lbl, col in [("Name",name_col), ("Designation",desig_col), ("Date of Joining",doj_col), ("Gross Salary",gross_col), ("Tax",tax_col)] if col is None]
    if missing:
        flash(f"Missing required columns: {', '.join(missing)}", "danger")
        return redirect(url_for("employees"))

    added = 0
    for r in range(header_row + 1, ws.max_row + 1):
        name = str(ws.cell(r, name_col).value or "").strip()
        if not name:
            continue
        desig = str(ws.cell(r, desig_col).value or "").strip() or "Employee"
        doi_val = ws.cell(r, doj_col).value
        doj = parse_date_flexible(doi_val, default=dt.date.today())
        gross = d(ws.cell(r, gross_col).value or 0)
        tax = d(ws.cell(r, tax_col).value or 0)
        city = str(ws.cell(r, city_col).value or "").strip().title() if city_col else default_city
        if city not in CITIES:
            city = default_city
        emp = Employee(
            sr=next_sr(),
            name=name,
            designation=desig,
            date_of_joining=doj,
            gross_salary=gross,
            tax=tax,
            city=city,
            is_active=True
        )
        db.session.add(emp)
        added += 1
    db.session.commit()
    flash(f"Imported {added} employees.", "success")
    return redirect(url_for("employees"))

def sync_employee_tax_to_open_payrolls(employee):
    open_status = ["DRAFT", "REJECTED_BY_HR"]
    items = PayrollItem.query.join(Payroll, PayrollItem.payroll_id == Payroll.id) \
        .filter(PayrollItem.employee_id == employee.id, Payroll.status.in_(open_status)).all()
    for it in items:
        it.tax_deduction = d(employee.tax)
        it.recalc()
    if items:
        db.session.commit()

@app.route("/employees/<int:eid>/edit", methods=["GET", "POST"])
@login_required
@role_required("accounts", "superadmin")
def employees_edit(eid):
    e = Employee.query.get_or_404(eid)
    if request.method == "POST":
        e.name = request.form.get("name", e.name).strip()
        e.designation = request.form.get("designation", e.designation).strip()
        e.city = (request.form.get("city") or e.city).strip()
        if e.city not in CITIES: e.city = "Lahore"
        doj = request.form.get("doj")
        try:
            e.date_of_joining = dt.datetime.strptime(doj, "%Y-%m-%d").date()
        except Exception:
            flash("Invalid Date of Joining.", "danger")
            return redirect(url_for("employees_edit", eid=eid))
        e.gross_salary = d(request.form.get("gross", e.gross_salary))
        e.tax = d(request.form.get("tax", e.tax))
        db.session.commit()
        sync_employee_tax_to_open_payrolls(e)
        flash("Employee updated. Draft payrolls synced with new tax.", "success")
        return redirect(url_for("employees"))
    return render_template_string(EMPLOYEE_EDIT_TEMPLATE, e=e, user=current_user(), logo_url=logo_url(), CITIES=CITIES)

@app.route("/employees/delete/<int:eid>", methods=["POST"])
@login_required
def employees_delete(eid):
    e = Employee.query.get_or_404(eid)
    city = e.city   # ✅ remember city before delete
    db.session.delete(e)
    db.session.commit()
    resequence_city(city)   # ✅ fix sr numbers for that city
    flash("Employee deleted successfully", "success")
    return redirect(url_for("employees"))


@app.route("/employees/toggle/<int:eid>", methods=["POST"])
@login_required
def employees_toggle_active(eid):
    e = Employee.query.get_or_404(eid)
    e.is_active = not e.is_active
    db.session.commit()
    resequence_city(e.city)   # ✅ fix sr numbers for that city
    flash("Employee status updated", "success")
    return redirect(url_for("employees"))

# ----- Profile
@app.route("/profile")
@login_required
def profile():
    return render_template_string(PROFILE_TEMPLATE, user=current_user(), logo_url=logo_url())

@app.route("/profile/account", methods=["POST"])
@login_required
def update_account():
    user = current_user()
    new_username = (request.form.get("username") or "").strip()
    email = (request.form.get("email") or "").strip()
    if not new_username:
        flash("Username is required.", "danger")
        return redirect(url_for("profile"))
    existing = User.query.filter(User.username == new_username, User.id != user.id).first()
    if existing:
        flash("Username already taken.", "danger")
        return redirect(url_for("profile"))
    user.username = new_username
    user.email = email or None
    db.session.commit()
    flash("Account info updated.", "success")
    return redirect(url_for("profile"))

@app.route("/profile/password", methods=["POST"])
@login_required
def change_password():
    user = current_user()
    cur = request.form.get("cur", "")
    new = request.form.get("new", "")
    if not user.check_password(cur):
        flash("Current password is incorrect.", "danger")
        return redirect(url_for("profile"))
    if not new or len(new) < 4:
        flash("New password must be at least 4 characters.", "danger")
        return redirect(url_for("profile"))
    user.set_password(new)
    db.session.commit()
    flash("Password updated.", "success")
    return redirect(url_for("profile"))

@app.route("/profile/signature", methods=["POST"])
@login_required
def upload_signature():
    file = request.files.get("file")
    if not file:
        flash("No file selected.", "danger")
        return redirect(url_for("profile"))
    if not file.filename.lower().endswith(".png"):
        flash("Please upload a PNG file.", "danger")
        return redirect(url_for("profile"))
    filename = secure_filename(f"{current_user().username}.png")
    path = os.path.join(UPLOAD_DIR, filename)
    file.save(path)
    user = current_user()
    user.signature_filename = filename
    db.session.commit()
    flash("Signature uploaded.", "success")
    return redirect(url_for("profile"))

# ----- Admin Users (Super Admin)
@app.route("/admin/users")
@login_required
@role_required("superadmin")
def admin_users():
    users = User.query.order_by(User.id.asc()).all()
    roles = ["accounts", "hr", "countryhead", "ceo", "superadmin"]
    return render_template_string(USERS_TEMPLATE, users=users, roles=roles, user=current_user(), logo_url=logo_url())

@app.route("/admin/users/add", methods=["POST"])
@login_required
@role_required("superadmin")
def admin_users_add():
    username = (request.form.get("username") or "").strip()
    email = (request.form.get("email") or "").strip()
    role = (request.form.get("role") or "").strip()
    pwd = request.form.get("password") or ""
    if not username or not role or not pwd:
        flash("Username, role and password are required.", "danger")
        return redirect(url_for("admin_users"))
    if User.query.filter_by(username=username).first():
        flash("Username already exists.", "danger")
        return redirect(url_for("admin_users"))
    u = User(username=username, role=role, email=(email or None))
    u.set_password(pwd)
    db.session.add(u)
    db.session.commit()
    flash("User created.", "success")
    return redirect(url_for("admin_users"))

@app.route("/admin/users/<int:uid>/update", methods=["POST"])
@login_required
@role_required("superadmin")
def admin_users_update(uid):
    u = User.query.get_or_404(uid)
    new_username = (request.form.get("username") or "").strip()
    new_email = (request.form.get("email") or "").strip()
    new_role = (request.form.get("role") or "").strip()
    if not new_username or not new_role:
        flash("Username and role are required.", "danger")
        return redirect(url_for("admin_users"))
    exists = User.query.filter(User.username == new_username, User.id != u.id).first()
    if exists:
        flash("Username already taken.", "danger")
        return redirect(url_for("admin_users"))
    u.username = new_username
    u.email = new_email or None
    u.role = new_role
    db.session.commit()
    flash("User updated.", "success")
    return redirect(url_for("admin_users"))

@app.route("/admin/users/<int:uid>/reset-password", methods=["POST"])
@login_required
@role_required("superadmin")
def admin_users_reset_password(uid):
    u = User.query.get_or_404(uid)
    new_pwd = request.form.get("new_password") or ""
    if len(new_pwd) < 4:
        flash("New password must be at least 4 characters.", "danger")
        return redirect(url_for("admin_users"))
    u.set_password(new_pwd)
    db.session.commit()
    flash("Password reset.", "success")
    return redirect(url_for("admin_users"))

# ----- Payrolls
@app.route("/payroll/new", methods=["POST"])
@login_required
@role_required("accounts", "superadmin")
def new_payroll():
    month = int(request.form.get("month"))
    year = int(request.form.get("year"))
    city = (request.form.get("city") or "Lahore").strip()
    if city not in CITIES:
        city = "Lahore"

    employee_id = request.form.get("employee_id")

    # Block duplicate payroll only if this is a full payroll (no single-employee selected)
    if not employee_id:
        existing = Payroll.query.filter_by(month=month, year=year, city=city).first()
       
    p = Payroll(
        month=month,
        year=year,
        city=city,
        status="DRAFT",
        created_by_id=current_user().id
    )
    db.session.add(p)
    db.session.flush()

    if employee_id:
        try:
            eid = int(employee_id)
        except Exception:
            eid = None
        if eid:
            e = Employee.query.get(eid)
            if e and e.is_active and e.city == city:
                it = PayrollItem(
                    payroll_id=p.id,
                    employee_id=e.id,
                    gross_salary=e.gross_salary,
                    hours_absent_count=0,
                    day_absent_count=0,
                    mobile_deduction=0,
                    dispatch_return_deduction=0,
                    tax_deduction=e.tax or 0,
                    advance_loan_deduction=0,
                    last_month_salary=0
                )
                it.recalc()
                db.session.add(it)
    else:
        for e in Employee.query.filter_by(is_active=True, city=city).order_by(
            Employee.sr.asc().nulls_last(), Employee.id.asc()
        ).all():
            it = PayrollItem(
                payroll_id=p.id,
                employee_id=e.id,
                gross_salary=e.gross_salary,
                hours_absent_count=0,
                day_absent_count=0,
                mobile_deduction=0,
                dispatch_return_deduction=0,
                tax_deduction=e.tax or 0,
                advance_loan_deduction=0,
                last_month_salary=0
            )
            it.recalc()
            db.session.add(it)

    db.session.commit()
    flash(f"Payroll created for {city}.", "success")
    return redirect(url_for("payroll_detail", pid=p.id))

@app.route("/payroll/<int:pid>/delete", methods=["POST"])
@login_required
@role_required("superadmin")
def payroll_delete(pid):
    p = Payroll.query.get_or_404(pid)
    pwd = request.form.get("password", "")
    if not current_user().check_password(pwd):
        flash("Password incorrect.", "danger")
        return redirect(request.referrer or url_for("payroll_detail", pid=pid))
    db.session.delete(p)
    db.session.commit()
    flash("Payroll permanently deleted.", "success")
    return redirect(url_for("dashboard"))

@app.route("/payroll/<int:pid>")
@login_required
def payroll_detail(pid):
    user = current_user()
    p = Payroll.query.get_or_404(pid)

    if user.role == "hr":
        if p.status not in ["SUBMITTED_HR", "APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("HR can only view payrolls submitted to HR.", "danger")
            return redirect(url_for("dashboard"))

    if user.role == "countryhead":
        if p.status not in ["APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("Country Head can only view payrolls approved by HR.", "danger")
            return redirect(url_for("dashboard"))

    if user.role == "ceo":
        if p.status not in ["APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("CEO can only view payrolls approved by Country Head.", "danger")
            return redirect(url_for("dashboard"))

    items = PayrollItem.query.filter_by(payroll_id=pid).join(Employee).order_by(Employee.sr.asc().nulls_last(), Employee.id.asc()).all()

    can_edit = user.role in ["accounts", "superadmin"] and p.status in ["DRAFT", "REJECTED_BY_HR"]
    is_hr = user.role == "hr"
    show_submit_to_hr = user.role in ["accounts", "superadmin"] and p.status in ["DRAFT", "REJECTED_BY_HR"]
    show_hr_actions = user.role == "hr" and p.status == "SUBMITTED_HR"
    show_ch_action = user.role == "countryhead" and p.status == "APPROVED_BY_HR"
    show_ceo_action = False  # CEO step disabled

    for it in items:
        it.recalc()
    db.session.commit()

    totals = compute_totals(items)

    accounts_user = User.query.filter_by(role="accounts").first()
    hr_user = User.query.filter_by(role="hr").first()
    ch_user = User.query.filter_by(role="countryhead").first()
    ceo_user = User.query.filter_by(role="ceo").first()

    accounts_sig = accounts_user.signature_url() if p.accounts_signed_at and accounts_user else None
    hr_sig = hr_user.signature_url() if p.hr_signed_at and hr_user else None
    ch_sig = ch_user.signature_url() if p.ch_signed_at and ch_user else None
    ceo_sig = ceo_user.signature_url() if p.ceo_signed_at and ceo_user else None

    return render_template_string(PAYROLL_DETAIL_TEMPLATE,
                                  payroll=p, items=items, STATUS=STATUS,
                                  can_edit=can_edit, is_hr=is_hr, CITIES=CITIES,
                                  show_submit_to_hr=show_submit_to_hr,
                                  show_hr_actions=show_hr_actions,
                                  show_ch_action=show_ch_action,
                                  show_ceo_action=show_ceo_action,
                                  totals=totals,
                                  accounts_sig=accounts_sig, hr_sig=hr_sig, ch_sig=ch_sig, ceo_sig=ceo_sig,
                                  user=user, logo_url=logo_url())

@app.route("/payroll/<int:pid>/print")
@login_required
def payroll_print(pid):
    user = current_user()
    p = Payroll.query.get_or_404(pid)
    if user.role == "hr":
        if p.status not in ["SUBMITTED_HR", "APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("HR can only view payrolls submitted to HR.", "danger")
            return redirect(url_for("dashboard"))
    elif user.role == "countryhead":
        if p.status not in ["APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("Country Head can only view payrolls approved by HR.", "danger")
            return redirect(url_for("dashboard"))
    elif user.role == "ceo":
        if p.status not in ["APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("CEO can only view payrolls approved by Country Head.", "danger")
            return redirect(url_for("dashboard"))

    items = PayrollItem.query.filter_by(payroll_id=pid).join(Employee).order_by(
        Employee.sr.asc().nulls_last(), Employee.id.asc()
    ).all()
    for it in items:
        it.recalc()
    db.session.commit()

    totals = compute_totals(items)

    accounts_user = User.query.filter_by(role="accounts").first()
    hr_user = User.query.filter_by(role="hr").first()
    ch_user = User.query.filter_by(role="countryhead").first()
    ceo_user = User.query.filter_by(role="ceo").first()

    accounts_sig = accounts_user.signature_url() if p.accounts_signed_at and accounts_user else None
    hr_sig = hr_user.signature_url() if p.hr_signed_at and hr_user else None
    ch_sig = ch_user.signature_url() if p.ch_signed_at and ch_user else None
    ceo_sig = ceo_user.signature_url() if p.ceo_signed_at and ceo_user else None

    # Hide flags (only for Print)
    hide_hours_cnt = (totals["hours_cnt"] == 0)
    hide_hours_ded = (totals["had"] == 0)
    hide_mobile = (totals["mobile"] == 0)
    hide_dispatch = (totals["dispatch"] == 0)
    hide_per_hour = hide_hours_cnt  # as requested

    return render_template_string(
        PAYROLL_PRINT_TEMPLATE,
        payroll=p,
        items=items,
        STATUS=STATUS,
        totals=totals,
        accounts_sig=accounts_sig,
        hr_sig=hr_sig,
        ch_sig=ch_sig,
        ceo_sig=ceo_sig,
        user=user,
        logo_url=logo_url(),
        # pass flags
        hide_per_hour=hide_per_hour,
        hide_hours_cnt=hide_hours_cnt,
        hide_hours_ded=hide_hours_ded,
        hide_mobile=hide_mobile,
        hide_dispatch=hide_dispatch
    )

@app.route("/payroll/<int:pid>/slips")
@login_required
def payroll_slips(pid):
    user = current_user()
    p = Payroll.query.get_or_404(pid)
    if user.role == "hr":
        if p.status not in ["SUBMITTED_HR", "APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("HR can only view payrolls submitted to HR.", "danger")
            return redirect(url_for("dashboard"))
    elif user.role == "countryhead":
        if p.status not in ["APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("Country Head can only view payrolls approved by HR.", "danger")
            return redirect(url_for("dashboard"))
    elif user.role == "ceo":
        if p.status not in ["APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("CEO can only view payrolls approved by Country Head.", "danger")
            return redirect(url_for("dashboard"))

    items = PayrollItem.query.filter_by(payroll_id=pid).join(Employee).order_by(Employee.sr.asc().nulls_last(), Employee.id.asc()).all()
    for it in items:
        it.recalc()
    db.session.commit()

    month_year = dt.date(p.year, p.month, 1).strftime("%B %Y")
    return render_template_string(
        SALARY_SLIPS_TEMPLATE,
        payroll=p,
        items=items,
        month_year=month_year,
        user=user,
        logo_url=logo_url(),
        STATUS=STATUS  # <-- needed by TOPBAR
    )

@app.route("/payroll/<int:pid>/save", methods=["POST"])
@login_required
@role_required("accounts", "superadmin")
def payroll_save(pid):
    p = Payroll.query.get_or_404(pid)
    if p.status not in ["DRAFT", "REJECTED_BY_HR"]:
        flash("This payroll is locked for editing.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))

    items = PayrollItem.query.filter_by(payroll_id=pid).all()
    for it in items:
        it.gross_salary = d(request.form.get(f"item-{it.id}-gross", it.gross_salary))
        it.hours_absent_count = d(request.form.get(f"item-{it.id}-hours_absent", it.hours_absent_count))
        it.day_absent_count = d(request.form.get(f"item-{it.id}-days_absent", it.day_absent_count))
        it.mobile_deduction = d(request.form.get(f"item-{it.id}-mobile", it.mobile_deduction))
        it.dispatch_return_deduction = d(request.form.get(f"item-{it.id}-dispatch", it.dispatch_return_deduction))
        it.tax_deduction = d(request.form.get(f"item-{it.id}-tax", it.tax_deduction))
        it.advance_loan_deduction = d(request.form.get(f"item-{it.id}-loan", it.advance_loan_deduction))
        it.last_month_salary = d(request.form.get(f"item-{it.id}-last", it.last_month_salary))
        it.remarks_accounts = request.form.get(f"item-{it.id}-remarks", it.remarks_accounts)

        # NEW: pf_manual handling: empty string -> None (no override), otherwise numeric
        pf_val = request.form.get(f"item-{it.id}-pf_manual", None)
        if pf_val is None or pf_val == "":
            it.pf_manual = None
        else:
            it.pf_manual = d(pf_val)

        it.recalc()
    p.updated_at = now()
    db.session.commit()
    flash("Saved.", "success")
    return redirect(url_for("payroll_detail", pid=pid))

@app.route("/payroll/<int:pid>/submit-to-hr", methods=["POST"])
@login_required
@role_required("accounts", "superadmin")
def submit_to_hr(pid):
    p = Payroll.query.get_or_404(pid)
    if p.status not in ["DRAFT", "REJECTED_BY_HR"]:
        flash("Cannot submit in the current status.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))
    pwd = request.form.get("password", "")
    if not current_user().check_password(pwd):
        flash("Password incorrect.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))

    bypass = request.form.get("bypass_hr")
    if bypass:
        p.status = "APPROVED_BY_HR"
        p.accounts_signed_at = now()   # ensure accounts signs
        p.updated_at = now()
        db.session.commit()
        flash("Submitted. HR bypassed — Sent to Country Head.", "success")
        return redirect(url_for("payroll_detail", pid=pid))

    p.status = "SUBMITTED_HR"
    p.accounts_signed_at = now()
    p.updated_at = now()
    db.session.commit()
    flash("Submitted to HR.", "success")
    return redirect(url_for("payroll_detail", pid=pid))

# HR remarks autosave (AJAX)
@app.route("/payroll/<int:pid>/hr/remarks-ajax", methods=["POST"])
@login_required
@role_required("hr")
def hr_save_remarks_ajax(pid):
    p = Payroll.query.get_or_404(pid)
    if p.status != "SUBMITTED_HR":
        return {"ok": False, "msg": "Invalid status"}, 400
    data = request.get_json(silent=True) or {}
    try:
        item_id = int(data.get("item_id", 0))
    except Exception:
        return {"ok": False, "msg": "Bad item id"}, 400
    text = (data.get("remarks") or "").strip()
    it = PayrollItem.query.filter_by(payroll_id=pid, id=item_id).first()
    if not it:
        return {"ok": False, "msg": "Item not found"}, 404
    it.remarks_hr = text
    db.session.commit()
    return {"ok": True}

@app.route("/payroll/<int:pid>/hr/approve", methods=["POST"])
@login_required
@role_required("hr")
def hr_approve(pid):
    p = Payroll.query.get_or_404(pid)
    if p.status != "SUBMITTED_HR":
        flash("Invalid status.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))
    pwd = request.form.get("password", "")
    if not current_user().check_password(pwd):
        flash("Password incorrect.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))
    p.status = "APPROVED_BY_HR"
    p.hr_signed_at = now()
    p.updated_at = now()
    db.session.commit()
    flash("HR approved. Sent to Country Head.", "success")
    return redirect(url_for("payroll_detail", pid=pid))

@app.route("/payroll/<int:pid>/hr/reject", methods=["POST"])
@login_required
@role_required("hr")
def hr_reject(pid):
    p = Payroll.query.get_or_404(pid)
    if p.status != "SUBMITTED_HR":
        flash("Invalid status.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))
    pwd = request.form.get("password", "")
    if not current_user().check_password(pwd):
        flash("Password incorrect.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))
    reason = request.form.get("reason", "").strip() or "No reason provided."
    p.status = "REJECTED_BY_HR"
    p.hr_reject_reason = reason
    p.updated_at = now()
    db.session.commit()
    flash("Rejected back to Accounts.", "success")
    return redirect(url_for("payroll_detail", pid=pid))

@app.route("/payroll/<int:pid>/ch/approve", methods=["POST"])
@login_required
@role_required("countryhead")
def ch_approve(pid):
    p = Payroll.query.get_or_404(pid)
    if p.status != "APPROVED_BY_HR":
        flash("Invalid status.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))
    pwd = request.form.get("password", "")
    if not current_user().check_password(pwd):
        flash("Password incorrect.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))
    # Finalize at CH approval
    p.status = "APPROVED_BY_CH"
    p.ch_signed_at = now()
    p.updated_at = now()
    db.session.commit()
    flash("Approved by Country Head. Payroll finalized.", "success")
    return redirect(url_for("payroll_detail", pid=pid))

# CEO approval route removed — CEO step disabled. CEO remains read-only.

@app.route("/payroll/<int:pid>/discard", methods=["POST"])
@login_required
@role_required("accounts", "superadmin")
def payroll_discard(pid):
    p = Payroll.query.get_or_404(pid)
    if p.status != "DRAFT":
        flash("Only draft payrolls can be discarded.", "danger")
        return redirect(url_for("payroll_detail", pid=pid))
    db.session.delete(p)
    db.session.commit()
    flash("Draft payroll discarded.", "success")
    return redirect(url_for("dashboard"))

# ----- Export to Excel (with signatures)
@app.route("/payroll/<int:pid>/export.xlsx")
@login_required
def payroll_export_excel(pid):
    user = current_user()
    p = Payroll.query.get_or_404(pid)

    if user.role == "hr":
        if p.status not in ["SUBMITTED_HR", "APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("HR can only export payrolls submitted to HR.", "danger")
            return redirect(url_for("dashboard"))
    elif user.role == "countryhead":
        if p.status not in ["APPROVED_BY_HR", "APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("Country Head can only export payrolls approved by HR.", "danger")
            return redirect(url_for("dashboard"))
    elif user.role == "ceo":
        if p.status not in ["APPROVED_BY_CH", "APPROVED_BY_CEO"]:
            flash("CEO can only export payrolls approved by Country Head.", "danger")
            return redirect(url_for("dashboard"))

    items = PayrollItem.query.filter_by(payroll_id=pid).join(Employee).order_by(Employee.sr.asc().nulls_last(), Employee.id.asc()).all()
    for it in items:
        it.recalc()
    totals = compute_totals(items)

    if not Workbook:
        flash("Install openpyxl to export Excel (pip install openpyxl pillow).", "danger")
        return redirect(url_for("payroll_detail", pid=pid))

    wb = Workbook()
    ws = wb.active
    ws.title = f"{p.city} {p.month:02d}-{p.year}"

    headers = [
        "SR", "NAME", "DESIGNATION", "Date Of Joining",
        "BASIC", "HOUSE RENT", "UTILITY",
        "GROSS SALARY", "NET PAYABLE", "PF (5% BASIC)",
        "Per Day", "Per Hour",
        "Hours Absent", "Hours Absent Deduction",
        "Days Absent", "Days Absent Deduction",
        "Mobile Deduction", "Dispatch Returns Deduction",
        "Net Paid", "Tax Deduction", "Advance/Loan Deduction", "Last Month Salary",
        "Final Net Paid", "REMARKS"
    ]
    ws.append(headers)

    for it in items:
        emp = it.employee
        ws.append([
            emp.sr or "", emp.name, emp.designation, str(emp.date_of_joining),
            float(it.basic or 0), float(it.house_rent or 0), float(it.utility or 0),
            float(it.gross_salary or 0), float(it.net_payable or 0), float(it.pf_contribution or 0),
            float(it.per_day_salary or 0), float(it.per_hour_salary or 0),
            float(it.hours_absent_count or 0), float(it.hours_absent_deduction or 0),
            float(it.day_absent_count or 0), float(it.day_absent_deduction or 0),
            float(it.mobile_deduction or 0), float(it.dispatch_return_deduction or 0),
            float(it.net_paid or 0), float(it.tax_deduction or 0), float(it.advance_loan_deduction or 0),
            float(it.last_month_salary or 0), float(it.final_net_paid or 0),
            " | ".join([x for x in [(it.remarks_accounts or ""), (it.remarks_hr or "")] if x])
        ])

    ws.append([])
    ws.append([
        "", "", "", "TOTALS",
        float(totals["basic"]), float(totals["hr"]), float(totals["util"]),
        float(totals["gross"]), float(totals["np"]), float(totals["pf"]),
        float(totals["perday"]), float(totals["perhour"]),
        float(totals["hours_cnt"]), float(totals["had"]),
        float(totals["days_cnt"]), float(totals["dad"]),
        float(totals["mobile"]), float(totals["dispatch"]),
        float(totals["net"]), float(totals["tax"]), float(totals["loan"]),
        float(totals["lms"]), float(totals["final"]), ""
    ])

    # Column widths
    from openpyxl.utils import get_column_letter
    widths = [6, 26, 22, 12, 12, 14, 12, 14, 14, 12, 12, 12, 12, 14, 12, 14, 14, 16, 12, 12, 16, 14, 16, 22]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    # Optional: embed signatures for steps that are digitally signed (Accounts/HR/CH only)
    try:
        row_start = ws.max_row + 3
        slots = [
            ("Prepared By — Manager Accounts", "accounts", p.accounts_signed_at, 2),
            ("Checked By — Manager HR", "hr", p.hr_signed_at, 8),
            ("Verified By — Country Head", "countryhead", p.ch_signed_at, 14),
            # CEO step removed from Excel; CEO signs manually on paper/print
        ]
        for label, role, signed_at, col in slots:
            if not signed_at:
                continue
            u = User.query.filter_by(role=role).first()
            if not u:
                continue
            path = u.signature_path()
            if not (path and os.path.exists(path) and XLImage):
                continue
            
            from openpyxl.utils import get_column_letter as col_letter
            anchor = f"{col_letter(col)}{row_start}"
            ws.add_image(img, anchor)
        for r in range(row_start, row_start+7):
            ws.row_dimensions[r].height = 20
    except Exception:
        pass

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    fname = f"Salary_{p.city}_{p.year}-{p.month:02d}.xlsx"
    return send_file(bio, as_attachment=True, download_name=fname, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ----- Error
@app.errorhandler(413)
def too_large(e):
    flash("File too large.", "danger")
    return redirect(url_for("profile"))


# ----- Run
if __name__ == "__main__":

    app.run(debug=True)
