from flask_wtf.csrf import CSRFProtect, CSRFError
from datetime import datetime, timedelta, date, time
import re
import calendar
from types import SimpleNamespace
from io import BytesIO
from zoneinfo import ZoneInfo
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, flash, abort, send_file
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook, load_workbook
from collections import Counter
import os
import smtplib
from email.message import EmailMessage
from flask import Flask, render_template, request, redirect, url_for, flash, abort, send_file, session
import os
import secrets


app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-change-me-later")
app.config["WTF_CSRF_TIME_LIMIT"] = None   # the token lasts as long as the login
csrf = CSRFProtect(app)
HTTPS_ONLY = os.environ.get("HTTPS_ONLY") == "1"   # set to 1 on the server only

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,          # page scripts can't read the login cookie
    SESSION_COOKIE_SAMESITE="Lax",         # other websites can't send it with their forms
    SESSION_COOKIE_SECURE=HTTPS_ONLY,      # online: only sent over HTTPS
    REMEMBER_COOKIE_SECURE=HTTPS_ONLY,
    PERMANENT_SESSION_LIFETIME=timedelta(hours=2),   # logged out after 2 hours of no activity
    MAX_CONTENT_LENGTH=5 * 1024 * 1024,              # uploads up to 5 MB
)


@app.before_request
def keep_session_fresh():
    session.permanent = True               # the 2-hour timer restarts on every click


@app.errorhandler(413)
def too_large(e):
    flash("That file is too big. The limit is 5 MB.")
    return redirect(request.referrer or url_for("home"))


@app.after_request
def security_headers(response):
    response.headers["X-Frame-Options"] = "DENY"                    # no hiding the app inside another site
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "same-origin"
    return response

HTTPS_ONLY = os.environ.get("HTTPS_ONLY") == "1"   # set to 1 on the server only

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=HTTPS_ONLY,
    REMEMBER_COOKIE_SECURE=HTTPS_ONLY,
    PERMANENT_SESSION_LIFETIME=timedelta(hours=2),
    MAX_CONTENT_LENGTH=5 * 1024 * 1024,
)


@app.errorhandler(CSRFError)
def csrf_error(e):
    flash("That form expired or wasn't valid. Please try again.")
    return redirect(request.referrer or url_for("home"))


app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///attendance.db"
db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"

PH_TZ = ZoneInfo("Asia/Manila")

def now_ph():
    return datetime.now(PH_TZ).replace(tzinfo=None)
def open_record(emp):
    """The latest clock-in without a clock-out, from the last 20 hours."""
    return (
        Attendance.query.filter_by(employee_id=emp.id)
        .filter(Attendance.clock_in.isnot(None))
        .filter(Attendance.clock_out.is_(None))
        .filter(Attendance.clock_in >= now_ph() - timedelta(hours=20))
        .order_by(Attendance.clock_in.desc())
        .first()
    )


# ---------- TABLES ----------

class Employee(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_no = db.Column(db.String(20), unique=True, nullable=False)
    first_name = db.Column(db.String(50), nullable=False)
    last_name = db.Column(db.String(50), nullable=False)
    email = db.Column(db.String(120))
    department = db.Column(db.String(50))
    position = db.Column(db.String(50))
    is_active = db.Column(db.Boolean, default=True)
    supervisor_id = db.Column(db.Integer, db.ForeignKey("employee.id"))
    final_approver_id = db.Column(db.Integer, db.ForeignKey("employee.id"))

    supervisor = db.relationship("Employee", remote_side=[id], foreign_keys=[supervisor_id])
    final_approver = db.relationship("Employee", remote_side=[id], foreign_keys=[final_approver_id])


class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(20), nullable=False, default="employee")
    employee_id = db.Column(db.Integer, db.ForeignKey("employee.id"))
    employee = db.relationship("Employee")
    must_change_password = db.Column(db.Boolean, nullable=False, default=False)
    failed_logins = db.Column(db.Integer, nullable=False, default=0)
    locked_until = db.Column(db.DateTime)


class Attendance(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.Integer, db.ForeignKey("employee.id"), nullable=False)
    date = db.Column(db.Date, nullable=False)
    clock_in = db.Column(db.DateTime)
    clock_out = db.Column(db.DateTime)
    status = db.Column(db.String(20))
    schedule = db.Column(db.String(30))

class LeaveRequest(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.Integer, db.ForeignKey("employee.id"), nullable=False)
    leave_type = db.Column(db.String(10), nullable=False)
    start_date = db.Column(db.Date, nullable=False)
    end_date = db.Column(db.Date, nullable=False)
    reason = db.Column(db.String(255))
    status = db.Column(db.String(10), nullable=False, default="pending")
    stage = db.Column(db.String(10), default="final")      # "first" or "final"
    filed_at = db.Column(db.DateTime, nullable=False)
    first_by_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    first_at = db.Column(db.DateTime)
    decided_by_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    decided_at = db.Column(db.DateTime)
    change_type = db.Column(db.String(10))      # None, "cancel" or "move"
    new_date = db.Column(db.Date)               # only for "move" requests
    change_requested_at = db.Column(db.DateTime)

    employee = db.relationship("Employee")
    first_by = db.relationship("User", foreign_keys=[first_by_id])
    decided_by = db.relationship("User", foreign_keys=[decided_by_id])

    @property
    def days(self):
        return (self.end_date - self.start_date).days + 1

class Schedule(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.Integer, db.ForeignKey("employee.id"), nullable=False)
    date = db.Column(db.Date, nullable=False)
    shift = db.Column(db.String(20), nullable=False)   # e.g. "3PM-12AM" or "OFF"
    note = db.Column(db.String(10))                     # later: SS, USS, SO, USO after a swap

    employee = db.relationship("Employee")

    __table_args__ = (db.UniqueConstraint("employee_id", "date"),)

class ShiftType(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    code = db.Column(db.String(20), unique=True, nullable=False)   # e.g. "0915-1815"

class SwapRequest(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    swap_type = db.Column(db.String(5), nullable=False)        # SS, USS, SO, USO
    requester_id = db.Column(db.Integer, db.ForeignKey("employee.id"), nullable=False)
    partner_id = db.Column(db.Integer, db.ForeignKey("employee.id"), nullable=False)
    date1 = db.Column(db.Date, nullable=False)    # SS: the date / SO: requester's OFF day
    date2 = db.Column(db.Date)                    # SO only: partner's OFF day
    reason = db.Column(db.String(255))
    status = db.Column(db.String(20), nullable=False, default="waiting_partner")
    filed_at = db.Column(db.DateTime, nullable=False)
    partner_answered_at = db.Column(db.DateTime)
    decided_by_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    decided_at = db.Column(db.DateTime)

    requester = db.relationship("Employee", foreign_keys=[requester_id])
    partner = db.relationship("Employee", foreign_keys=[partner_id])
    decided_by = db.relationship("User")


MAX_LOGIN_TRIES = 5
LOCK_MINUTES = 15

@login_manager.user_loader
def load_user(user_id):
    return db.session.get(User, int(user_id))

ROLES = ["admin", "manager", "employee"]


def role_required(*roles):
    def decorator(view):
        @wraps(view)
        @login_required
        def wrapped(*args, **kwargs):
            if current_user.role not in roles:
                abort(403)
            return view(*args, **kwargs)
        return wrapped
    return decorator


@app.errorhandler(403)
def forbidden(e):
    return render_template("403.html"), 403


# ---------- PAGES ----------

@app.route("/")
@login_required
def home():
    total = Employee.query.count()
    emp = current_user.employee
    current = None
    today_record = None
    recent = []
    if emp:
        today = now_ph().date()
        current = open_record(emp)
        today_record = Attendance.query.filter_by(employee_id=emp.id, date=today).first()
        recent = (
            Attendance.query.filter_by(employee_id=emp.id)
            .order_by(Attendance.date.desc())
            .limit(7)
            .all()
        )
    return render_template(
        "home.html", total=total, emp=emp, current=current,
        today_record=today_record, recent=recent,
    )

def next_employee_no():
    """The highest numeric Employee No + 1, padded to 4 digits. Non-numeric numbers are ignored."""
    numbers = [int(no) for (no,) in db.session.query(Employee.employee_no) if no and no.isdigit()]
    return f"{max(numbers, default=0) + 1:04d}"

STATUS_CODES = [
    "OFF", "SL", "VL", "SPL", "SLOP", "UA", "DA", "ABSENT", "SWAP",
    "LH", "SH", "CTO", "PTO", "GP", "OFFSET", "NO DUTY", "VIP DUTY",
    "NCNS", "AA", "EXTRA OFF"
]

PUNCH_RE = re.compile(r"^(\d{4})-(\d{4})$")
SHIFT_RE = re.compile(r"^([01]\d|2[0-3])[0-5]\d-([01]\d|2[0-3])[0-5]\d$")
SHIFT_LENGTHS = [9, 10]   # allowed shift lengths in hours, including the 1-hour break

def parse_shift(shift):
    """'0915-1815' -> (09:15, 18:15). None if it isn't a shift (like OFF)."""
    if not shift:
        return None
    shift = shift.strip().replace(" ", "")
    if not SHIFT_RE.match(shift):
        return None
    first, last = shift.split("-")
    return time(int(first[:2]), int(first[2:])), time(int(last[:2]), int(last[2:]))


def shift_start(shift):
    times = parse_shift(shift)
    return times[0] if times else None


def shift_hours(shift):
    """'0915-1915' -> 10.0, '11PM-8AM' -> 9.0 (works across midnight)."""
    times = parse_shift(shift)
    if not times:
        return None
    begin = times[0].hour * 60 + times[0].minute
    end = times[1].hour * 60 + times[1].minute
    return ((end - begin) % (24 * 60)) / 60


def shift_choices():
    """The dropdown list on Edit this week, sorted by start time, with OFF last."""
    codes = {s.code for s in ShiftType.query.all()}
    codes |= {row[0] for row in db.session.query(Schedule.shift).distinct()}
    codes.discard("OFF")
    return sorted(codes, key=lambda c: (shift_start(c) or time(0), c)) + ["OFF"]

# ---------- LEAVE SETTINGS ----------

LEAVE_TYPES = {
    "VL": "Vacation Leave",
    "UVL": "Unplanned Vacation Leave",
    "SL": "Sick Leave",
    "SPL": "Special Privilege Leave",
    "BL": "Bereavement Leave",
    "CTO": "Compensatory Time Off",
    "UCTO": "Unplanned Compensatory Time Off",
    "PTO": "Paid Time Off",
    "OFFSET": "Offset",
    "EXTRA OFF": "Extra Off",
}

# which credit "pool" each leave type uses (types not listed = no limit)
LEAVE_POOL = {"VL": "VL", "UVL": "VL", "SL": "SL", "SPL": "SPL", "BL": "BL",}

# max days per credit period for each pool
LEAVE_LIMITS = {"VL": 10, "SL": 10, "SPL": 5, "BL": 5}

# what a day becomes when the pool is used up (pools not listed = can't approve)
WITHOUT_PAY = {"VL": "VLOP", "SL": "SLOP"}

# (month, day) each pool's credits reset
POOL_RESET = {"VL": (11, 26), "SL": (12, 11), "SPL": (1, 1), "BL": (1, 1)}

# what employees can pick when filing (UVL is decided automatically)
SHORT_NOTICE = {"VL": "UVL", "CTO": "UCTO"}
SHORT_NOTICE_DAYS = 5

FILE_CHOICES = {code: label for code, label in LEAVE_TYPES.items()
                if code not in SHORT_NOTICE.values()}


# ---------- LEAVE CREDIT HELPERS ----------

def period_start(pool, day):
    """The reset date on or before `day`. E.g. VL, Dec 3 2026 -> Nov 26 2026."""
    month, d = POOL_RESET[pool]
    start = date(day.year, month, d)
    if day < start:
        start = date(day.year - 1, month, d)
    return start


def period_end(pool, day):
    """The last day before the next reset. E.g. VL, Dec 3 2026 -> Nov 25 2027."""
    month, d = POOL_RESET[pool]
    start = period_start(pool, day)
    return date(start.year + 1, month, d) - timedelta(days=1)


def used_days(emp_id, pool, day):
    """Approved days used from a pool, in the credit period that contains `day`."""
    types = [t for t, p in LEAVE_POOL.items() if p == pool]
    return LeaveRequest.query.filter(
        LeaveRequest.employee_id == emp_id,
        LeaveRequest.status == "approved",
        LeaveRequest.leave_type.in_(types),
        LeaveRequest.start_date >= period_start(pool, day),
        LeaveRequest.start_date <= period_end(pool, day),
    ).count()


def remaining_days(emp_id, leave_type, day):
    """Credits left for this leave type, or None if it has no limit."""
    pool = LEAVE_POOL.get(leave_type)
    if pool is None:
        return None
    return LEAVE_LIMITS[pool] - used_days(emp_id, pool, day)


def balance_text(emp_id, leave_type, day):
    """Friendly text for the queue's Remaining column."""
    pool = LEAVE_POOL.get(leave_type)
    if pool is None:
        return "no limit"
    left = remaining_days(emp_id, leave_type, day)
    if left > 0:
        return f"{left} of {LEAVE_LIMITS[pool]} {pool} left"
    if pool in WITHOUT_PAY:
        return f"0 {pool} left - will be {WITHOUT_PAY[pool]}"
    return f"0 {pool} left - can't approve"

def needs_first_step(emp, leave_type):
    first, _ = APPROVAL_FLOW.get(emp.position, (None, None))
    return leave_type in TWO_STEP_TYPES and first is not None

def approver_position(leave):
    """Which position must act on this leave right now."""
    first, final = APPROVAL_FLOW.get(leave.employee.position, (None, None))
    return first if leave.stage == "first" else final


def chain_holder(emp, position):
    """Walk up emp's supervisors and return the first one holding `position`."""
    boss = emp.supervisor
    steps = 0
    while boss is not None and steps < 10:
        if boss.position == position:
            return boss
        boss = boss.supervisor
        steps += 1
    return None


def assigned_approver(leave):
    """1st step = the employee's Supervisor. Final step = the admin-picked final approver."""
    emp = leave.employee
    return emp.supervisor if leave.stage == "first" else emp.final_approver


def can_decide(leave, user):
    if user.role == "admin":
        return True
    me = user.employee
    if me is None or me.id == leave.employee_id:
        return False                      # nobody approves their own leave

    assigned = assigned_approver(leave)
    if assigned is not None:              # 1) a specific person is set: only them
        return assigned.id == me.id

    position = approver_position(leave)   # 2) otherwise: the position rules
    if position is None or me.position != position:
        return False
    holder = chain_holder(leave.employee, position)
    return holder is None or holder.id == me.id


def pending_leaves(user):
    """Leaves (and change requests) this user may act on now, first filed first."""
    rows = (
        LeaveRequest.query.filter(
            db.or_(
                LeaveRequest.status == "pending",
                db.and_(LeaveRequest.status == "approved", LeaveRequest.change_type.isnot(None)),
            )
        )
        .order_by(LeaveRequest.filed_at, LeaveRequest.start_date)
        .all()
    )
    return [lv for lv in rows if can_decide(lv, user)]

CHANGE_NOTICE_DAYS = 2

# UVL -> VL, UCTO -> CTO (the opposite of SHORT_NOTICE)
BASE_TYPE = {unplanned: planned for planned, unplanned in SHORT_NOTICE.items()}


def can_change(leave):
    """Can the employee still move or cancel this leave day?"""
    days_before = (leave.start_date - now_ph().date()).days
    return (
        leave.status in ("pending", "approved")
        and leave.change_type is None
        and days_before >= CHANGE_NOTICE_DAYS
    )


def mark_attendance(leave):
    """Put the leave type on the attendance table for each leave day."""
    day = leave.start_date
    while day <= leave.end_date:
        rec = Attendance.query.filter_by(employee_id=leave.employee_id, date=day).first()
        if rec is None:
            db.session.add(Attendance(employee_id=leave.employee_id, date=day,
                                      status=leave.leave_type))
        elif rec.clock_in is None:
            rec.status = leave.leave_type
        day += timedelta(days=1)


def clear_attendance(leave):
    """Remove the leave mark from the attendance table (if nobody clocked in that day)."""
    day = leave.start_date
    while day <= leave.end_date:
        rec = Attendance.query.filter_by(employee_id=leave.employee_id, date=day).first()
        if rec and rec.clock_in is None and rec.status == leave.leave_type:
            db.session.delete(rec)
        day += timedelta(days=1)


@app.context_processor
def inject_pending_count():
    if current_user.is_authenticated and current_user.role in ("admin", "manager"):
        count = len(pending_leaves(current_user)) + len(pending_swaps(current_user))
        return {"pending_count": count}
    return {"pending_count": 0}

# who shares a leave calendar (Admins and the General Manager see everyone)
CALENDAR_GROUPS = {
    "Floor Managers": ["Head Floor Manager", "Assistant Floor Manager"],
    "Dealers": ["Dealer"],
    "Service Managers": ["Service Manager", "Captain"],
    "Service Personnel": ["Service", "ChipRunner", "Utility"],
    "Cage Managers": ["Cage Manager", "Cage Supervisor"],
    "Cage Personnel": ["Cage Personnel"],
}

# manager groups also see their staff group (delete a line if you don't want it)
CALENDAR_ALSO_SEES = {
    "Floor Managers": ["Dealers"],
    "Service Managers": ["Service Personnel"],
    "Cage Managers": ["Cage Personnel"],
}

def sees_everyone(user):
    me = user.employee
    return user.role == "admin" or (me is not None and me.position == "General Manager")


def visible_groups(user):
    """Names of the calendar groups this user may see (used for the radio buttons)."""
    if sees_everyone(user):
        return list(CALENDAR_GROUPS)
    me = user.employee
    if me is None:
        return []
    for name, positions in CALENDAR_GROUPS.items():
        if me.position in positions:
            return [name] + CALENDAR_ALSO_SEES.get(name, [])
    return []


def calendar_employee_ids(user, group="all"):
    """Employee ids to show on the calendar. None = everyone (no filter)."""
    allowed = visible_groups(user)
    if group != "all":
        if group not in allowed:
            abort(403)                  # can't peek at a group you're not allowed to see
        groups = [group]
    elif sees_everyone(user):
        return None
    else:
        groups = allowed

    if not groups:                      # not in any group: only my own leaves
        me = user.employee
        return [me.id] if me else []
    positions = [p for g in groups for p in CALENDAR_GROUPS[g]]
    people = Employee.query.filter(Employee.position.in_(positions)).all()
    return [e.id for e in people]

SWAP_LIMIT = 1          # per type (SS or SO) per person per cutoff


def cutoff_period(d):
    """Cutoffs: 26th-10th and 11th-25th. Returns (first day, last day)."""
    if 11 <= d.day <= 25:
        return d.replace(day=11), d.replace(day=25)
    if d.day >= 26:
        next_month = (d.replace(day=28) + timedelta(days=4))
        return d.replace(day=26), next_month.replace(day=10)
    prev_month = d.replace(day=1) - timedelta(days=1)
    return prev_month.replace(day=26), d.replace(day=10)

LATE_GRACE_MINUTES = 0                  # e.g. 5 = up to 5 minutes late is OK
ABSENT_CODES = {"UA", "DA", "ABSENT", "NCNS"}   # status codes that count as absent
LEAVE_CODES = {"VL", "SL", "SPL", "BL", "VLOP", "SLOP", "UVL", "CTO", "UCTO", "PTO", "AA","OFFSET", "EXTRA OFF"}  # status codes that count as leave


def attendance_rows(emp, start, end):
    """One dictionary per day for this employee, from start to end."""
    n_days = (end - start).days + 1
    days = [start + timedelta(days=i) for i in range(n_days)]

    att = {a.date: a for a in Attendance.query.filter(
        Attendance.employee_id == emp.id, Attendance.date >= start, Attendance.date <= end)}
    sch = {s.date: s for s in Schedule.query.filter(
        Schedule.employee_id == emp.id, Schedule.date >= start, Schedule.date <= end)}
    lvs = {lv.start_date: lv for lv in LeaveRequest.query.filter(
        LeaveRequest.employee_id == emp.id, LeaveRequest.status == "approved",
        LeaveRequest.start_date >= start, LeaveRequest.start_date <= end)}
    today = now_ph().date()

    rows = []
    for d in days:
        a, s, lv = att.get(d), sch.get(d), lvs.get(d)
        shift = s.shift if s else (a.schedule if a and a.schedule else "")
        row = {"date": d, "shift": shift, "in": None, "out": None,
               "hours": 0, "late": 0, "kind": "", "remark": ""}

        if a and a.clock_in:
            row["kind"] = "worked"
            row["in"], row["out"] = a.clock_in, a.clock_out
            if a.clock_out:
                row["hours"] = round((a.clock_out - a.clock_in).total_seconds() / 3600, 2)
            else:
                row["remark"] = "No time-out"
            begins = shift_start(shift)
            if begins:
                minutes = int((a.clock_in - datetime.combine(d, begins)).total_seconds() // 60)
                if minutes > LATE_GRACE_MINUTES:
                    row["late"] = minutes
            if a.status:   # a remark from the upload, like CTO-HD
                row["remark"] = f"{a.status} / {row['remark']}" if row["remark"] else a.status
                if re.split(r"[-\s/]", a.status)[0] in LEAVE_CODES or picked_code(a.status) in NO_LATE_CODES:
                    row["late"] = 0          # half-day leave: not late
                parts = re.findall(r"\b(\d\d)(\d\d)-(\d\d)(\d\d)\b", a.status)
                if len(parts) >= 2:          # broken schedule: add up each part, skip the gap
                    total = 0
                    for h1, m1, h2, m2 in parts:
                        mins = (int(h2) * 60 + int(m2)) - (int(h1) * 60 + int(m1))
                        total += mins if mins > 0 else mins + 24 * 60   # past midnight
                    row["hours"] = round(total / 60, 2)
        elif lv:
            row["kind"], row["remark"] = "leave", lv.leave_type
        elif a and a.status:
            if a.status == "OFF":
                row["kind"] = "off"
            elif a.status in ABSENT_CODES:
                row["kind"] = "absent"
            else:
                row["kind"] = "status"
            row["remark"] = a.status
        elif shift.upper() == "OFF":
            row["kind"], row["remark"] = "off", "OFF"
        elif shift and d < today:
            row["kind"], row["remark"] = "absent", "No time-in"
        rows.append(row)
    return rows


def summarize(emp, rows):
    """Totals for one employee, for the Reports table."""
    leaves = Counter(r["remark"] for r in rows if r["kind"] == "leave")
    return {
        "emp": emp,
        "worked": sum(1 for r in rows if r["kind"] == "worked"),
        "hours": round(sum(r["hours"] for r in rows), 2),
        "lates": sum(1 for r in rows if r["late"]),
        "late_minutes": sum(r["late"] for r in rows),
        "absent": sum(1 for r in rows if r["kind"] == "absent"),
        "no_out": sum(1 for r in rows if r["remark"] == "No time-out"),
        "leaves": ", ".join(f"{k} {v}" for k, v in sorted(leaves.items())),
    }


def report_period():
    """The cutoff that contains ?start=..., or today's cutoff."""
    picked = request.args.get("start")
    d = date.fromisoformat(picked) if picked else now_ph().date()
    return cutoff_period(d)


def report_summaries(start, end, group):
    ids = calendar_employee_ids(current_user, group)
    q = Employee.query
    if ids is not None:
        q = q.filter(Employee.id.in_(ids))
    employees = q.order_by(Employee.position, Employee.last_name).all()
    return [summarize(e, attendance_rows(e, start, end)) for e in employees]


MAX_LOG_DAYS = 62


def daily_log():
    """Reads the filters from the URL and returns (rows, filters)."""
    first, last = cutoff_period(now_ph().date())
    try:
        start = date.fromisoformat(request.args.get("from") or first.isoformat())
        end = date.fromisoformat(request.args.get("to") or last.isoformat())
    except ValueError:
        start, end = first, last
    if end < start:
        start, end = end, start                      # typed backwards: flip them
    if (end - start).days >= MAX_LOG_DAYS:
        end = start + timedelta(days=MAX_LOG_DAYS - 1)
        flash(f"Showing the first {MAX_LOG_DAYS} days only.")

    name = request.args.get("name", "").strip()
    group = request.args.get("group", "all")

    ids = calendar_employee_ids(current_user, group)
    q = Employee.query
    if ids is not None:
        q = q.filter(Employee.id.in_(ids))
    if name:
        like = f"%{name}%"
        q = q.filter(db.or_(Employee.first_name.ilike(like),
                            Employee.last_name.ilike(like),
                            Employee.employee_no.ilike(like)))
    employees = q.order_by(Employee.position, Employee.last_name).all()

    rows = []
    for e in employees:
        for r in points_rows(e, start, end):
            if not r["shift"] and not r["kind"]:
                continue                             # no schedule and no attendance: skip
            r["emp"] = e
            rows.append(r)
    rows.sort(key=lambda r: r["date"])               # by date, then in employee order

    filters = {"start": start, "end": end, "name": name, "group": group}
    return rows, filters

CODE_POINTS = {"NCNS": 2, "DA": 1, "ABSENT": 1}   # codes from the attendance file
LATE_POINTS_SMALL = 0.5                             # late, less than 1 hour
LATE_POINTS_BIG = 1                                 # late, 1 hour or more
RESET_REMARKS = {"SL", "SLOP", "AA"}                # these restart the clearing clock
DISMISSAL_POINTS = 8


def clearing_months(balance):
    """How many months a balance needs to clear. None = never (for dismissal)."""
    if balance >= DISMISSAL_POINTS:
        return None
    if balance >= 7:
        return 4
    if balance >= 6:
        return 3
    if balance >= 5:
        return 2
    return 1


def add_months(d, months):
    """Dec 2 + 1 month = Jan 2. Jan 31 + 1 month = Feb 28 (the last day, if the month is shorter)."""
    m = d.month - 1 + months
    year = d.year + m // 12
    month = m % 12 + 1
    last_day = calendar.monthrange(year, month)[1]
    return date(year, month, min(d.day, last_day))


def day_points(r):
    """Points for one day row from attendance_rows()."""
    if r["late"]:
        return LATE_POINTS_BIG if r["late"] >= 60 else LATE_POINTS_SMALL
    if r["kind"] in ("absent", "status"):
        return CODE_POINTS.get(r["remark"], 0)
    return 0


def points_rows(emp, start, end):
    """attendance_rows() for start..end, plus points, balance and clearing date.
    It starts counting from the employee's first record, so the balance is right on any day."""
    first = (db.session.query(db.func.min(Attendance.date))
             .filter(Attendance.employee_id == emp.id).scalar())
    begin = min(first, start) if first else start

    late_filed = {
        lv.start_date
        for lv in LeaveRequest.query.filter_by(employee_id=emp.id, status="approved")
        if lv.filed_at.date() > lv.start_date
    }

    balance = 0
    clears_on = None
    result = []
    for r in attendance_rows(emp, begin, end):
        d = r["date"]
        r["cleared"] = False
        if balance and clears_on and d >= clears_on:
            balance, clears_on = 0, None
            r["cleared"] = True

        pts = day_points(r)
        balance += pts
        restart = pts > 0 or r["remark"] in RESET_REMARKS or d in late_filed
        if restart:
            months = clearing_months(balance)
            if balance and months:
                clears_on = add_months(d, months) + timedelta(days=1)
            else:
                clears_on = None

        r["points"] = pts
        r["balance"] = balance
        r["clears_on"] = clears_on
        r["restart"] = restart
        r["dismissal"] = balance >= DISMISSAL_POINTS
        if d >= start:
            result.append(r)
    return result

PICK_CODES = sorted(LEAVE_CODES | {"OFFSET"}) + ["BROKEN SCHED"]   # codes in the Schedule dropdown
NO_LATE_CODES = {"BROKEN SCHED"}                  # never late, never points


def picked_code(status):
    """The dropdown code a day's status starts with, or None.
    'BROKEN SCHED 1000-1400 // 2035-0200' -> 'BROKEN SCHED'."""
    for c in PICK_CODES:
        if status == c or (status or "").startswith(c + " "):
            return c
    return None


def save_schedule_changes(form):
    """Saves the schedule dropdowns from the Daily Attendance page. Returns how many changed."""
    allowed = set(shift_choices())
    ids = calendar_employee_ids(current_user)
    changed = 0
    for field, new in form.items():
        if not field.startswith("c-"):
            continue
        try:
            _, emp_id, day = field.split("-", 2)      # "c-9-2026-12-08"
            emp_id, day = int(emp_id), date.fromisoformat(day)
        except ValueError:
            continue
        if ids is not None and emp_id not in ids:
            continue                                   # not in a group you can see
        if current_user.role != "admin" and emp_id == current_user.employee_id:
            continue                                   # not your own schedule
        if new and new not in allowed and new not in PICK_CODES:
            continue                                   # not a real shift or code
        s = Schedule.query.filter_by(employee_id=emp_id, date=day).first()
        if s and s.note:
            continue                                   # approved swap: locked
        if LeaveRequest.query.filter_by(employee_id=emp_id, start_date=day,
                                        status="approved").first():
            continue                                   # approved leave: locked

        a = Attendance.query.filter_by(employee_id=emp_id, date=day).first()
        old_code = picked_code(a.status) if a else None
        if new in PICK_CODES:
            # a code: save it as that day's attendance code, keep the planned shift
            if a is None:
                a = Attendance(employee_id=emp_id, date=day)
                db.session.add(a)
            if old_code != new:
                rest = (a.status or "")[len(old_code or ""):].strip()
                times = rest if re.search(r"\d{4}-\d{4}", rest) else ""   # keep broken-schedule times
                a.status = f"{new} {times}".strip()
                changed += 1
            continue
        if old_code:
            # back to a shift: remove the code that was picked before
            rest = a.status[len(old_code):].strip()
            if rest:
                a.status = rest              # put the broken-schedule times back
            elif a.clock_in:
                a.status = None
            else:
                db.session.delete(a)
            changed += 1

        old = s.shift if s else ""
        if new == old:
            continue
        if not new:
            db.session.delete(s)
        elif s:
            s.shift = new
        else:
            db.session.add(Schedule(employee_id=emp_id, date=day, shift=new))
        changed += 1
    db.session.commit()
    return changed

def swaps_used(emp_id, kind, d):
    """How many SS (or SO) swaps this person already has in the cutoff of date d."""
    start, end = cutoff_period(d)
    return SwapRequest.query.filter(
        db.or_(SwapRequest.requester_id == emp_id, SwapRequest.partner_id == emp_id),
        SwapRequest.status.in_(["waiting_partner", "pending", "approved"]),
        SwapRequest.swap_type.in_([kind, "U" + kind]),
        SwapRequest.date1 >= start,
        SwapRequest.date1 <= end,
    ).count()


def sched(emp_id, day):
    return Schedule.query.filter_by(employee_id=emp_id, date=day).first()


def swap_problem(kind, a, b, d1, d2=None):
    """Why this swap can't happen (a message), or None if it's fine.
    kind = "SS" or "SO", a = requester, b = partner."""
    if kind == "SS":
        sa, sb = sched(a.id, d1), sched(b.id, d1)
        if not sa or not sb:
            return f"You both need a schedule on {d1:%b %d}."
        if sa.shift == "OFF" or sb.shift == "OFF":
            return "For a Swap Shift, you both must be working that day."
        if sa.shift == sb.shift:
            return "You both already have the same shift that day."
        return None

    a1, b1, a2, b2 = sched(a.id, d1), sched(b.id, d1), sched(a.id, d2), sched(b.id, d2)
    if not all([a1, b1, a2, b2]):
        return f"You both need a schedule on {d1:%b %d} and {d2:%b %d}."
    if a1.shift != "OFF":
        return f"Day 1 ({d1:%b %d}) must be YOUR OFF day."
    if b2.shift != "OFF":
        return f"Day 2 ({d2:%b %d}) must be THEIR OFF day."
    if b1.shift == "OFF" or a2.shift == "OFF":
        return "They must be working on day 1, and you on day 2."
    return None


def apply_swap(swap):
    """Exchange the two schedules on the swap date(s)."""
    days = [swap.date1] if swap.swap_type.endswith("SS") else [swap.date1, swap.date2]
    for d in days:
        sa, sb = sched(swap.requester_id, d), sched(swap.partner_id, d)
        sa.shift, sb.shift = sb.shift, sa.shift
        sa.note = sb.note = swap.swap_type


def can_decide_swap(swap, user):
    """The requester's final approver (or an admin) decides."""
    if user.role != "admin" and user.employee_id in (swap.requester_id, swap.partner_id):
        return False
    stand_in = SimpleNamespace(employee=swap.requester, employee_id=swap.requester_id, stage="final")
    return can_decide(stand_in, user)


def pending_swaps(user):
    rows = SwapRequest.query.filter_by(status="pending").order_by(SwapRequest.filed_at).all()
    return [s for s in rows if can_decide_swap(s, user)]

# ---------- APPROVAL FLOW ----------

# position: (1st approver position or None, final approver position)
APPROVAL_FLOW = {
    "General Manager":         (None, "General Manager"),
    "Marketing":               (None, "General Manager"),
    "Head Floor Manager":      (None, "General Manager"),
    "Assistant Floor Manager": (None, "Head Floor Manager"),
    "Dealer":                  ("Assistant Floor Manager", "Head Floor Manager"),
    "Service Manager":         (None, "General Manager"),
    "Captain":                 (None, "Service Manager"),
    "Service":                 ("Captain", "Service Manager"),
    "ChipRunner":              ("Captain", "Service Manager"),
    "Utility":                 ("Captain", "Service Manager"),
    "Cage Manager":            (None, "General Manager"),
    "Cage Supervisor":         (None, "Cage Manager"),
    "Cage Personnel":          ("Cage Supervisor", "Cage Manager"),
}
POSITIONS = list(APPROVAL_FLOW)
MAX_ADMINS = 2
FINAL_APPROVER_POSITIONS = {final for _, final in APPROVAL_FLOW.values()}


def final_approver_choices(emp=None):
    rows = (
        Employee.query.filter(Employee.position.in_(FINAL_APPROVER_POSITIONS))
        .order_by(Employee.last_name)
        .all()
    )
    # keep the current pick visible even if their position changed
    if emp and emp.final_approver and emp.final_approver not in rows:
        rows.append(emp.final_approver)
    return rows


def can_change_positions(user):
    if user.role == "admin":
        return True
    me = user.employee
    return me is not None and me.position == "General Manager"


def allowed_positions(user, emp=None):
    """Positions `user` may give to `emp` (or to a new employee if emp is None).
    An empty list means: not allowed to change it."""
    if not can_change_positions(user):
        return []
    me = user.employee
    if emp is not None and me is not None and emp.id == me.id:
        return []                      # nobody changes their own position
    return POSITIONS


def admin_count():
    return User.query.filter_by(role="admin").count()

# these leave types need the 1st approval (if the position has a 1st approver)
TWO_STEP_TYPES = {"SL", "UVL", "UCTO"}

def clean_emp_no(value):
    """Excel may turn 0001 into the number 1, so turn it back into '0001'."""
    if isinstance(value, (int, float)):
        return f"{int(value):04d}"
    return str(value).strip()


def parse_date(value):
    """Accept a real Excel date, or text like 23-Nov-2026 / 2026-11-23 / 11/23/2026."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in ("%d-%b-%Y", "%Y-%m-%d", "%m/%d/%Y", "%d-%b-%y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def parse_punch(day, punch):
    """'2255-1001' on Nov 23 -> (Nov 23 22:55, Nov 24 10:01)."""
    m = PUNCH_RE.match(punch)
    time_in = datetime.strptime(m.group(1), "%H%M").time()
    time_out = datetime.strptime(m.group(2), "%H%M").time()
    clock_in = datetime.combine(day, time_in)
    clock_out = datetime.combine(day, time_out)
    if clock_out <= clock_in:
        clock_out += timedelta(days=1)
    return clock_in, clock_out


MAIL_SERVER = os.environ.get("MAIL_SERVER", "smtp.gmail.com")
MAIL_PORT = int(os.environ.get("MAIL_PORT", "587"))
MAIL_USERNAME = os.environ.get("MAIL_USERNAME", "")     # blank = print emails, don't send
MAIL_PASSWORD = os.environ.get("MAIL_PASSWORD", "")
MAIL_FROM = os.environ.get("MAIL_FROM", MAIL_USERNAME)


def send_email(to, subject, body):
    """Sends one email. With no MAIL_USERNAME set, it prints the email in the terminal instead."""
    if not to:
        return                                   # this person has no email address
    if not MAIL_USERNAME:
        print(f"\n----- EMAIL (not sent) -----\nTo: {to}\nSubject: {subject}\n\n{body}\n----------------------------\n")
        return
    msg = EmailMessage()
    msg["From"] = MAIL_FROM
    msg["To"] = to
    msg["Subject"] = subject
    msg.set_content(body)
    try:
        with smtplib.SMTP(MAIL_SERVER, MAIL_PORT, timeout=15) as smtp:
            smtp.starttls()
            smtp.login(MAIL_USERNAME, MAIL_PASSWORD)
            smtp.send_message(msg)
    except Exception as e:
        print(f"Email to {to} failed: {e}")      # never let an email problem break the page

SIGN_OFF = "\n\n- Attendance App (automatic message, please don't reply)"


def notify_leave_filed(emp, leaves):
    lines = "\n".join(f"  {lv.start_date:%a, %b %d, %Y}   {lv.leave_type}" for lv in leaves)
    send_email(emp.email, f"Leave filed: {len(leaves)} day(s)",
               f"Hi {emp.first_name},\n\nYou filed a leave for:\n{lines}\n\n"
               f"Reason: {leaves[0].reason or '-'}\n\n"
               f"You'll get an email when each day is approved or rejected." + SIGN_OFF)


def notify_leave(leave, what):
    emp = leave.employee
    send_email(emp.email, f"Your {leave.leave_type} on {leave.start_date:%b %d} {what}",
               f"Hi {emp.first_name},\n\nYour {leave.leave_type} on "
               f"{leave.start_date:%A, %B %d, %Y} {what}." + SIGN_OFF)


def swap_text(swap):
    if swap.date2:
        return (f"{swap.swap_type}: {swap.requester.first_name} works {swap.date1:%b %d} and is OFF {swap.date2:%b %d}; "
                f"{swap.partner.first_name} the opposite")
    return f"{swap.swap_type}: {swap.requester.first_name} and {swap.partner.first_name} trade shifts on {swap.date1:%a, %b %d}"


def notify_swap(swap, what, requester=True, partner=True):
    for emp in ([swap.requester] if requester else []) + ([swap.partner] if partner else []):
        send_email(emp.email, f"Swap {what}",
                   f"Hi {emp.first_name},\n\n{swap_text(swap)}\n\nStatus: {what}." + SIGN_OFF)

@app.route("/employees")
@role_required("admin", "manager")
def employee_list():
    employees = Employee.query.order_by(Employee.last_name).all()
    return render_template("employees.html", employees=employees,
                           can_add=bool(allowed_positions(current_user)))

@app.route("/employees/add", methods=["GET", "POST"])
@role_required("admin", "manager")
def employee_add():
    allowed = allowed_positions(current_user)
    if not allowed:
        flash("Only the General Manager or an Admin can add employees.")
        return redirect(url_for("employee_list"))

    if request.method == "POST":
        if request.form["position"] not in allowed:
            abort(403)
        sup_id = request.form.get("supervisor_id")
        emp = Employee(
            employee_no=next_employee_no(),
            first_name=request.form["first_name"],
            last_name=request.form["last_name"],
            department=request.form["department"],
            position=request.form["position"],
            supervisor_id=int(sup_id) if sup_id else None,
        )
        db.session.add(emp)
        emp.email = request.form.get("email", "").strip() or None
        if current_user.role == "admin":
            final_id = request.form.get("final_approver_id")
            emp.final_approver_id = int(final_id) if final_id else None
        db.session.commit()
        return redirect(url_for("employee_list"))

    all_employees = Employee.query.order_by(Employee.last_name).all()
    return render_template(
        "employee_form.html", next_no=next_employee_no(),
        all_employees=all_employees, positions=allowed,
        final_choices=final_approver_choices()
    )


@app.route("/employees/<int:emp_id>/edit", methods=["GET", "POST"])
@role_required("admin", "manager")
def employee_edit(emp_id):
    emp = db.get_or_404(Employee, emp_id)
    allowed = allowed_positions(current_user, emp)

    if request.method == "POST":
        new_position = request.form.get("position", emp.position)
        if new_position != emp.position and new_position not in allowed:
            abort(403)

        sup_id = request.form.get("supervisor_id")
        emp.first_name = request.form["first_name"]
        emp.last_name = request.form["last_name"]
        emp.email = request.form.get("email", "").strip() or None
        emp.department = request.form["department"]
        emp.position = new_position
        emp.supervisor_id = int(sup_id) if sup_id else None
        if emp.supervisor_id == emp.id:
            emp.supervisor_id = None  # nobody supervises themselves
        if current_user.role == "admin":
            final_id = request.form.get("final_approver_id")
            emp.final_approver_id = int(final_id) if final_id else None
            if emp.final_approver_id == emp.id:
                emp.final_approver_id = None
        db.session.commit()
        return redirect(url_for("employee_list"))

    all_employees = Employee.query.order_by(Employee.last_name).all()
    return render_template(
        "employee_form.html", emp=emp, all_employees=all_employees, positions=allowed,
        final_choices=final_approver_choices(emp)
    )


@app.route("/account/password", methods=["GET", "POST"])
@login_required
def change_password():
    if request.method == "POST":
        current = request.form["current"]
        new = request.form["new"]
        if not check_password_hash(current_user.password_hash, current):
            flash("Your current password is wrong.")
        elif len(new) < 8:
            flash("The new password must be at least 8 characters.")
        elif new != request.form["confirm"]:
            flash("The two new passwords don't match.")
        elif new == current:
            flash("Please choose a password different from the current one.")
        else:
            current_user.password_hash = generate_password_hash(new)
            current_user.must_change_password = False
            db.session.commit()
            flash("Password changed.", "success")
            return redirect(url_for("home"))
    return render_template("change_password.html")


@app.before_request
def force_password_change():
    """Until a flagged user changes their password, every page sends them to Change Password."""
    if (current_user.is_authenticated and current_user.must_change_password
            and request.endpoint not in ("change_password", "logout", "static")):
        flash("Please choose your own password before you continue.")
        return redirect(url_for("change_password"))
    

@app.route("/employees/<int:emp_id>/delete", methods=["POST"])
@role_required("admin")
def employee_delete(emp_id):
    emp = db.get_or_404(Employee, emp_id)
    if current_user.employee_id == emp.id:
        flash("You can't delete your own employee record.")
    elif User.query.filter_by(employee_id=emp.id).first():
        flash("This employee has a login account. Delete that user first.")
    elif Attendance.query.filter_by(employee_id=emp.id).first():
        flash("This employee has attendance records, so they can't be deleted.")
    else:
        db.session.delete(emp)
        db.session.commit()
        flash("Employee deleted.", "success")
    return redirect(url_for("employee_list"))

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        user = User.query.filter_by(username=request.form["username"].strip()).first()
        now = now_ph()
        if user and user.locked_until and user.locked_until > now:
            minutes = int((user.locked_until - now).total_seconds() + 59) // 60   # round up
            flash(f"Too many wrong passwords. Try again in {minutes} minute(s), or ask an admin.")
        elif user and check_password_hash(user.password_hash, request.form["password"]):
            user.failed_logins = 0
            user.locked_until = None
            db.session.commit()
            login_user(user)
            return redirect(url_for("home"))
        else:
            if user:
                user.failed_logins = (user.failed_logins or 0) + 1
                if user.failed_logins >= MAX_LOGIN_TRIES:
                    user.locked_until = now + timedelta(minutes=LOCK_MINUTES)
                    user.failed_logins = 0
                db.session.commit()
            flash("Wrong username or password.")
    return render_template("login.html")

@app.route("/logout")
def logout():
    logout_user()
    return redirect(url_for("login"))

@app.route("/users")
@role_required("admin")
def user_list():
    users = User.query.order_by(User.username).all()
    return render_template("users.html", users=users)


@app.route("/users/add", methods=["GET", "POST"])
@role_required("admin")
def user_add():
    employees = Employee.query.order_by(Employee.last_name).all()
    if request.method == "POST":
        username = request.form["username"].strip()
        role = request.form["role"]
        emp_id = request.form.get("employee_id")

        if role not in ROLES:
            abort(400)
        if User.query.filter_by(username=username).first():
            flash("That username is already taken.")
        elif role == "admin" and admin_count() >= MAX_ADMINS:
            flash(f"There can only be {MAX_ADMINS} admins. Demote one first.")
        else:
            user = User(
                username=username,
                password_hash=generate_password_hash(request.form["password"]),
                role=role,
                employee_id=int(emp_id) if emp_id else None,
                                must_change_password=True,
            )
            db.session.add(user)
            db.session.commit()
            return redirect(url_for("user_list"))
    return render_template("user_form.html", employees=employees, roles=ROLES)


@app.route("/users/<int:user_id>/edit", methods=["GET", "POST"])
@role_required("admin")
def user_edit(user_id):
    user = db.get_or_404(User, user_id)
    employees = Employee.query.order_by(Employee.last_name).all()
    if request.method == "POST":
        role = request.form["role"]
        emp_id = request.form.get("employee_id")

        if role not in ROLES:
            abort(400)
        if user.id == current_user.id and role != "admin":
            flash("You can't remove your own admin role. Another admin has to do it.")
            return redirect(url_for("user_edit", user_id=user.id))
        if role == "admin" and user.role != "admin" and admin_count() >= MAX_ADMINS:
            flash(f"There can only be {MAX_ADMINS} admins. Demote one first.")
            return redirect(url_for("user_edit", user_id=user.id))

        user.role = role
        user.employee_id = int(emp_id) if emp_id else None
        if request.form["password"]:
            user.password_hash = generate_password_hash(request.form["password"])
            user.must_change_password = user.id != current_user.id
            user.failed_logins = 0
        user.locked_until = None
        db.session.commit()
        flash(f"User {user.username} updated.", "success")
        return redirect(url_for("user_list"))
    return render_template("user_form.html", employees=employees, roles=ROLES, user=user)

@app.route("/users/<int:user_id>/delete", methods=["POST"])
@role_required("admin")
def user_delete(user_id):
    user = db.get_or_404(User, user_id)
    if user.id == current_user.id:
        flash("You can't delete your own account.")
    else:
        db.session.delete(user)
        db.session.commit()
        flash(f"User {user.username} deleted.", "success")
    return redirect(url_for("user_list"))

@app.route("/clock-in", methods=["POST"])
@login_required
def clock_in():
    emp = current_user.employee
    if emp is None:
        flash("Your account is not linked to an employee.")
        return redirect(url_for("home"))

    now = now_ph()
    if open_record(emp):
        flash("You are still clocked in. Please clock out first.")
    elif Attendance.query.filter_by(employee_id=emp.id, date=now.date()).first():
        flash("You already have a record for today.")
    else:
        db.session.add(Attendance(employee_id=emp.id, date=now.date(), clock_in=now))
        db.session.commit()
        flash(f"Clocked in at {now:%I:%M %p}. Have a good shift!", "success")
    return redirect(url_for("home"))


@app.route("/clock-out", methods=["POST"])
@login_required
def clock_out():
    emp = current_user.employee
    if emp is None:
        flash("Your account is not linked to an employee.")
        return redirect(url_for("home"))

    record = open_record(emp)
    if record is None:
        flash("You are not clocked in.")
    else:
        now = now_ph()
        record.clock_out = now
        db.session.commit()
        flash(f"Clocked out at {now:%I:%M %p}. Rest well!", "success")
    return redirect(url_for("home"))


def save_shift(emp, day, shift):
    """Saves one schedule cell from an upload.
    Returns "added", "updated", "same", or a message explaining why it was skipped."""
    if shift != "OFF" and not SHIFT_RE.match(shift):
        return f"can't read Schedule '{shift}'"
    s = Schedule.query.filter_by(employee_id=emp.id, date=day).first()
    if s is None:
        db.session.add(Schedule(employee_id=emp.id, date=day, shift=shift))
        return "added"
    if s.shift == shift:
        return "same"
    if s.note:
        return f"kept {s.shift} ({s.note}), approved swap"
    if LeaveRequest.query.filter_by(employee_id=emp.id, start_date=day,
                                    status="approved").first():
        return f"kept {s.shift}, {emp.first_name} has an approved leave"
    s.shift = shift
    return "updated"

AMPM_RE = re.compile(r"(\d{1,2})(?::(\d{2}))?\s*(AM|PM|NN|MN)")


def roster_shift(text):
    """'11PM-8AM' -> '2300-0800', 'EI 11:30AM-8:30PM' -> '1130-2030'. '' if it isn't a time."""
    found = AMPM_RE.findall(str(text or "").upper())
    if len(found) != 2:
        return ""                      # blank, or notes like 'WOD 6/13'
    parts = []
    for hour, minute, ampm in found:
        hour = int(hour) % 12          # 12AM/12MN -> 0
        if ampm in ("PM", "NN"):
            hour += 12                 # 12NN/12PM -> 12, 9PM -> 21
        parts.append(f"{hour:02d}{int(minute or 0):02d}")
    return "-".join(parts)


def roster_date(value):
    """A date in the roster's date row: a real Excel date, or text like '26-Sep'."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    today = now_ph().date()
    try:
        d = datetime.strptime(f"{str(value).strip()}-{today.year}", "%d-%b-%Y").date()
    except ValueError:
        return None
    if d > today + timedelta(days=60):          # e.g. '26-Dec' read in January
        d = d.replace(year=today.year - 1)
    return d


def roster_rows(ws):
    """Reads the payroll roster: 2 rows per employee (punch on top, schedule below).
    Gives back the same (emp_no, date, schedule, punch) the normal upload uses."""
    grid = [list(r) for r in ws.iter_rows(values_only=True)]
    grid.append([])                                  # so the last employee has a row "below"

    # 1) the header row is the first row with 5 or more dates in it
    head = next((i for i, r in enumerate(grid[:40])
                 if sum(1 for v in r if roster_date(v)) >= 5), None)
    if head is None:
        flash("Couldn't find the row with the dates (like 26-Sep, 27-Sep...).")
        return
    header = [str(v or "").strip().lower() for v in grid[head]]
    date_cols = {c: roster_date(v) for c, v in enumerate(grid[head]) if roster_date(v)}
    name_col = next((c for c, h in enumerate(header) if "name" in h), 1)
    no_col = next((c for c, h in enumerate(header) if "control" in h or "emp" in h), 3)

    employees = Employee.query.all()
    by_no = {e.employee_no: e for e in employees}
    by_name = {f"{e.last_name}, {e.first_name}".upper(): e for e in employees}

    # 2) every row with a name is an employee's top row; the row under it is the schedule
    for i in range(head + 1, len(grid) - 1):
        top, below = grid[i], grid[i + 1]
        name = str(top[name_col] or "").strip() if name_col < len(top) else ""
        if not name:
            continue

        # find the employee: any number in the Control Number cell, else the name
        emp = None
        control = " ".join(str(r[no_col] or "") for r in (top, below) if no_col < len(r))
        whole = [str(r[no_col]).strip() for r in (top, below) if no_col < len(r) and r[no_col]]
        for part in whole + re.split(r"[/\s,]+", control):
            if part and clean_emp_no(part) in by_no:
                emp = by_no[clean_emp_no(part)]
                break
        emp = emp or by_name.get(re.sub(r"\s+", " ", name.upper()))
        emp_no = emp.employee_no if emp else f"{control.strip()} ({name})".strip()

        for c, day in date_cols.items():
            punch = top[c] if c < len(top) else None
            sched = ""      # the schedule now comes from the weekly upload
            if punch in (None, "") and not sched:
                continue
            yield i + 1, (emp_no, day, sched, punch)   # i + 1 = the Excel row number


def import_rows(ws):
    """Rows for the upload, from either layout."""
    first = next(ws.iter_rows(min_row=1, max_row=1, max_col=1, values_only=True), (None,))[0]
    if str(first or "").strip().lower().startswith("employee"):
        # the usual 4 columns: Employee No | Date | Schedule | Punch
        yield from enumerate(ws.iter_rows(min_row=2, max_col=4, values_only=True), start=2)
    else:
        yield from roster_rows(ws)

AMPM_RE = re.compile(r"(\d{1,2})(?::(\d{2}))?\s*(AM|PM|NN|MN)")


def roster_shift(text):
    """'11PM-8AM' -> '2300-0800', 'EI 11:30AM-8:30PM' -> '1130-2030'. '' if it isn't a time."""
    found = AMPM_RE.findall(str(text or "").upper())
    if len(found) != 2:
        return ""                      # blank, or notes like 'WOD 6/13'
    parts = []
    for hour, minute, ampm in found:
        hour = int(hour) % 12          # 12AM/12MN -> 0
        if ampm in ("PM", "NN"):
            hour += 12                 # 12NN/12PM -> 12, 9PM -> 21
        parts.append(f"{hour:02d}{int(minute or 0):02d}")
    return "-".join(parts)


def roster_date(value):
    """A date in the roster's date row: a real Excel date, or text like '26-Sep'."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    today = now_ph().date()
    try:
        d = datetime.strptime(f"{str(value).strip()}-{today.year}", "%d-%b-%Y").date()
    except ValueError:
        return None
    if d > today + timedelta(days=60):          # e.g. '26-Dec' read in January
        d = d.replace(year=today.year - 1)
    return d


def roster_rows(ws):
    """Reads the payroll roster: 2 rows per employee (punch on top, schedule below).
    Gives back the same (emp_no, date, schedule, punch) the normal upload uses."""
    grid = [list(r) for r in ws.iter_rows(values_only=True)]
    grid.append([])                                  # so the last employee has a row "below"

    # 1) the header row is the first row with 5 or more dates in it
    head = next((i for i, r in enumerate(grid[:40])
                 if sum(1 for v in r if roster_date(v)) >= 5), None)
    if head is None:
        flash("Couldn't find the row with the dates (like 26-Sep, 27-Sep...).")
        return
    header = [str(v or "").strip().lower() for v in grid[head]]
    date_cols = {c: roster_date(v) for c, v in enumerate(grid[head]) if roster_date(v)}
    name_col = next((c for c, h in enumerate(header) if "name" in h), 1)
    no_col = next((c for c, h in enumerate(header) if "control" in h or "emp" in h), 3)

    employees = Employee.query.all()
    by_no = {e.employee_no: e for e in employees}
    by_name = {f"{e.last_name}, {e.first_name}".upper(): e for e in employees}

    # 2) every row with a name is an employee's top row; the row under it is the schedule
    for i in range(head + 1, len(grid) - 1):
        top, below = grid[i], grid[i + 1]
        name = str(top[name_col] or "").strip() if name_col < len(top) else ""
        if not name:
            continue

        # find the employee: any number in the Control Number cell, else the name
        emp = None
        control = " ".join(str(r[no_col] or "") for r in (top, below) if no_col < len(r))
        whole = [str(r[no_col]).strip() for r in (top, below) if no_col < len(r) and r[no_col]]
        for part in whole + re.split(r"[/\s,]+", control):
            if part and clean_emp_no(part) in by_no:
                emp = by_no[clean_emp_no(part)]
                break
        emp = emp or by_name.get(re.sub(r"\s+", " ", name.upper()))
        emp_no = emp.employee_no if emp else f"{control.strip()} ({name})".strip()

        for c, day in date_cols.items():
            punch = top[c] if c < len(top) else None
            sched = roster_shift(below[c] if c < len(below) else None)
            if punch in (None, "") and not sched:
                continue
            yield i + 1, (emp_no, day, sched, punch)   # i + 1 = the Excel row number


def import_rows(ws):
    """Rows for the upload, from either layout."""
    first = next(ws.iter_rows(min_row=1, max_row=1, max_col=1, values_only=True), (None,))[0]
    if str(first or "").strip().lower().startswith("employee"):
        # the usual 4 columns: Employee No | Date | Schedule | Punch
        yield from enumerate(ws.iter_rows(min_row=2, max_col=4, values_only=True), start=2)
    else:
        yield from roster_rows(ws)

@app.route("/attendance/import", methods=["GET", "POST"])
@role_required("admin", "manager")
def attendance_import():
    if request.method == "GET":
        return render_template("import.html")

    file = request.files.get("file")
    if not file or not file.filename.lower().endswith(".xlsx"):
        flash("Please choose an .xlsx file.")
        return redirect(url_for("attendance_import"))

    wb = load_workbook(BytesIO(file.read()), data_only=True)
    ws = wb["IMPORT"] if "IMPORT" in wb.sheetnames else wb.worksheets[0]
    employees = {e.employee_no: e for e in Employee.query.all()}

    added = 0
    updated = 0
    sched_changed = 0
    errors = []

    for row_no, (emp_no, day, schedule, punch) in import_rows(ws):
        if not emp_no and not day:
            continue  # blank row

        emp = employees.get(clean_emp_no(emp_no)) if emp_no else None
        if emp is None:
            errors.append(f"Row {row_no}: unknown Employee No '{emp_no}'")
            continue

        day = parse_date(day) if day else None
        if isinstance(day, datetime):
            day = day.date()          # drop the time so it matches saved schedules
        if isinstance(day, datetime):
            day = day.date()          # drop the time so it matches saved schedules
        if day is None:
            errors.append(f"Row {row_no}: can't read the Date")
            continue

        # 1) Schedule column -> the schedule
        punch = str(punch or "").strip().upper()
        shift = str(schedule or "").upper().replace(" ", "")
        if not shift and punch == "OFF":
            shift = "OFF"
            if shift and shift != "OFF" and shift in STATUS_CODES:
                if not punch:
                    punch = shift      # a code in the Schedule column counts as the day's code
            shift = ""             # it's not a shift, so don't save it as one
        if shift:
            result = save_shift(emp, day, shift)
            if result in ("added", "updated"):
                sched_changed += 1
            elif result != "same":
                errors.append(f"Row {row_no}: {result}")

        # 2) Punch column -> attendance
        if not punch:
            continue  # no punch yet (a future day)
        clock_in = clock_out = status = None
        if PUNCH_RE.match(punch):
            try:
                clock_in, clock_out = parse_punch(day, punch)
            except ValueError:
                errors.append(f"Row {row_no}: impossible time '{punch}'")
                continue
        elif punch in STATUS_CODES:
            status = punch
        else:
            # free text like 'CTO-HD // 0147-0603' or 'SWAP OFF W/ JHE': keep it as a remark
            times = re.findall(r"\b(\d{4})-(\d{4})\b", punch)
            if times:
                try:
                    clock_in, _ = parse_punch(day, "-".join(times[0]))
                    _, clock_out = parse_punch(day, "-".join(times[-1]))
                except ValueError:
                    errors.append(f"Row {row_no}: impossible time in '{punch}'")
                    continue
            leftover = re.sub(r"\b\d{4}-\d{4}\b", "", punch).strip(" /-")
            status = (leftover or punch)[:40]

        record = Attendance.query.filter_by(employee_id=emp.id, date=day).first()
        if record is None:
            record = Attendance(employee_id=emp.id, date=day)
            db.session.add(record)
            added += 1
        else:
            updated += 1
        record.clock_in = clock_in
        record.clock_out = clock_out
        record.status = status
        record.schedule = shift if shift and shift != "OFF" else None

    db.session.commit()
    return render_template("import.html", added=added, updated=updated,
                           sched_changed=sched_changed, errors=errors)

@app.route("/leaves/file", methods=["GET", "POST"])
@login_required
def leave_file():
    emp = current_user.employee
    if emp is None:
        flash("Your account is not linked to an employee.")
        return redirect(url_for("home"))

    if request.method == "POST":
        leave_type = request.form["leave_type"]
        start = date.fromisoformat(request.form["start_date"])
        end = date.fromisoformat(request.form["end_date"])
        reason = request.form["reason"].strip()

        overlap = LeaveRequest.query.filter(
            LeaveRequest.employee_id == emp.id,
            LeaveRequest.status.in_(["pending", "approved"]),
            LeaveRequest.start_date <= end,
            LeaveRequest.end_date >= start,
        ).first()
        pool = LEAVE_POOL.get(leave_type)
        hard_limit = pool in LEAVE_LIMITS and pool not in WITHOUT_PAY

        if leave_type not in FILE_CHOICES:
            abort(400)
        elif end < start:
            flash("End date can't be before the start date.")
        elif hard_limit and (end - start).days + 1 > remaining_days(emp.id, leave_type, start):
            left = remaining_days(emp.id, leave_type, start)
            flash(f"You only have {left} {leave_type} day(s) left in this period.")
        elif overlap:
            flash(f"You already have a {overlap.status} leave from "
                  f"{overlap.start_date:%b %d} to {overlap.end_date:%b %d}.")
        else:
            filed_at = now_ph()
            uvl_days = 0
            day = start
            while day <= end:
                this_type = leave_type
                if leave_type in SHORT_NOTICE and (day - filed_at.date()).days < SHORT_NOTICE_DAYS:
                    this_type = SHORT_NOTICE[leave_type]
                    uvl_days += 1
                db.session.add(LeaveRequest(
                    employee_id=emp.id,
                    leave_type=this_type,
                    start_date=day,
                    end_date=day,
                    reason=reason,
                    filed_at=filed_at,
                    stage="first" if needs_first_step(emp, this_type) else "final",
                ))
                day += timedelta(days=1)
            db.session.commit()

            notify_leave_filed(emp, LeaveRequest.query.filter_by(
                employee_id=emp.id, filed_at=filed_at).order_by(LeaveRequest.start_date).all())

            days = (end - start).days + 1
            message = f"Leave filed for {days} day(s)!"
            if uvl_days:
                message += (f" {uvl_days} day(s) are less than {SHORT_NOTICE_DAYS} days away, "
                            f"so they were filed as {SHORT_NOTICE[leave_type]}.")
            flash(message, "success")
            return redirect(url_for("leave_mine"))

    return render_template("leave_form.html", leave_types=FILE_CHOICES)


@app.route("/leaves/mine")
@login_required
def leave_mine():
    emp = current_user.employee
    leaves = []
    balances = []
    if emp:
        leaves = (
            LeaveRequest.query.filter_by(employee_id=emp.id)
            .order_by(LeaveRequest.start_date.desc())
            .all()
        )
        today = now_ph().date()
        for pool, limit in LEAVE_LIMITS.items():
            left = limit - used_days(emp.id, pool, today)
            balances.append((pool, limit, left,
                             period_start(pool, today), period_end(pool, today)))
        return render_template("my_leaves.html", leaves=leaves, balances=balances,
                           leave_types=LEAVE_TYPES, can_change=can_change)


@app.route("/leaves/<int:leave_id>/cancel", methods=["POST"])
@login_required
def leave_cancel(leave_id):
    leave = db.get_or_404(LeaveRequest, leave_id)
    if leave.employee_id != current_user.employee_id:
        abort(403)
    if not can_change(leave):
        flash(f"Leaves can only be changed at least {CHANGE_NOTICE_DAYS} days before the date.")
        return redirect(url_for("leave_mine"))

    if leave.status == "pending":
        leave.status = "cancelled"
        flash("Leave cancelled.", "success")
    else:  # approved: needs approval to cancel
        leave.change_type = "cancel"
        leave.new_date = None
        leave.change_requested_at = now_ph()
        flash("Cancellation sent to your approver.", "success")
    db.session.commit()
    return redirect(url_for("leave_mine"))


@app.route("/leaves/<int:leave_id>/move", methods=["GET", "POST"])
@login_required
def leave_move(leave_id):
    leave = db.get_or_404(LeaveRequest, leave_id)
    emp = current_user.employee
    if emp is None or leave.employee_id != emp.id:
        abort(403)
    if not can_change(leave):
        flash(f"Leaves can only be changed at least {CHANGE_NOTICE_DAYS} days before the date.")
        return redirect(url_for("leave_mine"))

    if request.method == "POST":
        new_date = date.fromisoformat(request.form["new_date"])
        today = now_ph().date()
        clash = LeaveRequest.query.filter(
            LeaveRequest.employee_id == emp.id,
            LeaveRequest.status.in_(["pending", "approved"]),
            LeaveRequest.start_date == new_date,
            LeaveRequest.id != leave.id,
        ).first()

        if new_date == leave.start_date:
            flash("That's the same date.")
        elif new_date < today:
            flash("You can't move a leave into the past.")
        elif clash:
            flash(f"You already have a {clash.leave_type} on {new_date:%b %d}.")
        elif leave.status == "pending":
            # pending: move it now and send it through approval again from the start
            base = BASE_TYPE.get(leave.leave_type, leave.leave_type)
            if base in SHORT_NOTICE and (new_date - today).days < SHORT_NOTICE_DAYS:
                new_type = SHORT_NOTICE[base]
            else:
                new_type = base
            leave.start_date = leave.end_date = new_date
            leave.leave_type = new_type
            leave.stage = "first" if needs_first_step(emp, new_type) else "final"
            leave.first_by_id = None
            leave.first_at = None
            leave.filed_at = now_ph()
            db.session.commit()
            flash(f"Moved to {new_date:%b %d} as {new_type}. It goes through approval again.", "success")
            return redirect(url_for("leave_mine"))
        else:
            # approved: ask the approver
            leave.change_type = "move"
            leave.new_date = new_date
            leave.change_requested_at = now_ph()
            db.session.commit()
            flash(f"Request to move to {new_date:%b %d} sent to your approver.", "success")
            return redirect(url_for("leave_mine"))

    return render_template("leave_move.html", leave=leave)


@app.route("/leaves/queue")
@role_required("admin", "manager")
def leave_queue():
    pending = pending_leaves(current_user)
    decided = (
        LeaveRequest.query.filter_by(decided_by_id=current_user.id)
        .order_by(LeaveRequest.decided_at.desc())
        .limit(10)
        .all()
    )
    return render_template("leave_queue.html", pending=pending, decided=decided,
                           balance_text=balance_text, approver_position=approver_position,
                           swaps=pending_swaps(current_user))


@app.route("/leaves/<int:leave_id>/decide", methods=["POST"])
@role_required("admin", "manager")
def leave_decide(leave_id):
    leave = db.get_or_404(LeaveRequest, leave_id)
    action = request.form.get("action")
    name = f"{leave.employee.first_name} {leave.employee.last_name}"

    if not can_decide(leave, current_user):
        abort(403)
    if action not in ("approve", "reject"):
        abort(400)

    # --- change request on an approved leave (cancel or move) ---
    if leave.status == "approved" and leave.change_type:
        if action == "approve" and leave.change_type == "cancel":
            clear_attendance(leave)
            leave.status = "cancelled"
            msg = f"Cancellation of {name}'s {leave.leave_type} on {leave.start_date:%b %d} approved."
        elif action == "approve":  # move
            clear_attendance(leave)
            old = leave.start_date
            leave.start_date = leave.end_date = leave.new_date
            mark_attendance(leave)
            msg = f"{name}'s {leave.leave_type} moved from {old:%b %d} to {leave.start_date:%b %d}."
        else:
            msg = f"Change request of {name} rejected. The leave stays as approved."
        leave.change_type = None
        leave.new_date = None
        leave.decided_by_id = current_user.id
        leave.decided_at = now_ph()
        db.session.commit()
        notify_leave(leave, "change request: " + ("approved" if action == "approve" else "rejected, the leave stays approved"))
        flash(msg, "success")
        return redirect(url_for("leave_queue"))

    if leave.status != "pending":
        flash(f"This leave was already {leave.status}.")
        return redirect(url_for("leave_queue"))

    # --- reject (at either step) ---
    if action == "reject":
        leave.status = "rejected"
        leave.decided_by_id = current_user.id
        leave.decided_at = now_ph()
        db.session.commit()
        notify_leave(leave, "was rejected")
        flash(f"{leave.leave_type} of {name} rejected.", "success")
        return redirect(url_for("leave_queue"))

    # --- 1st approval: pass it on to the final approver ---
    if leave.stage == "first":
        leave.stage = "final"
        leave.first_by_id = current_user.id
        leave.first_at = now_ph()
        db.session.commit()
        nxt = assigned_approver(leave)
        who = f"{nxt.first_name} {nxt.last_name}" if nxt else f"the {approver_position(leave)}"
        flash(f"1st approval done. {name}'s {leave.leave_type} now goes to {who}.", "success")
        return redirect(url_for("leave_queue"))

    # --- final approval: check credits, approve, mark attendance ---
    left = remaining_days(leave.employee_id, leave.leave_type, leave.start_date)
    if left is not None and left <= 0:
        pool = LEAVE_POOL[leave.leave_type]
        if pool in WITHOUT_PAY:
            leave.leave_type = WITHOUT_PAY[pool]
            flash(f"No {pool} credits left, so this day is approved as {leave.leave_type}.")
        else:
            flash(f"No {pool} credits left (max {LEAVE_LIMITS[pool]}). "
                  f"This day can't be approved.")
            return redirect(url_for("leave_queue"))

    leave.status = "approved"
    leave.decided_by_id = current_user.id
    leave.decided_at = now_ph()
    mark_attendance(leave)
    db.session.commit()
    notify_leave(leave, "was approved")
    flash(f"{leave.leave_type} of {name} approved.", "success")
    return redirect(url_for("leave_queue"))

@app.route("/leaves/calendar")
@login_required
def leave_calendar():
    today = now_ph().date()
    year = request.args.get("year", today.year, type=int)
    month = request.args.get("month", today.month, type=int)
    group = request.args.get("group", "all")
    if not 1 <= month <= 12:
        year, month = today.year, today.month

    # weeks of the month, Sunday first; includes the grey days of the next/previous month
    weeks = calendar.Calendar(firstweekday=6).monthdatescalendar(year, month)
    first_day, last_day = weeks[0][0], weeks[-1][-1]

    q = LeaveRequest.query.filter(
        LeaveRequest.status.in_(["pending", "approved"]),
        LeaveRequest.start_date >= first_day,
        LeaveRequest.start_date <= last_day,
    )
    ids = calendar_employee_ids(current_user, group)
    if ids is not None:
        q = q.filter(LeaveRequest.employee_id.in_(ids))

    by_day = {}
    for lv in q.order_by(LeaveRequest.filed_at).all():
        by_day.setdefault(lv.start_date, []).append(lv)
            # leave codes from the Excel upload, shown like approved leaves
    filed = {(lv.employee_id, lv.start_date) for day_list in by_day.values() for lv in day_list}
    aq = Attendance.query.filter(Attendance.date >= first_day, Attendance.date <= last_day,
                                 Attendance.status.in_(LEAVE_CODES))
    if ids is not None:
        aq = aq.filter(Attendance.employee_id.in_(ids))
    for a in aq.all():
        if (a.employee_id, a.date) not in filed:
            by_day.setdefault(a.date, []).append(SimpleNamespace(
                employee=db.session.get(Employee, a.employee_id),
                leave_type=a.status, status="approved"))

    prev_month = date(year, month, 1) - timedelta(days=1)
    next_month = (date(year, month, 28) + timedelta(days=4)).replace(day=1)
    return render_template(
        "leave_calendar.html", weeks=weeks, by_day=by_day, year=year, month=month,
        month_name=calendar.month_name[month], prev=prev_month, nxt=next_month, today=today,
        groups=visible_groups(current_user), group=group,
    )

@app.route("/schedule")
@login_required
def schedule_view():
    today = now_ph().date()
    start = request.args.get("start")
    if start:
        start = date.fromisoformat(start)
    else:
        start = today
    start = start - timedelta(days=start.weekday())      # back to that week's Monday
    days = [start + timedelta(days=i) for i in range(7)]

    group = request.args.get("group", "all")
    ids = calendar_employee_ids(current_user, group)
    q = Employee.query
    if ids is not None:
        q = q.filter(Employee.id.in_(ids))
    employees = q.order_by(Employee.position, Employee.last_name).all()

    rows = Schedule.query.filter(Schedule.date >= days[0], Schedule.date <= days[-1]).all()
    grid = {(s.employee_id, s.date): s for s in rows}

    leaves = LeaveRequest.query.filter(
        LeaveRequest.status.in_(["pending", "approved"]),
        LeaveRequest.start_date >= days[0],
        LeaveRequest.start_date <= days[-1],
    ).all()
    on_leave = {(lv.employee_id, lv.start_date): lv for lv in leaves}
    codes = {(a.employee_id, a.date): a.status for a in Attendance.query.filter(
        Attendance.date >= days[0], Attendance.date <= days[-1],
        Attendance.status.isnot(None), Attendance.status != "OFF")}

    return render_template(
        "schedule.html", days=days, employees=employees, grid=grid, today=today,
        prev=start - timedelta(days=7), nxt=start + timedelta(days=7),
        groups=visible_groups(current_user), group=group, on_leave=on_leave,
        codes=codes, absent_codes=ABSENT_CODES,
    )




COLOR_GROUPS = {
    "red":    {"ABSENT", "DA", "UA", "NCNS", "NO TIME-IN"},
    "yellow": {"OFF", "OFFSET"},
    "green":  {"SPL", "VL", "CTO"},
    "peach":  {"SL", "SLOP", "UVL", "VLOP"},
    "gray":   {"ML", "PTO"},
    "blue":   {"BROKEN SCHED"},
}


def code_color(code):
    """'VL' -> 'green', 'CTO-HD' -> 'green', 'DA' -> 'red'. '' if it has no colour."""
    code = (code or "").strip().upper()
    first = re.split(r"[-\s/]", code)[0] if code else ""
    for color, codes in COLOR_GROUPS.items():
        if code in codes or first in codes or any(code.startswith(c + " ") for c in codes):
            return color
    return ""


@app.route("/schedule/employee/<int:emp_id>")
@login_required
def schedule_month(emp_id):
    emp = db.session.get(Employee, emp_id) or abort(404)
    ids = calendar_employee_ids(current_user, "all")
    if ids is not None and emp.id not in ids:
        abort(403)                       # same people you can see on the Schedule page

    today = now_ph().date()
    try:
        first = date.fromisoformat(request.args.get("month", "") + "-01")
    except ValueError:
        first = today.replace(day=1)
    nxt = (first + timedelta(days=32)).replace(day=1)          # 1st of next month
    prev = (first - timedelta(days=1)).replace(day=1)          # 1st of last month

    # full weeks, Monday to Sunday, covering the whole month
    grid_start = first - timedelta(days=first.weekday())       # Monday on or before the 1st
    last = nxt - timedelta(days=1)
    grid_end = last + timedelta(days=6 - last.weekday())       # Sunday on or after the last day
    rows = attendance_rows(emp, grid_start, grid_end)

    # what actually happened (shown under the schedule) and the day's colour
    for r in rows:
        r["sub"] = ""
        if r["kind"] == "worked" and r["remark"].startswith("BROKEN SCHED"):
            r["actual"] = "BROKEN SCHED"
            r["sub"] = r["remark"][len("BROKEN SCHED"):].strip()   # the parts, like 2256-0601 // 1000-1200
            r["color"] = "blue"
        elif r["kind"] == "worked":
            r["actual"] = r["in"].strftime("%H%M") + "-" + (r["out"].strftime("%H%M") if r["out"] else "")
            if r["remark"]:
                r["actual"] += " " + r["remark"]
            r["color"] = "red" if r["late"] else code_color(r["remark"])
        else:
            r["actual"] = r["remark"] if r["remark"] != r["shift"] else ""
            r["color"] = code_color(r["remark"] or r["shift"])

    weeks = [rows[i:i + 7] for i in range(0, len(rows), 7)]
    in_month = [r for r in rows if r["date"].month == first.month]
    totals = {
        "work": sum(1 for r in in_month if parse_shift(r["shift"]) and r["kind"] not in ("leave", "off")),
        "off": sum(1 for r in in_month if r["color"] == "yellow"),
        "leave": sum(1 for r in in_month if r["color"] in ("green", "peach", "gray")),
        "late": sum(1 for r in in_month if r["late"]),
        "absent": sum(1 for r in in_month if r["color"] == "red" and not r["late"]),
    }
    return render_template("schedule_month.html", emp=emp, weeks=weeks, first=first,
                           prev=prev, nxt=nxt, today=today, totals=totals)



@app.route("/schedule/edit", methods=["GET", "POST"])
@role_required("admin", "manager")
def schedule_edit():
    start = date.fromisoformat(request.args.get("start") or request.form.get("start"))
    days = [start + timedelta(days=i) for i in range(7)]
    group = request.args.get("group") or request.form.get("group") or "all"

    ids = calendar_employee_ids(current_user, group)
    q = Employee.query
    if ids is not None:
        q = q.filter(Employee.id.in_(ids))
    if current_user.role != "admin":
        q = q.filter(Employee.id != current_user.employee_id)   # not your own row
    employees = q.order_by(Employee.position, Employee.last_name).all()

    rows = Schedule.query.filter(Schedule.date >= days[0], Schedule.date <= days[-1]).all()
    grid = {(s.employee_id, s.date): s for s in rows}

    leaves = LeaveRequest.query.filter(
        LeaveRequest.status.in_(["pending", "approved"]),
        LeaveRequest.start_date >= days[0],
        LeaveRequest.start_date <= days[-1],
    ).all()
    on_leave = {(lv.employee_id, lv.start_date): lv for lv in leaves}

    if request.method == "POST":
        allowed = set(shift_choices())
        changed = 0
        for e in employees:
            for d in days:
                field = f"c-{e.id}-{d.isoformat()}"
                if field not in request.form:
                    continue                     # locked cell, or not on the form
                new = request.form[field]
                if new and new not in allowed:
                    continue                     # someone typed something odd
                s = grid.get((e.id, d))
                old = s.shift if s else ""
                if new == old:
                    continue                     # not changed
                if s and s.note:
                    continue                     # approved swap: locked
                lv = on_leave.get((e.id, d))
                if lv and lv.status == "approved":
                    continue                     # approved leave: locked
                if not new:
                    db.session.delete(s)         # blank = no schedule that day
                elif s:
                    s.shift = new
                else:
                    db.session.add(Schedule(employee_id=e.id, date=d, shift=new))
                changed += 1
        db.session.commit()
        flash(f"Saved {changed} change(s).", "success")
        return redirect(url_for("schedule_view", start=start.isoformat(), group=group))

    return render_template(
        "schedule_edit.html", days=days, employees=employees, grid=grid,
        on_leave=on_leave, choices=shift_choices(), group=group, today=now_ph().date(),
    )


@app.route("/schedule/import", methods=["GET", "POST"])
@role_required("admin", "manager")
def schedule_import():
    if request.method == "GET":
        return render_template("schedule_import.html")

    file = request.files.get("file")
    if not file or not file.filename.lower().endswith(".xlsx"):
        flash("Please choose an .xlsx file.")
        return redirect(url_for("schedule_import"))

    wb = load_workbook(BytesIO(file.read()), data_only=True)
    ws = wb["SCHEDULE"] if "SCHEDULE" in wb.sheetnames else wb.worksheets[0]
    employees = {e.employee_no: e for e in Employee.query.all()}

    added = 0
    updated = 0
    errors = []
    rows = ws.iter_rows(min_row=2, max_col=4, values_only=True)
    for row_no, (emp_no, day, shift, punch) in enumerate(rows, start=2):
        if not emp_no and not day and not shift:
            continue  # blank row

        emp = employees.get(clean_emp_no(emp_no)) if emp_no else None
        if emp is None:
            errors.append(f"Row {row_no}: unknown Employee No '{emp_no}'")
            continue
        day = parse_date(day) if day else None
        if day is None:
            errors.append(f"Row {row_no}: can't read the Date")
            continue
        shift = str(shift or "").upper().replace(" ", "")
        if not shift:
            if str(punch or "").strip().upper() == "OFF":
                shift = "OFF"            # blank schedule + OFF punch = a day off
            else:
                continue                 # no schedule on this row: skip it
        if shift != "OFF" and not SHIFT_RE.match(shift):
            errors.append(f"Row {row_no}: can't read Shift '{shift}'")
            continue

        rec = Schedule.query.filter_by(employee_id=emp.id, date=day).first()
        if rec is None:
            rec = Schedule(employee_id=emp.id, date=day, shift=shift)
            db.session.add(rec)
            added += 1
        else:
            if rec.note:   # this day was changed by an approved swap, keep it
                errors.append(f"Row {row_no}: kept {rec.shift} ({rec.note}), approved swap")
                continue
            if LeaveRequest.query.filter_by(employee_id=emp.id, start_date=day,
                                            status="approved").first():
                errors.append(f"Row {row_no}: kept {rec.shift}, {emp.first_name} has an approved leave")
                continue
            rec.shift = shift
            updated += 1

    db.session.commit()
    return render_template("schedule_import.html", added=added, updated=updated, errors=errors)

@app.route("/swaps")
@login_required
def swap_list():
    me = current_user.employee
    for_me, mine = [], []
    if me:
        for_me = (SwapRequest.query.filter_by(partner_id=me.id, status="waiting_partner")
                  .order_by(SwapRequest.filed_at).all())
        mine = (SwapRequest.query.filter(db.or_(SwapRequest.requester_id == me.id,
                                                SwapRequest.partner_id == me.id))
                .order_by(SwapRequest.date1.desc()).all())
    return render_template("swaps.html", for_me=for_me, mine=mine)


@app.route("/swaps/new", methods=["GET", "POST"])
@login_required
def swap_new():
    me = current_user.employee
    if me is None:
        flash("Your account is not linked to an employee.")
        return redirect(url_for("home"))
    partners = (Employee.query.filter(Employee.position == me.position, Employee.id != me.id)
                .order_by(Employee.last_name).all())

    if request.method == "POST":
        kind = request.form["kind"]
        if kind not in ("SS", "SO"):
            abort(400)
        partner = db.session.get(Employee, int(request.form["partner_id"]))
        d1 = date.fromisoformat(request.form["date1"])
        d2 = None
        if kind == "SO" and request.form.get("date2"):
            d2 = date.fromisoformat(request.form["date2"])
        today = now_ph().date()
        first_day = min(d for d in (d1, d2) if d)

        if partner is None or partner.id == me.id or partner.position != me.position:
            problem = "Please pick a partner with the same position."
        elif kind == "SO" and d2 is None:
            problem = "A Swap Off needs two dates."
        elif first_day <= today:
            problem = "Swap dates must be in the future."
        elif swaps_used(me.id, kind, d1) >= SWAP_LIMIT:
            problem = f"You already have a {kind} in this cutoff."
        elif swaps_used(partner.id, kind, d1) >= SWAP_LIMIT:
            problem = f"{partner.first_name} already has a {kind} in this cutoff."
        else:
            problem = swap_problem(kind, me, partner, d1, d2)

        if problem:
            flash(problem)
        else:
            unplanned = (first_day - today).days < SHORT_NOTICE_DAYS
            swap_type = "U" + kind if unplanned else kind
            db.session.add(SwapRequest(
                swap_type=swap_type, requester_id=me.id, partner_id=partner.id,
                date1=d1, date2=d2, reason=request.form["reason"].strip(),
                status="waiting_partner", filed_at=now_ph(),
            ))
            db.session.commit()
            swap = SwapRequest.query.filter_by(requester_id=me.id).order_by(SwapRequest.id.desc()).first()
            notify_swap(swap, "requested, waiting for your partner to accept", partner=False)
            notify_swap(swap, f"requested by {me.first_name}, please open Swaps to accept or decline", requester=False)
            flash(f"{swap_type} request sent to {partner.first_name} to accept.", "success")
            return redirect(url_for("swap_list"))

    return render_template("swap_form.html", partners=partners)


@app.route("/swaps/<int:swap_id>/answer", methods=["POST"])
@login_required
def swap_answer(swap_id):
    swap = db.get_or_404(SwapRequest, swap_id)
    if swap.partner_id != current_user.employee_id or swap.status != "waiting_partner":
        abort(403)
    if request.form.get("action") == "accept":
        problem = swap_problem(swap.swap_type[-2:], swap.requester, swap.partner,
                               swap.date1, swap.date2)
        if problem:
            flash(f"Can't accept: {problem}")
            return redirect(url_for("swap_list"))
        swap.status = "pending"
        flash("Accepted. It now goes to the approver.", "success")
    else:
        swap.status = "declined"
        flash("Swap declined.", "success")
    swap.partner_answered_at = now_ph()
    db.session.commit()
    notify_swap(swap, f"{swap.status} by {swap.partner.first_name}".replace("pending", "accepted"), partner=False)
    return redirect(url_for("swap_list"))


@app.route("/swaps/<int:swap_id>/cancel", methods=["POST"])
@login_required
def swap_cancel(swap_id):
    swap = db.get_or_404(SwapRequest, swap_id)
    if swap.requester_id != current_user.employee_id or swap.status not in ("waiting_partner", "pending"):
        abort(403)
    swap.status = "cancelled"
    db.session.commit()
    flash("Swap request cancelled.", "success")
    return redirect(url_for("swap_list"))


@app.route("/swaps/<int:swap_id>/decide", methods=["POST"])
@role_required("admin", "manager")
def swap_decide(swap_id):
    swap = db.get_or_404(SwapRequest, swap_id)
    action = request.form.get("action")
    if not can_decide_swap(swap, current_user):
        abort(403)
    if action not in ("approve", "reject"):
        abort(400)
    if swap.status != "pending":
        flash(f"This swap was already {swap.status}.")
        return redirect(url_for("leave_queue"))

    if action == "approve":
        problem = swap_problem(swap.swap_type[-2:], swap.requester, swap.partner,
                               swap.date1, swap.date2)
        if problem:
            flash(f"The schedule has changed since this was filed: {problem} Please reject it.")
            return redirect(url_for("leave_queue"))
        apply_swap(swap)
        swap.status = "approved"
    else:
        swap.status = "rejected"
    swap.decided_by_id = current_user.id
    swap.decided_at = now_ph()
    db.session.commit()
    notify_swap(swap, swap.status)
    flash(f"{swap.swap_type} of {swap.requester.first_name} and {swap.partner.first_name} "
          f"{swap.status}.", "success")
    return redirect(url_for("leave_queue"))

@app.route("/reports")
@role_required("admin", "manager")
def report_list():
    start, end = report_period()
    group = request.args.get("group", "all")
    return render_template(
        "reports.html", rows=report_summaries(start, end, group),
        start=start, end=end, group=group, groups=visible_groups(current_user),
        prev=start - timedelta(days=1), nxt=end + timedelta(days=1),
    )


@app.route("/reports/<int:emp_id>")
@login_required
def report_detail(emp_id):
    emp = db.get_or_404(Employee, emp_id)
    if emp.id != current_user.employee_id:
        if current_user.role not in ("admin", "manager"):
            abort(403)
        ids = calendar_employee_ids(current_user)
        if ids is not None and emp.id not in ids:
            abort(403)
    start, end = report_period()
    rows = points_rows(emp, start, end)
    return render_template(
        "report_detail.html", emp=emp, rows=rows, total=summarize(emp, rows),
        start=start, end=end, prev=start - timedelta(days=1), nxt=end + timedelta(days=1),
    )


@app.route("/reports/export")
@role_required("admin", "manager")
def report_export():
    start, end = report_period()
    group = request.args.get("group", "all")

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append([f"Attendance {start:%b %d} - {end:%b %d, %Y}"])
    ws.append(["Employee No", "Name", "Position", "Days worked", "Hours",
               "Lates", "Late minutes", "Absent / No time-in", "No time-out", "Leaves"])
    for s in report_summaries(start, end, group):
        e = s["emp"]
        ws.append([e.employee_no, f"{e.last_name}, {e.first_name}", e.position,
                   s["worked"], s["hours"], s["lates"], s["late_minutes"],
                   s["absent"], s["no_out"], s["leaves"]])

    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, as_attachment=True,
                     download_name=f"attendance_{start:%Y%m%d}_{end:%Y%m%d}.xlsx")

@app.route("/shifts", methods=["GET", "POST"])
@role_required("admin", "manager")
def shift_list():
    if request.method == "POST":
        try:
            begins = datetime.strptime(request.form.get("start", ""), "%H:%M")
            hours = int(request.form.get("hours", ""))
        except ValueError:
            flash("Pick a start time and a length.")
            return redirect(url_for("shift_list"))
        if hours not in SHIFT_LENGTHS:
            flash("A shift must be " + " or ".join(str(h) for h in SHIFT_LENGTHS) + " hours.")
            return redirect(url_for("shift_list"))
        if begins.minute % 15:
            flash("The start time must be on the hour or a quarter past (:00, :15, :30, :45).")
            return redirect(url_for("shift_list"))

        ends = begins + timedelta(hours=hours)
        code = f"{begins:%H%M}-{ends:%H%M}"
        if ShiftType.query.filter_by(code=code).first():
            flash(f"{code} is already on the list.")
        else:
            db.session.add(ShiftType(code=code))
            db.session.commit()
            flash(f"Added {code} ({hours} hours).", "success")
        return redirect(url_for("shift_list"))

    shifts = sorted(ShiftType.query.all(), key=lambda s: (shift_start(s.code) or time(0), s.code))
    rows = [(s, shift_hours(s.code)) for s in shifts]
    return render_template("shifts.html", rows=rows, lengths=SHIFT_LENGTHS)


@app.route("/shifts/<int:shift_id>/delete", methods=["POST"])
@role_required("admin", "manager")
def shift_delete(shift_id):
    s = db.get_or_404(ShiftType, shift_id)
    db.session.delete(s)
    db.session.commit()
    flash(f"Removed {s.code} from the list. Schedules that already use it are not changed.", "success")
    return redirect(url_for("shift_list"))

@app.route("/reports/daily", methods=["GET", "POST"])
@role_required("admin", "manager")
def report_daily():
    if request.method == "POST":
        changed = save_schedule_changes(request.form)
        flash(f"Saved {changed} schedule change(s).", "success")
        return redirect(url_for("report_daily", **request.args))

    rows, f = daily_log()
    start, end = f["start"], f["end"]
    locked = {(s.employee_id, s.date) for s in Schedule.query.filter(
        Schedule.note.isnot(None), Schedule.date >= start, Schedule.date <= end)}
    locked |= {(lv.employee_id, lv.start_date) for lv in LeaveRequest.query.filter(
        LeaveRequest.status == "approved",
        LeaveRequest.start_date >= start, LeaveRequest.start_date <= end)}

    return render_template("report_daily.html", rows=rows, f=f,
                           groups=visible_groups(current_user),
                           choices=shift_choices(), locked=locked,
                           leave_codes=PICK_CODES)


@app.route("/reports/daily/export")
@role_required("admin", "manager")
def report_daily_export():
    rows, f = daily_log()

    wb = Workbook()
    ws = wb.active
    ws.title = "Daily"
    ws.append([f"Daily attendance {f['start']:%b %d} - {f['end']:%b %d, %Y}"])
    ws.append(["Employee No", "Name", "Position", "Date", "Schedule",
               "Time in", "Time out", "Hours", "Late (mins)", "Remarks",
               "Points", "Balance", "Clears on"])
    for r in rows:
        e = r["emp"]
        remark = r["remark"]
        if r["cleared"]:
            remark = (remark + " / " if remark else "") + "Points cleared"
        ws.append([
            e.employee_no, f"{e.last_name}, {e.first_name}", e.position,
            r["date"], r["shift"],
            r["in"].strftime("%b %d %H:%M") if r["in"] else "",
            r["out"].strftime("%b %d %H:%M") if r["out"] else "",
            r["hours"] or "", r["late"] or "", remark,
            r["points"] or "",
            "FOR DISMISSAL" if r["dismissal"] else r["balance"],
            r["clears_on"] if r["clears_on"] else "",
        ])
    for cell in ws["D"][2:] + ws["M"][2:]:
        cell.number_format = "DD-MMM-YYYY"

    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, as_attachment=True,
                     download_name=f"daily_{f['start']:%Y%m%d}_{f['end']:%Y%m%d}.xlsx")

EMP_COLUMNS = ["Employee No", "First Name", "Last Name", "Position", "Department",
               "Email", "Supervisor No", "Final Approver No", "Username", "Role"]


def text_cell(value):
    return str(value).strip() if value is not None else ""


def employee_sheet(data):
    wb = load_workbook(BytesIO(data), data_only=True)
    return wb["EMPLOYEES"] if "EMPLOYEES" in wb.sheetnames else wb.worksheets[0]


def name_key(last, first):
    return (" ".join(last.upper().split()), " ".join(first.upper().split()))


def employee_name_clashes(ws):
    """Rows with a NEW Employee No whose name is already in the app under another number."""
    numbers = {e.employee_no for e in Employee.query.all()}
    by_name = {name_key(e.last_name, e.first_name): e for e in Employee.query.all()}
    clashes = []
    for row_no, row in enumerate(ws.iter_rows(min_row=2, max_col=10, values_only=True), start=2):
        if not any(row):
            continue
        emp_no = clean_emp_no(row[0]) if row[0] is not None else ""
        first, last = text_cell(row[1]), text_cell(row[2])
        if not emp_no or emp_no in numbers or not first or not last:
            continue
        same = by_name.get(name_key(last, first))
        if same is not None:
            clashes.append({"row": row_no, "name": f"{first} {last}",
                            "old": same.employee_no, "new": emp_no})
    return clashes


def pending_import_path(token):
    return os.path.join(app.instance_path, f"emp_import_{token}.xlsx")


@app.route("/employees/import", methods=["GET", "POST"])
@role_required("admin")
def employee_import():
    if request.method == "GET":
        return render_template("employee_import.html", columns=EMP_COLUMNS)

    temp_password = request.form.get("temp_password", "")
    if len(temp_password) < 8:
        flash("The temporary password must be at least 8 characters.")
        return redirect(url_for("employee_import"))

    token = request.form.get("token", "")
    if token:
        # 2nd visit: you answered the "same person?" questions
        if not re.fullmatch(r"[0-9a-f]{16}", token):
            abort(400)
        path = pending_import_path(token)
        if not os.path.exists(path):
            flash("That upload has expired. Please upload the file again.")
            return redirect(url_for("employee_import"))
        with open(path, "rb") as fh:
            data = fh.read()
        os.remove(path)
        choices = {int(k[2:]): v for k, v in request.form.items() if k.startswith("c-")}
    else:
        # 1st visit: a new file
        file = request.files.get("file")
        if not file or not file.filename.lower().endswith(".xlsx"):
            flash("Please choose an .xlsx file.")
            return redirect(url_for("employee_import"))
        data = file.read()
        clashes = employee_name_clashes(employee_sheet(data))
        if clashes:
            # keep the file for a moment and ask first; nothing is saved yet
            token = secrets.token_hex(8)
            with open(pending_import_path(token), "wb") as fh:
                fh.write(data)
            return render_template("employee_import.html", columns=EMP_COLUMNS, clashes=clashes,
                                   token=token, temp_password=temp_password)
        choices = {}

    ws = employee_sheet(data)
    by_no = {e.employee_no: e for e in Employee.query.all()}
    by_name = {name_key(e.last_name, e.first_name): e for e in Employee.query.all()}

    added = updated = logins_added = 0
    errors = []
    links = []     # (row, employee, supervisor no, final approver no) for the 2nd pass
    logins = []    # (row, employee, username, role) for the 3rd pass

    # --- 1st pass: add or update employees ---
    rows = ws.iter_rows(min_row=2, max_col=10, values_only=True)
    for row_no, row in enumerate(rows, start=2):
        if not any(row):
            continue  # blank row
        emp_no = clean_emp_no(row[0]) if row[0] is not None else ""
        first, last, position, dept, email = (text_cell(v) for v in row[1:6])
        sup_no = clean_emp_no(row[6]) if row[6] is not None else ""
        final_no = clean_emp_no(row[7]) if row[7] is not None else ""
        username, role = text_cell(row[8]), text_cell(row[9]).lower() or "employee"

        if not emp_no:
            errors.append(f"Row {row_no}: Employee No is missing")
            continue
        if position and position not in POSITIONS:
            errors.append(f"Row {row_no}: unknown Position '{position}'")
            continue
        if email and "@" not in email:
            errors.append(f"Row {row_no}: '{email}' doesn't look like an email")
            continue

        emp = by_no.get(emp_no)
        choice = choices.get(row_no, "new")
        if emp is None and choice == "skip":
            errors.append(f"Row {row_no}: skipped {first} {last}, as you chose")
            continue
        if emp is None and choice == "renumber" and first and last:
            same = by_name.get(name_key(last, first))
            if same is not None:
                errors.append(f"Row {row_no}: {first} {last} was {same.employee_no}, now {emp_no}")
                by_no.pop(same.employee_no, None)
                same.employee_no = emp_no
                by_no[emp_no] = same
                emp = same

        if emp is None:
            if not first or not last:
                errors.append(f"Row {row_no}: a new employee needs a First and Last Name")
                continue
            emp = Employee(employee_no=emp_no, first_name=first, last_name=last)
            db.session.add(emp)
            by_no[emp_no] = emp
            added += 1
        else:
            updated += 1
        if first:
            emp.first_name = first
        if last:
            emp.last_name = last
        if position:
            emp.position = position
        if dept:
            emp.department = dept
        if email:
            emp.email = email
        if sup_no or final_no:
            links.append((row_no, emp, sup_no, final_no))
        if username:
            logins.append((row_no, emp, username, role))

    db.session.flush()   # gives the new employees their ids

    # --- 2nd pass: supervisors and final approvers ---
    for row_no, emp, sup_no, final_no in links:
        for no, field, label in ((sup_no, "supervisor_id", "Supervisor No"),
                                 (final_no, "final_approver_id", "Final Approver No")):
            if not no:
                continue
            boss = by_no.get(no)
            if boss is None:
                errors.append(f"Row {row_no}: {label} '{no}' not found")
            elif boss.id == emp.id:
                errors.append(f"Row {row_no}: {label} can't be the employee themselves")
            else:
                setattr(emp, field, boss.id)

    # --- 3rd pass: logins ---
    for row_no, emp, username, role in logins:
        if role not in ("employee", "manager"):
            errors.append(f"Row {row_no}: Role must be employee or manager (make admins on the Users page)")
        elif User.query.filter_by(employee_id=emp.id).first():
            errors.append(f"Row {row_no}: {emp.first_name} already has a login, so it was kept")
        elif User.query.filter_by(username=username).first():
            errors.append(f"Row {row_no}: username '{username}' is already taken")
        else:
            db.session.add(User(
                username=username, role=role, employee_id=emp.id,
                password_hash=generate_password_hash(temp_password),
                must_change_password=True,
            ))
            db.session.flush()   # so the next rows see this username as taken
            logins_added += 1

    db.session.commit()
    return render_template("employee_import.html", columns=EMP_COLUMNS, added=added,
                           updated=updated, logins_added=logins_added, errors=errors)


# Create the tables if they don't exist yet
with app.app_context():
    db.create_all()


MAX_WEEK_UPLOAD_DAYS = 92
WEEKDAYS = ["MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN"]
WEEK_TIME_RE = re.compile(r"(\d{1,2})(?::?(\d{2}))?(AM|PM|NN|MN)")


def week_cell_shift(value, hours):
    """'1045AM' + 9 hours -> '1045-1945'. 'OFF' -> 'OFF'. Blank -> None.
    Raises ValueError if the cell can't be read."""
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, datetime):
        value = value.time()
    if isinstance(value, time):
        begins = value                                  # Excel saved it as a real time
    else:
        text = str(value).strip().upper().replace(" ", "")
        if text in ("OFF", "RD"):
            return "OFF"
        if SHIFT_RE.match(text):
            return text                                 # already a full shift like 1045-1945
        m = WEEK_TIME_RE.fullmatch(text)
        if not m:
            raise ValueError
        hour = int(m.group(1)) % 12
        if m.group(3) in ("PM", "NN"):
            hour += 12
        begins = time(hour, int(m.group(2) or 0))
    ends = (datetime.combine(date.today(), begins) + timedelta(hours=hours)).time()
    return f"{begins:%H%M}-{ends:%H%M}"


def match_employee(control, name, by_no, by_name):
    """Find an employee from '7012 / 3040 / 50031' and/or 'PAWIG, JHEREMY'."""
    for part in [control] + re.split(r"[/\s,]+", control):
        if part and clean_emp_no(part) in by_no:
            return by_no[clean_emp_no(part)]
    return by_name.get(re.sub(r"\s+", " ", name.upper()))


@app.route("/schedule/import-week", methods=["GET", "POST"])
@role_required("admin", "manager")
def schedule_week_import():
    first, last = cutoff_period(now_ph().date())
    form = {"start": first.isoformat(), "end": last.isoformat(), "hours": "9"}
    if request.method == "GET":
        return render_template("schedule_week_import.html", form=form, lengths=SHIFT_LENGTHS)

    form = {k: request.form.get(k, form[k]) for k in form}
    file = request.files.get("file")
    try:
        start = date.fromisoformat(form["start"])
        end = date.fromisoformat(form["end"])
        hours = int(form["hours"])
    except ValueError:
        flash("Please pick the dates and the shift length.")
        return redirect(url_for("schedule_week_import"))
    if not file or not file.filename.lower().endswith(".xlsx"):
        flash("Please choose an .xlsx file.")
        return redirect(url_for("schedule_week_import"))
    if end < start:
        start, end = end, start
    if (end - start).days >= MAX_WEEK_UPLOAD_DAYS:
        flash(f"Please pick at most {MAX_WEEK_UPLOAD_DAYS} days (about 3 months).")
        return redirect(url_for("schedule_week_import"))

    wb = load_workbook(BytesIO(file.read()), data_only=True)
    ws = wb["SCHEDULE"] if "SCHEDULE" in wb.sheetnames else wb.worksheets[0]
    grid = [list(r) for r in ws.iter_rows(values_only=True)]

    # 1) the header row is the first row with MON, TUE, WED... in it
    head, day_col = None, {}
    for i, row in enumerate(grid[:30]):
        found = {}
        for c, v in enumerate(row):
            word = str(v or "").strip().upper()[:3]
            if word in WEEKDAYS:
                found[WEEKDAYS.index(word)] = c        # 0 = Monday ... 6 = Sunday
        if len(found) >= 5:
            head, day_col = i, found
            break
    if head is None:
        flash("Couldn't find the row with MON, TUE, WED... in it.")
        return redirect(url_for("schedule_week_import"))
    first_day_col = min(day_col.values())

    employees = Employee.query.all()
    by_no = {e.employee_no: e for e in employees}
    by_name = {f"{e.last_name}, {e.first_name}".upper(): e for e in employees}
    allowed = calendar_employee_ids(current_user, "all")   # None = everyone

    days = [start + timedelta(days=n) for n in range((end - start).days + 1)]
    counts = {"added": 0, "updated": 0, "same": 0}
    people = 0
    errors = []

    # 2) every row with a name or number on the left is one employee's week
    for i in range(head + 1, len(grid)):
        row = grid[i]
        left = [str(v).strip() for v in row[:first_day_col] if v is not None and str(v).strip()]
        name = next((t for t in left if "," in t), "")
        control = next((t for t in left if re.search(r"\d", t) and "," not in t), "")
        if not name and not control:
            continue                                    # title, totals or blank row
        row_no = i + 1
        emp = match_employee(control, name, by_no, by_name)
        if emp is None:
            errors.append(f"Row {row_no}: can't find {name or control} in Employees")
            continue
        if allowed is not None and emp.id not in allowed:
            errors.append(f"Row {row_no}: {emp.first_name} {emp.last_name} isn't in your group")
            continue
        people += 1

        for d in days:
            c = day_col.get(d.weekday())
            value = row[c] if c is not None and c < len(row) else None
            try:
                shift = week_cell_shift(value, hours)
            except ValueError:
                errors.append(f"Row {row_no}: can't read '{value}' under {WEEKDAYS[d.weekday()]}")
                break                                   # one note per row is enough
            if shift is None:
                continue                                # blank cell: leave that day alone
            result = save_shift(emp, d, shift)
            if result in counts:
                counts[result] += 1
            else:
                errors.append(f"Row {row_no}, {d:%b %d}: {result}")

    db.session.commit()
    return render_template("schedule_week_import.html", form=form, lengths=SHIFT_LENGTHS,
                           counts=counts, people=people, days=len(days), errors=errors)


if __name__ == "__main__":
    app.run(debug=True)