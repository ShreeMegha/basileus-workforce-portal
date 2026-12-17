from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, Response, send_from_directory
from werkzeug.middleware.proxy_fix import ProxyFix
import mysql.connector
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, date, timedelta, time, timezone
import calendar
import os
import re
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass
import base64
import csv
import io
import smtplib
from email.message import EmailMessage
from openpyxl import Workbook, load_workbook

app = Flask(__name__)
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)
app.secret_key = os.getenv("SECRET_KEY", "basileus_technologies_secret_key")

# Mobile & Cloud HTTPS Session Configuration
IS_PRODUCTION = os.getenv("IS_PRODUCTION", "false").lower() == "true"
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(days=7)
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = IS_PRODUCTION

DB_CONFIG = {
    "host": os.getenv("DB_HOST", "localhost"),
    "port": int(os.getenv("DB_PORT", 3306)),
    "user": os.getenv("DB_USER", "root"),
    "password": os.getenv("DB_PASSWORD", "12345"),
    "database": os.getenv("DB_NAME", "zoho_auth_db")
}

# India Standard Time (UTC+05:30) helpers so cloud UTC servers stay synced with IST
IST_TZ = timezone(timedelta(hours=5, minutes=30))

def now_ist():
    """Return current IST time as naive datetime for MySQL DATETIME columns."""
    return datetime.now(IST_TZ).replace(tzinfo=None)

def today_ist():
    """Return current calendar date in IST."""
    return now_ist().date()

def iso_ist(dt):
    """Format a naive IST datetime with explicit +05:30 offset for JS Date parsing."""
    return dt.replace(tzinfo=IST_TZ).isoformat() if dt else ""

SMTP_EMAIL = os.getenv("SMTP_EMAIL", "your_company_email@gmail.com")
SMTP_APP_PASSWORD = os.getenv("SMTP_APP_PASSWORD", "your_16_char_app_password")

STANDARD_EMPLOYEE_HEADERS = [
    "First Name", "Last Name", "Mobile", "Email", "Password", "Department", "Designation"
]
EMAIL_REGEX = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

def normalize_mobile(raw_val):
    s = str(raw_val or "").strip().replace(" ", "").replace("-", "")
    if s.endswith(".0"):
        s = s[:-2]
    if not s:
        return ""
    if s.startswith("+"):
        digits = s[1:]
        return s if (digits.isdigit() and 8 <= len(digits) <= 15) else ""
    if s.isdigit() and 7 <= len(s) <= 15:
        return f"+91{s}" if len(s) == 10 else f"+{s}"
    return ""

def validate_employee_records(raw_rows, existing_emails, existing_mobiles):
    valid_employees = []
    errors = []
    seen_emails = set()
    seen_mobiles = set()

    for row_num, rec in raw_rows:
        fname = str(rec.get("first_name") or "").strip()
        lname = str(rec.get("last_name") or "").strip()
        raw_mob = str(rec.get("mobile") or "").strip()
        mobile = normalize_mobile(raw_mob)
        email = str(rec.get("email") or "").strip().lower()
        password = str(rec.get("password") or "").strip()
        dept = str(rec.get("department") or "").strip()
        desig = str(rec.get("designation") or "").strip()

        row_errs = []
        if not fname:
            row_errs.append("First Name is required")
        if not lname:
            row_errs.append("Last Name is required")
        if not mobile:
            row_errs.append(f"Invalid Mobile '{raw_mob}' (enter 10 digits or +CountryCodeNumber)")
        if not email or not EMAIL_REGEX.match(email):
            row_errs.append(f"Invalid Email '{email}'")
        if len(password) < 6:
            row_errs.append("Password must be at least 6 characters")
        if not dept:
            row_errs.append("Department is required")
        if not desig:
            row_errs.append("Designation is required")

        if email and email in existing_emails:
            row_errs.append(f"Email '{email}' already exists in portal")
        elif email and email in seen_emails:
            row_errs.append(f"Duplicate Email '{email}' inside file")

        if mobile and mobile in existing_mobiles:
            row_errs.append(f"Mobile '{mobile}' already exists in portal")
        elif mobile and mobile in seen_mobiles:
            row_errs.append(f"Duplicate Mobile '{mobile}' inside file")

        if row_errs:
            errors.append(f"Row {row_num}: " + "; ".join(row_errs))
        else:
            seen_emails.add(email)
            seen_mobiles.add(mobile)
            valid_employees.append({
                "first_name": fname,
                "last_name": lname,
                "mobile": mobile,
                "email": email,
                "password": password,
                "department": dept,
                "designation": desig
            })

    return valid_employees, errors

def get_db_connection():
    return mysql.connector.connect(**DB_CONFIG)

def format_hms(total_secs):
    hrs, rem = divmod(int(total_secs), 3600)
    mins, secs = divmod(rem, 60)
    return f"{hrs:02d}:{mins:02d}:{secs:02d}"

def format_hm(total_secs):
    hrs, rem = divmod(int(total_secs), 3600)
    mins = rem // 60
    return f"{hrs:02d}:{mins:02d}"

def to_datetime(work_date, t_val):
    if isinstance(t_val, timedelta):
        return datetime.combine(work_date, time(0, 0)) + t_val
    if isinstance(t_val, time):
        return datetime.combine(work_date, t_val)
    t_str = str(t_val)[:5]
    return datetime.combine(work_date, datetime.strptime(t_str, "%H:%M").time())

def send_encashment_email(to_email, emp_name, balance):
    if "your_company_email" in SMTP_EMAIL:
        print(f"[AUTO-EMAIL LOG] To: {to_email} | {emp_name} reached {balance} Encashment Leaves.")
        return False
    try:
        msg = EmailMessage()
        msg["Subject"] = "Basileus Technologies - 30 Encashment Leave Limit Reached"
        msg["From"] = SMTP_EMAIL
        msg["To"] = to_email
        msg.set_content(
            f"Hi {emp_name},\n\n"
            f"You have reached {balance} days in your Encashment Leave balance (30-day limit).\n"
            f"Please review your Leave Tracker or contact HR for encashment processing.\n\n"
            f"Regards,\nBasileus Technologies Workforce Portal"
        )
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login(SMTP_EMAIL, SMTP_APP_PASSWORD)
            smtp.send_message(msg)
        return True
    except Exception as e:
        print(f"Email error: {e}")
        return False

@app.route("/")
def home():
    return redirect(url_for("signin"))

# PWA Manifest, Service Worker (Root Scope) & Offline Fallback
@app.route("/manifest.json")
def pwa_manifest():
    return send_from_directory("static", "manifest.json", mimetype="application/manifest+json")

@app.route("/sw.js")
def pwa_sw():
    resp = send_from_directory("static", "sw.js", mimetype="application/javascript")
    resp.headers["Service-Worker-Allowed"] = "/"
    resp.headers["Cache-Control"] = "no-cache"
    return resp

@app.route("/offline")
def offline_page():
    return render_template("offline.html")

# 1. SIGN UP
@app.route("/signup", methods=["GET", "POST"])
def signup():
    if request.method == "POST":
        first_name = request.form.get("first_name").strip()
        last_name = request.form.get("last_name").strip()
        country_code = request.form.get("country_code", "+91").strip()
        mobile = f"{country_code}{request.form.get('mobile').strip()}"
        email = request.form.get("email").strip().lower()
        password = request.form.get("password")
        role = request.form.get("role", "Employee")

        hashed_pw = generate_password_hash(password)
        try:
            conn = get_db_connection()
            cursor = conn.cursor()
            cursor.execute(
                """INSERT INTO users (first_name, last_name, mobile, email, password_hash, role)
                   VALUES (%s, %s, %s, %s, %s, %s)""",
                (first_name, last_name, mobile, email, hashed_pw, role)
            )
            conn.commit()
            cursor.close()
            conn.close()
            flash("Account created successfully! Please sign in.", "success")
            return redirect(url_for("signin"))
        except mysql.connector.IntegrityError:
            flash("Email or Mobile number already exists!", "error")
            return redirect(url_for("signup"))
        except Exception as e:
            flash(f"Database error: {e}", "error")
            return redirect(url_for("signup"))
    return render_template("signup.html")

# 2. CHECK USER API
@app.route("/check_user", methods=["POST"])
def check_user():
    data = request.get_json()
    identifier = data.get("identifier", "").strip()
    role = data.get("role", "Employee")
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute(
        "SELECT id, email, role FROM users WHERE (email = %s OR mobile = %s OR mobile LIKE %s) AND role = %s",
        (identifier.lower(), identifier, f"%{identifier}", role)
    )
    user = cursor.fetchone()
    cursor.close()
    conn.close()
    if user:
        return jsonify({"exists": True, "email": user["email"]})
    return jsonify({"exists": False, "message": f"No {role} account found with that email or mobile number."})

# 3. SIGN IN
@app.route("/signin", methods=["GET", "POST"])
def signin():
    if request.method == "POST":
        identifier = request.form.get("identifier").strip()
        password = request.form.get("password")
        role = request.form.get("role", "Employee")
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute(
            "SELECT * FROM users WHERE (email = %s OR mobile = %s OR mobile LIKE %s) AND role = %s",
            (identifier.lower(), identifier, f"%{identifier}", role)
        )
        user = cursor.fetchone()
        cursor.close()
        conn.close()
        if user and check_password_hash(user["password_hash"], password):
            session.permanent = True
            session["user_id"] = user["id"]
            session["user_name"] = f"{user['first_name']} {user['last_name']}"
            session["user_initials"] = f"{user['first_name'][0]}{user['last_name'][0]}".upper()
            session["user_role"] = user["role"]
            session["user_email"] = user["email"]
            return redirect(url_for("dashboard"))
        else:
            flash("Invalid credentials or role. Please try again.", "error")
            return redirect(url_for("signin"))
    return render_template("signin.html")

# 4. UPLOAD PROFILE PHOTO (< 50 KB)
@app.route("/upload_photo", methods=["POST"])
def upload_photo():
    if "user_id" not in session:
        return jsonify({"error": "Unauthorized"}), 401
    file = request.files.get("photo")
    if not file:
        return jsonify({"error": "No file selected."}), 400
    file_bytes = file.read()
    if len(file_bytes) > 50 * 1024:
        return jsonify({"error": "Photo must be less than 50 KB."}), 400
    mime = file.mimetype or "image/png"
    b64_data = f"data:{mime};base64,{base64.b64encode(file_bytes).decode('utf-8')}"
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("UPDATE users SET profile_photo = %s WHERE id = %s", (b64_data, session["user_id"]))
    conn.commit()
    cursor.close()
    conn.close()
    return jsonify({"status": "ok", "photo_url": b64_data})

# 4B. UPDATE USER PROFILE
@app.route("/update_profile", methods=["POST"])
def update_profile():
    if "user_id" not in session:
        return redirect(url_for("signin"))
    first_name = request.form.get("first_name", "").strip()
    last_name = request.form.get("last_name", "").strip()
    mobile = request.form.get("mobile", "").strip()
    dob = request.form.get("dob") or None
    gender = request.form.get("gender") or None
    department = request.form.get("department", "").strip()
    designation = request.form.get("designation", "").strip()
    emergency_contact = request.form.get("emergency_contact", "").strip()
    address = request.form.get("address", "").strip()

    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute(
        """UPDATE users
           SET first_name=%s, last_name=%s, mobile=%s, dob=%s, gender=%s,
               department=%s, designation=%s, emergency_contact=%s, address=%s
           WHERE id=%s""",
        (first_name, last_name, mobile, dob, gender, department, designation, emergency_contact, address, session["user_id"])
    )
    conn.commit()
    cursor.close()
    conn.close()
    if first_name and last_name:
        session["user_name"] = f"{first_name} {last_name}"
        session["user_initials"] = f"{first_name[0]}{last_name[0]}".upper()
    return redirect(url_for("dashboard") + "#profile")

# 5. DASHBOARD
@app.route("/dashboard")
def dashboard():
    if "user_id" not in session:
        return redirect(url_for("signin"))

    today = today_ist()
    last_day_num = calendar.monthrange(today.year, today.month)[1]
    month_end_iso = date(today.year, today.month, last_day_num).strftime("%Y-%m-%d")

    selected_year = request.args.get("year", default=today.year, type=int)
    week_offset = request.args.get("week_offset", default=0, type=int)

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    # Auto-approve pending leaves older than 3 days
    cursor.execute("""
        UPDATE leave_requests
        SET status = 'Auto-Approved'
        WHERE status = 'Pending' AND created_at <= NOW() - INTERVAL 3 DAY
    """)
    conn.commit()

    cursor.execute("SELECT * FROM users WHERE id = %s", (session["user_id"],))
    u_row = cursor.fetchone()
    profile_photo = u_row["profile_photo"] if u_row and u_row["profile_photo"] else ""
    mail_sent = u_row["encashment_mail_sent"] if u_row else 0

    # A. Approved leaves for current user (includes availed Restricted Holidays stored as 'Optional Holidays')
    cursor.execute(
        "SELECT start_date, end_date, leave_type FROM leave_requests WHERE user_id = %s AND status IN ('Approved', 'Auto-Approved')",
        (session["user_id"],)
    )
    approved_leaves = cursor.fetchall()

    # Active (Pending/Approved/Auto-Approved) Optional Holiday dates for current user
    cursor.execute(
        "SELECT start_date, end_date FROM leave_requests WHERE user_id = %s AND leave_type = 'Optional Holidays' AND status IN ('Pending', 'Approved', 'Auto-Approved')",
        (session["user_id"],)
    )
    availed_rh_dates = set()
    for row_opt in cursor.fetchall():
        c_d = row_opt["start_date"]
        while c_d <= row_opt["end_date"]:
            availed_rh_dates.add(c_d)
            c_d += timedelta(days=1)

    def get_leave_for_date(d):
        for lv in approved_leaves:
            if lv["start_date"] <= d <= lv["end_date"]:
                return lv["leave_type"]
        return None

    # Fetch all Company Holidays (apply organization-wide; office shuts down)
    cursor.execute("SELECT holiday_date, holiday_name FROM holidays WHERE holiday_type = 'Company Holiday'")
    company_holiday_map = {r["holiday_date"]: r["holiday_name"] for r in cursor.fetchall()}

    is_company_holiday_today = today in company_holiday_map
    is_on_leave_today = bool(get_leave_for_date(today)) or is_company_holiday_today
    today_off_label = (
        f"Company Holiday ({company_holiday_map[today]}) • Office Closed"
        if is_company_holiday_today
        else f"On {get_leave_for_date(today)} • Active"
    )

    # B. Today's accumulated seconds & active check-in (calculated strictly per logged-in user in IST)
    now_dt = now_ist()
    cursor.execute(
        "SELECT COALESCE(SUM(duration_seconds), 0) AS prev_secs FROM attendance WHERE user_id = %s AND work_date = %s AND check_out IS NOT NULL",
        (session["user_id"], today)
    )
    prev_secs = int(cursor.fetchone()["prev_secs"])

    cursor.execute(
        "SELECT id, check_in FROM attendance WHERE user_id = %s AND work_date = %s AND check_out IS NULL ORDER BY id DESC LIMIT 1",
        (session["user_id"], today)
    )
    active_row = cursor.fetchone()
    is_checked_in = bool(active_row)
    active_elapsed_secs = max(0, int((now_dt - active_row["check_in"]).total_seconds())) if active_row else 0
    active_checkin_iso = iso_ist(active_row["check_in"]) if active_row else ""

    # C. Weekly Work Schedule & Attendance Summary
    # - Company Holidays: Office shuts down for all employees (status = Company Holiday)
    # - Restricted Holidays: Normal operations continue unless the employee availed it (which appears as Optional Holidays)
    base_sunday = today - timedelta(days=(today.weekday() + 1) % 7)
    start_of_week = base_sunday + timedelta(weeks=week_offset)
    week_days = []
    att_present = 0
    att_paid_leave = 0
    att_holidays = 0
    att_weekend = 0

    for i in range(7):
        d = start_of_week + timedelta(days=i)
        lv_type = get_leave_for_date(d)
        comp_hol_name = company_holiday_map.get(d)

        cursor.execute(
            "SELECT MIN(check_in) AS first_in, MAX(check_out) AS last_out, COALESCE(SUM(duration_seconds), 0) AS total_s FROM attendance WHERE user_id = %s AND work_date = %s",
            (session["user_id"], d)
        )
        att_r = cursor.fetchone()
        total_s = int(att_r["total_s"])
        if d == today and is_checked_in:
            total_s += active_elapsed_secs
        first_in = att_r["first_in"]
        last_out = att_r["last_out"]

        is_off_day = False
        if d.weekday() in (5, 6):
            status = "Weekend"
            att_weekend += 1
            is_off_day = True
            first_in_str = "-"
            last_out_str = "-"
            late_by_str = ""
            hrs_worked = "00:00"
            hrs_label = ""
        elif comp_hol_name:
            status = "Company Holiday"
            att_holidays += 1
            is_off_day = True
            first_in_str = "-"
            last_out_str = "-"
            late_by_str = ""
            hrs_worked = "00:00"
            hrs_label = ""
        elif lv_type:
            status = lv_type
            att_paid_leave += 1
            is_off_day = True
            first_in_str = "-"
            last_out_str = "-"
            late_by_str = ""
            hrs_worked = "00:00"
            hrs_label = ""
        else:
            first_in_str = first_in.strftime("%I:%M %p") if first_in else "-"
            last_out_str = last_out.strftime("%I:%M %p") if last_out else ("-" if not first_in else "Active")
            hrs_worked = format_hm(total_s) if total_s > 0 else "00:00"
            hrs_label = f"{hrs_worked} Hrs" if total_s > 0 else ""

            late_by_str = ""
            if first_in:
                shift_start = datetime.combine(d, time(9, 0, 0))
                if first_in > shift_start:
                    late_secs = int((first_in - shift_start).total_seconds())
                    late_by_str = f"Late by {format_hm(late_secs)}"

            if total_s > 0 or first_in:
                status = "Present"
                att_present += 1
            elif d == today:
                status = "Today"
            elif d > today:
                status = "Scheduled"
            else:
                status = "Absent"

        week_days.append({
            "raw_date": d.strftime("%Y-%m-%d"),
            "date_full": d.strftime("%a, %d-%b-%Y"),
            "day_short": d.strftime("%a"),
            "day_num": d.strftime("%d"),
            "is_today": (d == today),
            "status": status,
            "is_leave": bool(lv_type),
            "is_company_holiday": bool(comp_hol_name),
            "is_off_day": is_off_day,
            "first_in": first_in_str,
            "last_out": last_out_str,
            "late_by": late_by_str,
            "hrs_worked": hrs_worked,
            "hrs": hrs_label,
            "payable": "05:00" if (status in ("Present", "Weekend", "Company Holiday") or lv_type) else "-"
        })

    week_range = f"{start_of_week.strftime('%d-%b-%Y')} - {(start_of_week + timedelta(days=6)).strftime('%d-%b-%Y')}"
    att_summary = {
        "payable_days": att_present + att_paid_leave + att_holidays + att_weekend,
        "present": att_present,
        "on_duty": 0,
        "paid_leave": att_paid_leave,
        "holidays": att_holidays,
        "weekend": att_weekend
    }

    # C2. Attendance Calendar Events
    att_calendar_events = []
    cursor.execute("""
        SELECT work_date, MIN(check_in) AS first_in, MAX(check_out) AS last_out, COALESCE(SUM(duration_seconds), 0) AS total_s
        FROM attendance WHERE user_id = %s GROUP BY work_date
    """, (session["user_id"],))
    for ar in cursor.fetchall():
        wd = ar["work_date"]
        if get_leave_for_date(wd) or wd in company_holiday_map:
            continue
        cal_secs = int(ar["total_s"]) + (active_elapsed_secs if (wd == today and is_checked_in) else 0)
        hrs_txt = format_hm(cal_secs) if cal_secs > 0 else "Active"
        att_calendar_events.append({
            "date": wd.strftime("%Y-%m-%d"),
            "title": f"Present ({hrs_txt})",
            "kind": "present"
        })

    for lv in approved_leaves:
        cur_d = lv["start_date"]
        while cur_d <= lv["end_date"]:
            if cur_d.weekday() < 5:
                att_calendar_events.append({
                    "date": cur_d.strftime("%Y-%m-%d"),
                    "title": lv["leave_type"],
                    "kind": "leave"
                })
            cur_d += timedelta(days=1)

    # D. Holidays filtered strictly by selected_year
    cursor.execute("SELECT * FROM holidays WHERE YEAR(holiday_date) = %s ORDER BY holiday_date ASC", (selected_year,))
    all_holidays = cursor.fetchall()
    upcoming_holidays = []
    past_holidays = []
    calendar_events = []
    holidays_table = []
    upcoming_restricted_holidays = []

    for h in all_holidays:
        is_upcoming = h["holiday_date"] >= today
        is_restricted = (h["holiday_type"] == "Restricted Holiday")
        is_availed = h["holiday_date"] in availed_rh_dates

        h_item = {
            "id": h["id"],
            "name": h["holiday_name"],
            "raw_date": h["holiday_date"].strftime("%Y-%m-%d"),
            "date_display": h["holiday_date"].strftime("%d-%b-%Y, %a"),
            "location": h.get("location") or "Chennai",
            "shift": "General Shift",
            "type": h["holiday_type"],
            "is_upcoming": is_upcoming,
            "is_restricted": is_restricted,
            "is_availed": is_availed
        }
        holidays_table.append(h_item)

        if is_restricted and is_upcoming and not is_availed:
            upcoming_restricted_holidays.append({
                "id": h["id"],
                "name": h["holiday_name"],
                "raw_date": h["holiday_date"].strftime("%Y-%m-%d"),
                "date_display": h["holiday_date"].strftime("%d-%b-%Y, %a")
            })

        # Calendar display: Company Holidays show for everyone; Restricted Holidays show as optional tag if not availed
        if not is_restricted:
            ev = {"date": h["holiday_date"].strftime("%Y-%m-%d"), "title": f"{h['holiday_name']} (Closed)", "kind": "holiday"}
            calendar_events.append(ev)
            att_calendar_events.append(ev)
        elif not is_availed:
            ev_rh = {"date": h["holiday_date"].strftime("%Y-%m-%d"), "title": f"RH: {h['holiday_name']}", "kind": "restricted"}
            calendar_events.append(ev_rh)

        if is_upcoming:
            upcoming_holidays.append(h_item)
        else:
            past_holidays.append(h_item)

    # E. Leaves filtered strictly by selected_year + Dates-Only Tooltip List
    cursor.execute(
        "SELECT * FROM leave_requests WHERE user_id = %s AND YEAR(start_date) = %s ORDER BY start_date DESC",
        (session["user_id"], selected_year)
    )
    user_leaves = cursor.fetchall()

    booked_map = {"Annual Leave": 0.0, "Encashment Leave": 0.0, "Maternity Leave": 0.0, "Optional Holidays": 0.0, "Paternity Leave": 0.0}
    booked_dates_map = {k: [] for k in booked_map}
    total_booked = 0.0
    upcoming_leaves = []
    past_leaves = []

    for lv in user_leaves:
        days = float(lv["total_days"])
        date_str = (
            lv["start_date"].strftime("%d-%b-%Y")
            if lv["start_date"] == lv["end_date"]
            else f"{lv['start_date'].strftime('%d-%b-%Y')} to {lv['end_date'].strftime('%d-%b-%Y')}"
        )

        if lv["status"] in ("Approved", "Auto-Approved") and lv["leave_type"] in booked_map:
            booked_map[lv["leave_type"]] += days
            total_booked += days
            booked_dates_map[lv["leave_type"]].append(date_str)

        if lv["status"] != "Cancelled":
            cur_d = lv["start_date"]
            while cur_d <= lv["end_date"]:
                if cur_d.weekday() < 5:
                    calendar_events.append({
                        "date": cur_d.strftime("%Y-%m-%d"),
                        "title": lv["leave_type"],
                        "kind": "leave",
                        "status": lv["status"]
                    })
                cur_d += timedelta(days=1)

        item = {
            "id": lv["id"],
            "date_display": lv["start_date"].strftime("%d-%b-%Y, %A") if lv["start_date"] == lv["end_date"]
                            else f"{lv['start_date'].strftime('%d-%b-%Y, %a')} → {lv['end_date'].strftime('%d-%b-%Y, %a')}",
            "leave_type": lv["leave_type"],
            "reason": lv["reason"] or "",
            "days": f"{days:g} day" if days <= 1 else f"{days:g} days",
            "status": lv["status"],
            "can_cancel": (lv["start_date"] >= today) and (lv["status"] in ("Pending", "Approved", "Auto-Approved")),
            "kind": "leave"
        }
        if lv["start_date"] >= today:
            upcoming_leaves.append(item)
        else:
            past_leaves.append(item)

    # F. LEAVE BALANCE RULES & ALPHABET CARDS (AL, EL, ML, OL, PL)
    annual_accrued = 24.0 if selected_year < today.year else (float(today.month * 2) if selected_year == today.year else 2.0)
    annual_avail = max(0.0, round(annual_accrued - booked_map["Annual Leave"], 2))

    effective_year = min(selected_year, today.year)
    years_from_base = max(0, effective_year - 2026)
    total_encash_granted = round(17.63 * (years_from_base + 1), 2)
    cursor.execute("""
        SELECT COALESCE(SUM(total_days), 0) AS used_encash
        FROM leave_requests
        WHERE user_id = %s AND leave_type = 'Encashment Leave'
          AND status IN ('Approved', 'Auto-Approved') AND YEAR(start_date) <= %s
    """, (session["user_id"], effective_year))
    used_encash_cum = float(cursor.fetchone()["used_encash"])
    encash_avail = max(0.0, round(total_encash_granted - used_encash_cum, 2))

    maternity_avail = max(0.0, round(5.0 - booked_map["Maternity Leave"], 2))
    optional_avail = max(0.0, round(5.0 - booked_map["Optional Holidays"], 2))

    encashment_alert = (selected_year == today.year) and (encash_avail >= 30.0)
    if encashment_alert and not mail_sent:
        send_encashment_email(session["user_email"], session["user_name"], encash_avail)
        cursor.execute("UPDATE users SET encashment_mail_sent = 1 WHERE id = %s", (session["user_id"],))
        conn.commit()

    def build_booked_tooltip(ltype):
        return "\n".join(booked_dates_map[ltype]) if booked_dates_map[ltype] else "No leaves booked"

    leave_cards = [
        {"name": "Annual Leave", "available": f"{annual_avail:g}", "booked": f"{booked_map['Annual Leave']:g}",
         "icon_cls": "ic-annual", "icon": "AL", "info": build_booked_tooltip("Annual Leave")},
        {"name": "Encashment Leave", "available": f"{encash_avail:g}", "booked": f"{booked_map['Encashment Leave']:g}",
         "icon_cls": "ic-encash", "icon": "EL", "info": build_booked_tooltip("Encashment Leave")},
        {"name": "Maternity Leave", "available": f"{maternity_avail:g}", "booked": f"{booked_map['Maternity Leave']:g}",
         "icon_cls": "ic-mat", "icon": "ML", "info": build_booked_tooltip("Maternity Leave")},
        {"name": "Optional Holidays", "available": f"{optional_avail:g}", "booked": f"{booked_map['Optional Holidays']:g}",
         "icon_cls": "ic-opt", "icon": "OL", "info": build_booked_tooltip("Optional Holidays")},
        {"name": "Paternity Leave", "available": "0", "booked": f"{booked_map['Paternity Leave']:g}",
         "icon_cls": "ic-pat", "icon": "PL", "info": build_booked_tooltip("Paternity Leave")}
    ]

    # G. Leave Requests Table (All Supervisors can VIEW all employees' leaves; ONLY reporting supervisor or Manager can Approve/Reject)
    if session.get("user_role") in ("Supervisor", "Manager"):
        cursor.execute("""
            SELECT l.*, u.first_name, u.last_name, u.supervisor_id,
                   CONCAT(sup.first_name, ' ', sup.last_name) AS supervisor_name
            FROM leave_requests l
            JOIN users u ON l.user_id = u.id
            LEFT JOIN users sup ON u.supervisor_id = sup.id
            WHERE YEAR(l.start_date) = %s ORDER BY l.created_at DESC
        """, (selected_year,))
    else:
        cursor.execute("""
            SELECT l.*, u.first_name, u.last_name, u.supervisor_id,
                   CONCAT(sup.first_name, ' ', sup.last_name) AS supervisor_name
            FROM leave_requests l
            JOIN users u ON l.user_id = u.id
            LEFT JOIN users sup ON u.supervisor_id = sup.id
            WHERE l.user_id = %s AND YEAR(l.start_date) = %s ORDER BY l.created_at DESC
        """, (session["user_id"], selected_year))

    leave_requests_list = []
    for r in cursor.fetchall():
        is_reporting_sup = (session.get("user_role") == "Supervisor" and r["supervisor_id"] == session["user_id"] and r["user_id"] != session["user_id"])
        is_mgr_approver = (session.get("user_role") == "Manager" and r["user_id"] != session["user_id"])
        leave_requests_list.append({
            "id": r["id"], "status": r["status"], "emp_name": f"{r['first_name']} {r['last_name']}",
            "supervisor_name": r["supervisor_name"] or "Unassigned",
            "leave_type": r["leave_type"], "pay_type": "Paid",
            "period": f"{r['start_date'].strftime('%d-%b-%Y')} - {r['end_date'].strftime('%d-%b-%Y')}",
            "days": f"{float(r['total_days']):g} Day(s)",
            "requested_on": r["created_at"].strftime("%d-%b-%Y") if r["created_at"] else "",
            "can_cancel": (r["user_id"] == session["user_id"]) and (r["start_date"] >= today) and (r["status"] in ("Pending", "Approved", "Auto-Approved")),
            "can_approve": (r["status"] == "Pending") and (is_reporting_sup or is_mgr_approver)
        })

    # H. Regularization Requests
    cursor.execute("""
        SELECT r.*, u.first_name, u.last_name
        FROM regularizations r JOIN users u ON r.user_id = u.id
        WHERE r.user_id = %s ORDER BY r.created_at DESC
    """, (session["user_id"],))
    my_regularizations = cursor.fetchall()

    blocked_reg_dates = [
        r["work_date"].strftime("%Y-%m-%d")
        for r in my_regularizations
        if r["final_status"] in ("Pending", "Approved")
    ]

    pending_regularizations = []
    if session.get("user_role") == "Supervisor":
        # Strictly ONLY employees who report directly to this Supervisor
        cursor.execute("""
            SELECT r.*, u.first_name, u.last_name
            FROM regularizations r JOIN users u ON r.user_id = u.id
            WHERE r.final_status = 'Pending'
              AND r.supervisor_status = 'Pending'
              AND u.supervisor_id = %s
              AND r.user_id != %s
            ORDER BY r.created_at ASC
        """, (session["user_id"], session["user_id"]))
        pending_regularizations = cursor.fetchall()
    elif session.get("user_role") == "Manager":
        cursor.execute("""
            SELECT r.*, u.first_name, u.last_name
            FROM regularizations r JOIN users u ON r.user_id = u.id
            WHERE r.final_status = 'Pending'
              AND r.manager_status = 'Pending'
              AND r.user_id != %s
            ORDER BY r.created_at ASC
        """, (session["user_id"],))
        pending_regularizations = cursor.fetchall()

    # All-Employees Attendance Overview & Regularization Logs (View-Only for all Supervisors & Managers)
    all_attendance_overview = []
    all_team_regularizations = []
    if session.get("user_role") in ("Supervisor", "Manager"):
        cursor.execute("""
            SELECT u.id AS emp_id, u.first_name, u.last_name, u.role, u.department, u.supervisor_id,
                   CONCAT(sup.first_name, ' ', sup.last_name) AS supervisor_name,
                   a.work_date,
                   MIN(a.check_in) AS first_in,
                   MAX(a.check_out) AS last_out,
                   COALESCE(SUM(a.duration_seconds), 0) AS total_secs,
                   SUM(CASE WHEN a.check_out IS NULL THEN 1 ELSE 0 END) AS open_cnt,
                   MAX(CASE WHEN a.check_out IS NULL THEN a.check_in ELSE NULL END) AS active_in
            FROM attendance a
            JOIN users u ON a.user_id = u.id
            LEFT JOIN users sup ON u.supervisor_id = sup.id
            GROUP BY u.id, a.work_date
            ORDER BY a.work_date DESC, first_in DESC
            LIMIT 100
        """)
        for ar in cursor.fetchall():
            tot_s = int(ar["total_secs"])
            is_open = (ar["open_cnt"] or 0) > 0 and ar["work_date"] == today and ar["active_in"]
            if is_open:
                tot_s += max(0, int((now_dt - ar["active_in"]).total_seconds()))
            all_attendance_overview.append({
                "emp_name": f"{ar['first_name']} {ar['last_name']}",
                "role": ar["role"],
                "supervisor_name": ar["supervisor_name"] or "Unassigned",
                "is_my_report": (ar["supervisor_id"] == session["user_id"]),
                "work_date": ar["work_date"].strftime("%d-%b-%Y"),
                "first_in": ar["first_in"].strftime("%I:%M %p") if ar["first_in"] else "-",
                "last_out": "Active" if is_open else (ar["last_out"].strftime("%I:%M %p") if ar["last_out"] else "-"),
                "worked_hrs": format_hm(tot_s) + " Hrs",
                "is_active": bool(is_open)
            })

        cursor.execute("""
            SELECT r.*, u.first_name, u.last_name, u.supervisor_id,
                   CONCAT(sup.first_name, ' ', sup.last_name) AS supervisor_name
            FROM regularizations r
            JOIN users u ON r.user_id = u.id
            LEFT JOIN users sup ON u.supervisor_id = sup.id
            ORDER BY r.created_at DESC
            LIMIT 100
        """)
        for tr in cursor.fetchall():
            can_act_sup = (session.get("user_role") == "Supervisor" and tr["supervisor_id"] == session["user_id"] and tr["user_id"] != session["user_id"] and tr["supervisor_status"] == "Pending" and tr["final_status"] == "Pending")
            can_act_mgr = (session.get("user_role") == "Manager" and tr["user_id"] != session["user_id"] and tr["manager_status"] == "Pending" and tr["final_status"] == "Pending")
            all_team_regularizations.append({
                "id": tr["id"],
                "emp_name": f"{tr['first_name']} {tr['last_name']}",
                "supervisor_name": tr["supervisor_name"] or "Unassigned",
                "work_date": tr["work_date"].strftime("%d-%b-%Y"),
                "check_in": str(tr["check_in"])[:5],
                "check_out": str(tr["check_out"])[:5],
                "total_hours": tr["total_hours"],
                "description": tr["description"] or "-",
                "supervisor_status": tr["supervisor_status"],
                "manager_status": tr["manager_status"],
                "final_status": tr["final_status"],
                "can_act_sup": can_act_sup,
                "can_act_mgr": can_act_mgr
            })

    # I. TEAM DEPARTMENT CARDS & DIRECTORY
    cursor.execute("""
        SELECT u.id, u.first_name, u.last_name, u.email, u.mobile, u.role, u.department, u.designation, u.dob, u.profile_photo, u.supervisor_id,
               CONCAT(sup.first_name, ' ', sup.last_name) AS supervisor_name,
               (SELECT COUNT(*) FROM attendance a WHERE a.user_id = u.id AND a.work_date = %s AND a.check_out IS NULL) AS is_in_now,
               (SELECT MAX(a.check_in) FROM attendance a WHERE a.user_id = u.id AND a.work_date = %s AND a.check_out IS NULL) AS open_checkin_dt,
               (SELECT COALESCE(SUM(a.duration_seconds), 0) FROM attendance a WHERE a.user_id = u.id AND a.work_date = %s AND a.check_out IS NOT NULL) AS today_secs,
               (SELECT COUNT(*) FROM leave_requests l WHERE l.user_id = u.id AND l.status IN ('Approved', 'Auto-Approved') AND %s BETWEEN l.start_date AND l.end_date) AS is_on_leave
        FROM users u
        LEFT JOIN users sup ON u.supervisor_id = sup.id
        ORDER BY u.first_name ASC
    """, (today, today, today, today))
    all_users_rows = cursor.fetchall()

    dept_groups = {}
    dept_tree = {}
    birthday_folks = []
    my_team = []
    all_employees = []

    for m in all_users_rows:
        is_active = m["is_in_now"] > 0
        is_leave = m["is_on_leave"] > 0
        if is_company_holiday_today:
            dept_status, dept_cls = "Company Holiday", "st-leave"
        elif is_leave:
            dept_status, dept_cls = "Leave", "st-leave"
        elif is_active:
            dept_status, dept_cls = "In", "st-in"
        else:
            dept_status, dept_cls = "Yet to check-in", "st-yet"

        desig = m["designation"] or m["role"]
        dept = m["department"] or "Product Engineering"
        emp_code = f"BT{m['id']:04d}"

        m_today_secs = int(m["today_secs"] or 0)
        if is_active and m.get("open_checkin_dt"):
            m_today_secs += max(0, int((now_dt - m["open_checkin_dt"]).total_seconds()))
        card_member = {
            "id": m["id"], "emp_code": emp_code,
            "name": f"{m['first_name']} {m['last_name']}",
            "initials": f"{m['first_name'][0]}{m['last_name'][0]}".upper(),
            "photo": m["profile_photo"] or "", "email": m["email"], "mobile": m["mobile"],
            "role": m["role"], "department": dept, "designation": desig,
            "dept_status": dept_status, "dept_cls": dept_cls,
            "is_active": is_active,
            "today_worked": format_hm(m_today_secs) + " Hrs",
            "supervisor_id": m["supervisor_id"],
            "supervisor_name": m["supervisor_name"] or "Unassigned",
            "is_my_team": (m["supervisor_id"] == session["user_id"]),
            "is_other_team": (m["supervisor_id"] is not None and m["supervisor_id"] != session["user_id"]),
            "att_status": "Company Holiday" if is_company_holiday_today else ("Active" if is_active else ("On Leave" if is_leave else "Away")),
            "att_class": "att-in" if is_active else "att-none"
        }

        dept_groups.setdefault(desig, []).append(card_member)
        dept_tree.setdefault(dept, []).append(card_member)

        if m["dob"]:
            birthday_folks.append({
                "name": card_member["name"], "initials": card_member["initials"],
                "photo": card_member["photo"], "designation": desig,
                "dob_display": m["dob"].strftime("%d-%b"),
                "is_this_month": (m["dob"].month == today.month)
            })

        if m["role"] == "Employee":
            all_employees.append(card_member)
            if card_member["is_my_team"]:
                my_team.append(card_member)

    reporting_supervisor = None
    peer_team_members = []
    if session.get("user_role") == "Employee" and u_row and u_row.get("supervisor_id"):
        for m in all_users_rows:
            if m["id"] == u_row["supervisor_id"]:
                reporting_supervisor = {
                    "name": f"{m['first_name']} {m['last_name']}",
                    "initials": f"{m['first_name'][0]}{m['last_name'][0]}".upper(),
                    "email": m["email"], "designation": m["designation"] or "Supervisor",
                    "photo": m["profile_photo"] or "", "is_active": m["is_in_now"] > 0
                }
            if m["supervisor_id"] == u_row["supervisor_id"] and m["role"] == "Employee":
                peer_team_members.append({
                    "name": f"{m['first_name']} {m['last_name']}",
                    "initials": f"{m['first_name'][0]}{m['last_name'][0]}".upper(),
                    "email": m["email"], "designation": m["designation"] or "Employee",
                    "photo": m["profile_photo"] or "",
                    "is_self": (m["id"] == session["user_id"]),
                    "is_active": m["is_in_now"] > 0,
                    "att_status": "Company Holiday" if is_company_holiday_today else ("Active" if m["is_in_now"] > 0 else ("On Leave" if m["is_on_leave"] > 0 else "Away")),
                    "att_class": "att-in" if m["is_in_now"] > 0 else "att-none"
                })

    pending_approvals = []
    if session.get("user_role") == "Supervisor":
        # Strictly ONLY pending leaves of employees directly reporting to THIS supervisor
        cursor.execute("""
            SELECT l.id, u.first_name, u.last_name, l.leave_type, l.start_date, l.end_date, l.total_days, l.reason
            FROM leave_requests l JOIN users u ON l.user_id = u.id
            WHERE l.status = 'Pending'
              AND u.supervisor_id = %s
              AND l.user_id != %s
            ORDER BY l.created_at ASC
        """, (session["user_id"], session["user_id"]))
        leave_rows_q = cursor.fetchall()
    elif session.get("user_role") == "Manager":
        cursor.execute("""
            SELECT l.id, u.first_name, u.last_name, l.leave_type, l.start_date, l.end_date, l.total_days, l.reason
            FROM leave_requests l JOIN users u ON l.user_id = u.id
            WHERE l.status = 'Pending'
              AND l.user_id != %s
            ORDER BY l.created_at ASC
        """, (session["user_id"],))
        leave_rows_q = cursor.fetchall()
    else:
        leave_rows_q = []

    for row in leave_rows_q:
        pending_approvals.append({
            "id": row["id"], "emp_name": f"{row['first_name']} {row['last_name']}",
            "leave_type": row["leave_type"],
            "dates": row["start_date"].strftime("%d-%b-%Y") if row["start_date"] == row["end_date"]
                     else f"{row['start_date'].strftime('%d-%b-%Y')} to {row['end_date'].strftime('%d-%b-%Y')}",
            "days": f"{float(row['total_days']):g} day(s)", "reason": row["reason"] or "No reason provided"
        })

    cursor.close()
    conn.close()

    return render_template(
        "dashboard.html",
        name=session["user_name"], initials=session["user_initials"], role=session["user_role"],
        email=session["user_email"], profile_photo=profile_photo, user_profile=u_row,
        selected_year=selected_year, current_year=today.year, week_offset=week_offset,
        today_iso=today.strftime("%Y-%m-%d"), month_end_iso=month_end_iso,
        is_on_leave_today=is_on_leave_today, today_off_label=today_off_label,
        prev_secs=prev_secs, active_elapsed_secs=active_elapsed_secs, is_checked_in=is_checked_in, active_checkin=active_checkin_iso,
        week_days=week_days, week_range=week_range, att_summary=att_summary,
        att_calendar_events=att_calendar_events,
        blocked_reg_dates=blocked_reg_dates,
        leave_cards=leave_cards, total_booked=f"{total_booked:g}",
        upcoming_leaves=upcoming_leaves, past_leaves=past_leaves,
        upcoming_holidays=upcoming_holidays, past_holidays=past_holidays,
        upcoming_restricted_holidays=upcoming_restricted_holidays,
        holidays_table=holidays_table, calendar_events=calendar_events,
        leave_requests_list=leave_requests_list,
        my_regularizations=my_regularizations, pending_regularizations=pending_regularizations,
        all_attendance_overview=all_attendance_overview, all_team_regularizations=all_team_regularizations,
        reporting_supervisor=reporting_supervisor, peer_team_members=peer_team_members,
        pending_approvals=pending_approvals, my_team=my_team, all_employees=all_employees,
        dept_groups=dept_groups, total_dept_members=len(all_users_rows),
        dept_tree=dept_tree, birthday_folks=birthday_folks,
        encashment_alert=encashment_alert, encash_avail=f"{encash_avail:g}"
    )

# 5B. EMPLOYEE AVAIL RESTRICTED HOLIDAY (Counts as Optional Holiday)
@app.route("/avail_restricted_holiday/<int:holiday_id>", methods=["POST"])
def avail_restricted_holiday(holiday_id):
    if "user_id" not in session:
        return redirect(url_for("signin"))
    today = today_ist()
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    cursor.execute("SELECT * FROM holidays WHERE id = %s", (holiday_id,))
    hol = cursor.fetchone()
    if not hol or hol["holiday_type"] != "Restricted Holiday":
        cursor.close()
        conn.close()
        flash("Selected holiday is not a Restricted Holiday.", "error")
        return redirect(url_for("dashboard", year=today.year) + "#leave")

    h_date = hol["holiday_date"]
    if h_date < today:
        cursor.close()
        conn.close()
        flash("Past restricted holidays cannot be availed.", "error")
        return redirect(url_for("dashboard", year=h_date.year) + "#leave")

    if h_date.weekday() >= 5:
        cursor.close()
        conn.close()
        flash("This restricted holiday falls on a weekend.", "error")
        return redirect(url_for("dashboard", year=h_date.year) + "#leave")

    # Check if already availed/applied for this date
    cursor.execute("""
        SELECT id FROM leave_requests
        WHERE user_id = %s AND status IN ('Pending', 'Approved', 'Auto-Approved')
          AND %s BETWEEN start_date AND end_date
        LIMIT 1
    """, (session["user_id"], h_date))
    if cursor.fetchone():
        cursor.close()
        conn.close()
        flash(f"You have already availed or applied leave on {h_date.strftime('%d-%b-%Y')}.", "error")
        return redirect(url_for("dashboard", year=h_date.year) + "#leave")

    # Enforce 5 Optional Holidays per year quota
    cursor.execute("""
        SELECT COALESCE(SUM(total_days), 0) AS used_opt
        FROM leave_requests
        WHERE user_id = %s AND leave_type = 'Optional Holidays'
          AND status IN ('Pending', 'Approved', 'Auto-Approved')
          AND YEAR(start_date) = %s
    """, (session["user_id"], h_date.year))
    used_opt = float(cursor.fetchone()["used_opt"])
    if used_opt + 1.0 > 5.0:
        cursor.close()
        conn.close()
        flash("Optional Holiday limit (5 per year) reached. Cancel an upcoming Optional Holiday first to pick this one.", "error")
        return redirect(url_for("dashboard", year=h_date.year) + "#leave")

    cursor.execute(
        """INSERT INTO leave_requests
           (user_id, leave_type, start_date, end_date, day_type, half_session, total_days, team_email, reason, status)
           VALUES (%s, 'Optional Holidays', %s, %s, 'Full Day', NULL, 1.0, '', %s, 'Approved')""",
        (session["user_id"], h_date, h_date, f"Restricted Holiday: {hol['holiday_name']}")
    )
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard", year=h_date.year) + "#leave")

# 5C. REGULARIZATION SUBMIT & STRICT 2-LEVEL APPROVAL
@app.route("/request_regularization", methods=["POST"])
def request_regularization():
    if "user_id" not in session:
        return redirect(url_for("signin"))

    dates = request.form.getlist("work_date[]")
    ins = request.form.getlist("check_in[]")
    outs = request.form.getlist("check_out[]")
    descs = request.form.getlist("description[]")

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    inserted = 0
    duplicate_dates = []

    for d_str, cin, cout, desc in zip(dates, ins, outs, descs):
        if not d_str or not cin or not cout:
            continue

        cursor.execute("""
            SELECT final_status FROM regularizations
            WHERE user_id = %s AND work_date = %s
              AND final_status IN ('Pending', 'Approved')
            LIMIT 1
        """, (session["user_id"], d_str))
        existing = cursor.fetchone()
        if existing:
            duplicate_dates.append(f"{d_str} ({existing['final_status']})")
            continue

        t1 = datetime.strptime(cin, "%H:%M")
        t2 = datetime.strptime(cout, "%H:%M")
        diff_secs = max(0, int((t2 - t1).total_seconds()))
        total_hours = format_hm(diff_secs)

        init_sup_status = "Approved" if session.get("user_role") in ("Supervisor", "Manager") else "Pending"
        cursor.execute(
            """INSERT INTO regularizations
               (user_id, work_date, check_in, check_out, total_hours, description, attachment_name, supervisor_status, manager_status, final_status)
               VALUES (%s, %s, %s, %s, %s, %s, NULL, %s, 'Pending', 'Pending')""",
            (session["user_id"], d_str, cin, cout, total_hours, desc.strip(), init_sup_status)
        )
        inserted += 1

    conn.commit()
    cursor.close()
    conn.close()

    if duplicate_dates:
        flash(f"Regularization already applied or approved for: {', '.join(duplicate_dates)}.", "error")
    elif inserted == 0:
        flash("Please enter Check-in and Check-out times for at least one day.", "error")

    return redirect(url_for("dashboard") + "#attendance")

@app.route("/regularization_action/<int:reg_id>/<level>/<action>", methods=["POST"])
def regularization_action(reg_id, level, action):
    user_role = session.get("user_role")
    if "user_id" not in session:
        return "Unauthorized", 401
    if level == "supervisor" and user_role != "Supervisor":
        return "Access Denied: Only Supervisors can approve/reject Supervisor level.", 403
    if level == "manager" and user_role != "Manager":
        return "Access Denied: Only Managers can approve/reject Manager level.", 403
    if action not in ("Approved", "Rejected"):
        return "Invalid action", 400

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    cursor.execute("""
        SELECT r.*, u.supervisor_id
        FROM regularizations r JOIN users u ON r.user_id = u.id
        WHERE r.id = %s
    """, (reg_id,))
    reg = cursor.fetchone()
    if not reg:
        cursor.close()
        conn.close()
        return "Regularization not found", 404

    if reg["user_id"] == session["user_id"]:
        cursor.close()
        conn.close()
        return "Access Denied: You cannot approve or reject your own regularization request.", 403

    if level == "supervisor" and reg["supervisor_id"] != session["user_id"]:
        cursor.close()
        conn.close()
        return "Access Denied: Only this employee's reporting supervisor can approve or reject this request.", 403

    col = "supervisor_status" if level == "supervisor" else "manager_status"
    cursor.execute(f"UPDATE regularizations SET {col} = %s WHERE id = %s", (action, reg_id))

    sup_st = action if level == "supervisor" else reg["supervisor_status"]
    mgr_st = action if level == "manager" else reg["manager_status"]

    if sup_st == "Rejected" or mgr_st == "Rejected":
        final_st = "Rejected"
    elif sup_st == "Approved" and mgr_st == "Approved":
        final_st = "Approved"
    else:
        final_st = "Pending"

    cursor.execute("UPDATE regularizations SET final_status = %s WHERE id = %s", (final_st, reg_id))

    if final_st == "Approved":
        dt_in = to_datetime(reg["work_date"], reg["check_in"])
        dt_out = to_datetime(reg["work_date"], reg["check_out"])
        dur_secs = max(0, int((dt_out - dt_in).total_seconds()))

        cursor.execute("DELETE FROM attendance WHERE user_id = %s AND work_date = %s", (reg["user_id"], reg["work_date"]))
        cursor.execute(
            """INSERT INTO attendance (user_id, work_date, check_in, check_out, duration_seconds)
               VALUES (%s, %s, %s, %s, %s)""",
            (reg["user_id"], reg["work_date"], dt_in, dt_out, dur_secs)
        )

    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard"))

# 5D. SUPERVISOR ASSIGN / REMOVE EMPLOYEE TO TEAM
@app.route("/assign_employee/<int:emp_id>", methods=["POST"])
def assign_employee(emp_id):
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("UPDATE users SET supervisor_id = %s WHERE id = %s AND role = 'Employee' AND supervisor_id IS NULL", (session["user_id"], emp_id))
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard") + "#team")

@app.route("/remove_employee/<int:emp_id>", methods=["POST"])
def remove_employee(emp_id):
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("UPDATE users SET supervisor_id = NULL WHERE id = %s AND supervisor_id = %s", (emp_id, session["user_id"]))
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard") + "#team")

# 5E. SUPERVISOR ADD SINGLE EMPLOYEE & BULK EMPLOYEE UPLOAD (STRICT STANDARD FORMAT)
@app.route("/download_employee_template/<fmt>")
def download_employee_template(fmt):
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    sample_row = [
        "Arun", "Kumar", "+919876543210", "arun.kumar@basileustech.com",
        "Welcome@123", "Product Engineering", "Software Engineer"
    ]
    if fmt == "csv":
        out = io.StringIO()
        w = csv.writer(out)
        w.writerow(STANDARD_EMPLOYEE_HEADERS)
        w.writerow(sample_row)
        out.seek(0)
        return Response(
            out.getvalue(),
            mimetype="text/csv",
            headers={"Content-Disposition": "attachment; filename=Basileus_Employee_Upload_Template.csv"}
        )
    elif fmt == "xlsx":
        wb = Workbook()
        ws = wb.active
        ws.title = "Employees"
        ws.append(STANDARD_EMPLOYEE_HEADERS)
        ws.append(sample_row)
        bio = io.BytesIO()
        wb.save(bio)
        bio.seek(0)
        return Response(
            bio.getvalue(),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": "attachment; filename=Basileus_Employee_Upload_Template.xlsx"}
        )
    return "Invalid format", 400

@app.route("/add_employee_manual", methods=["POST"])
def add_employee_manual():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied: Supervisors only.", 403

    first_name = request.form.get("first_name", "").strip()
    last_name = request.form.get("last_name", "").strip()
    country_code = request.form.get("country_code", "+91").strip()
    raw_mobile = request.form.get("mobile", "").strip()
    mobile = normalize_mobile(f"{country_code}{raw_mobile}" if not raw_mobile.startswith("+") else raw_mobile)
    email = request.form.get("email", "").strip().lower()
    password = request.form.get("password", "").strip()
    department = request.form.get("department", "").strip()
    designation = request.form.get("designation", "").strip()
    assign_to_me = request.form.get("assign_to_me") == "on"

    if not all([first_name, last_name, mobile, email, password, department, designation]):
        flash("All fields (First Name, Last Name, Mobile, Email, Password, Department, Designation) are required.", "error")
        return redirect(url_for("dashboard") + "#team-space")

    if not EMAIL_REGEX.match(email):
        flash("Please enter a valid Email address.", "error")
        return redirect(url_for("dashboard") + "#team-space")

    if len(password) < 6:
        flash("Password must be at least 6 characters long.", "error")
        return redirect(url_for("dashboard") + "#team-space")

    hashed_pw = generate_password_hash(password)
    sup_id = session["user_id"] if assign_to_me else None

    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute(
            """INSERT INTO users
               (first_name, last_name, mobile, email, password_hash, role, department, designation, supervisor_id)
               VALUES (%s, %s, %s, %s, %s, 'Employee', %s, %s, %s)""",
            (first_name, last_name, mobile, email, hashed_pw, department, designation, sup_id)
        )
        conn.commit()
        cursor.close()
        conn.close()
        flash(f"Employee '{first_name} {last_name}' ({email}) added successfully! They can now sign in to the portal.", "success")
    except mysql.connector.IntegrityError:
        flash("An account with this Email or Mobile number already exists.", "error")
    except Exception as e:
        flash(f"Failed to add employee: {e}", "error")

    return redirect(url_for("dashboard") + "#team-space")

@app.route("/preview_employees", methods=["POST"])
def preview_employees():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return jsonify({"error": "Supervisors only"}), 403

    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify({"error": "No file selected."}), 400

    filename = file.filename.lower()
    raw_rows = []
    header_row = []

    try:
        if filename.endswith(".csv"):
            stream = io.StringIO(file.stream.read().decode("utf-8-sig"))
            reader = csv.reader(stream)
            header_row = next(reader, None) or []
            while header_row and not str(header_row[-1]).strip():
                header_row.pop()
            expected_norm = [h.lower() for h in STANDARD_EMPLOYEE_HEADERS]
            actual_norm = [str(h or "").strip().lower() for h in header_row]
            if actual_norm != expected_norm:
                return jsonify({
                    "error": f"Invalid CSV format! Expected exact columns: {', '.join(STANDARD_EMPLOYEE_HEADERS)}. Found: {', '.join([str(h) for h in header_row]) or 'None'}."
                }), 400
            for idx, r in enumerate(reader, start=2):
                if not r or all(not str(c or "").strip() for c in r):
                    continue
                padded = list(r) + [""] * max(0, 7 - len(r))
                raw_rows.append((idx, {
                    "first_name": padded[0], "last_name": padded[1], "mobile": padded[2],
                    "email": padded[3], "password": padded[4], "department": padded[5], "designation": padded[6]
                }))
        elif filename.endswith(".xlsx"):
            wb = load_workbook(file.stream, data_only=True)
            ws = wb.active
            all_rows = list(ws.iter_rows(values_only=True))
            if not all_rows:
                return jsonify({"error": "Excel file is empty."}), 400
            header_row = [str(c or "").strip() for c in all_rows[0]]
            while header_row and not header_row[-1]:
                header_row.pop()
            expected_norm = [h.lower() for h in STANDARD_EMPLOYEE_HEADERS]
            actual_norm = [h.lower() for h in header_row]
            if actual_norm != expected_norm:
                return jsonify({
                    "error": f"Invalid Excel format! Expected exact columns: {', '.join(STANDARD_EMPLOYEE_HEADERS)}. Found: {', '.join(header_row) or 'None'}."
                }), 400
            for idx, r in enumerate(all_rows[1:], start=2):
                if not r or all(c is None or str(c).strip() == "" for c in r):
                    continue
                padded = list(r) + [""] * max(0, 7 - len(r))
                raw_rows.append((idx, {
                    "first_name": padded[0], "last_name": padded[1], "mobile": padded[2],
                    "email": padded[3], "password": padded[4], "department": padded[5], "designation": padded[6]
                }))
        else:
            return jsonify({"error": "Only .csv or .xlsx files are accepted."}), 400
    except Exception as e:
        return jsonify({"error": f"Unable to read file: {e}"}), 400

    if not raw_rows:
        return jsonify({"error": "No employee rows found in the uploaded file."}), 400

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("SELECT email, mobile FROM users")
    existing_users = cursor.fetchall()
    cursor.close()
    conn.close()

    existing_emails = {str(u["email"]).strip().lower() for u in existing_users if u.get("email")}
    existing_mobiles = {str(u["mobile"]).strip() for u in existing_users if u.get("mobile")}

    valid_employees, errors = validate_employee_records(raw_rows, existing_emails, existing_mobiles)

    if errors:
        return jsonify({
            "error": "File contains invalid or duplicate employee records. Please fix the rows below and re-upload.",
            "validation_errors": errors,
            "employees": []
        }), 400

    return jsonify({"employees": valid_employees, "count": len(valid_employees)})

@app.route("/upload_employees", methods=["POST"])
def upload_employees():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return jsonify({"error": "Supervisors only"}), 403

    payload = request.get_json() or {}
    employees = payload.get("employees", [])
    assign_to_me = bool(payload.get("assign_to_me", True))

    if not employees:
        return jsonify({"error": "No valid employee records to upload."}), 400

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("SELECT email, mobile FROM users")
    existing_users = cursor.fetchall()
    existing_emails = {str(u["email"]).strip().lower() for u in existing_users if u.get("email")}
    existing_mobiles = {str(u["mobile"]).strip() for u in existing_users if u.get("mobile")}

    raw_rows = [(idx + 2, emp) for idx, emp in enumerate(employees)]
    valid_employees, errors = validate_employee_records(raw_rows, existing_emails, existing_mobiles)

    if errors:
        cursor.close()
        conn.close()
        return jsonify({"error": "Validation failed. " + errors[0], "validation_errors": errors}), 400

    sup_id = session["user_id"] if assign_to_me else None
    inserted = 0
    try:
        for emp in valid_employees:
            hashed_pw = generate_password_hash(emp["password"])
            cursor.execute(
                """INSERT INTO users
                   (first_name, last_name, mobile, email, password_hash, role, department, designation, supervisor_id)
                   VALUES (%s, %s, %s, %s, %s, 'Employee', %s, %s, %s)""",
                (
                    emp["first_name"], emp["last_name"], emp["mobile"], emp["email"],
                    hashed_pw, emp["department"], emp["designation"], sup_id
                )
            )
            inserted += 1
        conn.commit()
    except Exception as e:
        conn.rollback()
        cursor.close()
        conn.close()
        return jsonify({"error": f"Database error while saving employees: {e}"}), 500

    cursor.close()
    conn.close()
    return jsonify({"status": "ok", "inserted": inserted})

# 6. SUPERVISOR HOLIDAY MANAGEMENT (Manual Sudden Holiday + Bulk CSV/Excel Upload + Upcoming Edit/Delete)
@app.route("/add_holiday_manual", methods=["POST"])
def add_holiday_manual():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied: Supervisors only.", 403
    today = today_ist()
    h_name = request.form.get("holiday_name", "").strip()
    h_date_str = request.form.get("holiday_date", "").strip()
    h_type = request.form.get("holiday_type", "Company Holiday").strip() or "Company Holiday"
    h_loc = request.form.get("location", "Chennai").strip() or "Chennai"

    if not h_name or not h_date_str:
        flash("Please enter both Holiday Name and Date.", "error")
        return redirect(url_for("dashboard") + "#leave")

    h_date = datetime.strptime(h_date_str, "%Y-%m-%d").date()
    if h_date < today:
        flash("Cannot add sudden holidays for past dates. Only upcoming dates are allowed.", "error")
        return redirect(url_for("dashboard", year=today.year) + "#leave")

    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT IGNORE INTO holidays (holiday_name, holiday_date, holiday_type, location) VALUES (%s, %s, %s, %s)",
        (h_name, h_date, h_type, h_loc)
    )
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard", year=h_date.year) + "#leave")

@app.route("/preview_holidays", methods=["POST"])
def preview_holidays():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return jsonify({"error": "Supervisors only"}), 403
    file = request.files.get("file")
    if not file:
        return jsonify({"error": "No file uploaded"}), 400
    rows = []
    filename = file.filename.lower()
    try:
        if filename.endswith(".csv"):
            stream = io.StringIO(file.stream.read().decode("utf-8-sig"))
            reader = csv.reader(stream)
            next(reader, None)
            for r in reader:
                if len(r) >= 2 and r[0].strip() and r[1].strip():
                    rows.append({"name": r[0].strip(), "date": r[1].strip(), "type": r[2].strip() if len(r) > 2 else "Company Holiday"})
        elif filename.endswith(".xlsx"):
            wb = load_workbook(file.stream, data_only=True)
            ws = wb.active
            for idx, r in enumerate(ws.iter_rows(values_only=True)):
                if idx == 0:
                    continue
                if r[0] and r[1]:
                    d_val = r[1].strftime("%Y-%m-%d") if hasattr(r[1], "strftime") else str(r[1]).strip()
                    rows.append({"name": str(r[0]).strip(), "date": d_val, "type": str(r[2]).strip() if len(r) > 2 and r[2] else "Company Holiday"})
        else:
            return jsonify({"error": "Please upload a .csv or .xlsx file."}), 400
    except Exception as e:
        return jsonify({"error": f"Failed to parse file: {e}"}), 400
    return jsonify({"holidays": rows})

@app.route("/upload_holidays", methods=["POST"])
def upload_holidays():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return jsonify({"error": "Supervisors only"}), 403
    holidays = request.get_json().get("holidays", [])
    if not holidays:
        return jsonify({"error": "No valid holidays found"}), 400
    conn = get_db_connection()
    cursor = conn.cursor()
    inserted = 0
    for h in holidays:
        h_name = str(h.get("name", "")).strip()
        h_date = str(h.get("date", "")).strip()
        h_type = str(h.get("type", "Company Holiday")).strip() or "Company Holiday"
        if h_name and h_date:
            try:
                cursor.execute("INSERT IGNORE INTO holidays (holiday_name, holiday_date, holiday_type, location) VALUES (%s, %s, %s, 'Chennai')", (h_name, h_date, h_type))
                inserted += 1
            except Exception:
                pass
    conn.commit()
    cursor.close()
    conn.close()
    return jsonify({"status": "ok", "inserted": inserted})

@app.route("/edit_holiday/<int:holiday_id>", methods=["POST"])
def edit_holiday(holiday_id):
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    today = today_ist()
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("SELECT holiday_date FROM holidays WHERE id = %s", (holiday_id,))
    existing = cursor.fetchone()
    if not existing or existing["holiday_date"] < today:
        cursor.close()
        conn.close()
        flash("Past holidays cannot be edited.", "error")
        return redirect(url_for("dashboard", year=request.form.get("selected_year", today.year)) + "#leave")

    new_date = datetime.strptime(request.form.get("holiday_date").strip(), "%Y-%m-%d").date()
    if new_date < today:
        cursor.close()
        conn.close()
        flash("Holiday date cannot be moved to a past date.", "error")
        return redirect(url_for("dashboard", year=request.form.get("selected_year", today.year)) + "#leave")

    cursor.execute(
        "UPDATE holidays SET holiday_name = %s, holiday_date = %s, holiday_type = %s WHERE id = %s",
        (request.form.get("holiday_name").strip(), new_date, request.form.get("holiday_type", "Company Holiday").strip(), holiday_id)
    )
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard", year=request.form.get("selected_year", today.year)) + "#leave")

@app.route("/delete_holiday/<int:holiday_id>", methods=["POST"])
def delete_holiday(holiday_id):
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    today = today_ist()
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("SELECT holiday_date FROM holidays WHERE id = %s", (holiday_id,))
    existing = cursor.fetchone()
    if not existing or existing["holiday_date"] < today:
        cursor.close()
        conn.close()
        flash("Past holidays cannot be deleted.", "error")
        return redirect(url_for("dashboard", year=request.form.get("selected_year", today.year)) + "#leave")

    cursor.execute("DELETE FROM holidays WHERE id = %s AND holiday_date >= %s", (holiday_id, today))
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard", year=request.form.get("selected_year", today.year)) + "#leave")

# 7. CALENDAR SYNC (.ics)
@app.route("/calendar_sync")
def calendar_sync():
    if "user_id" not in session:
        return redirect(url_for("signin"))
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    # Only fixed Company Holidays apply org-wide; Restricted Holidays sync only if availed by this user
    cursor.execute("SELECT holiday_name, holiday_date FROM holidays WHERE holiday_type = 'Company Holiday'")
    holidays = cursor.fetchall()
    cursor.execute("SELECT leave_type, start_date, end_date, status FROM leave_requests WHERE user_id = %s AND status != 'Cancelled'", (session["user_id"],))
    leaves = cursor.fetchall()
    cursor.close()
    conn.close()
    ics = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Basileus Technologies//Workforce Portal//EN"]
    for h in holidays:
        dt = h["holiday_date"].strftime("%Y%m%d")
        ics += ["BEGIN:VEVENT", f"DTSTART;VALUE=DATE:{dt}", f"SUMMARY:Company Holiday - {h['holiday_name']}", "END:VEVENT"]
    for lv in leaves:
        dt_s = lv["start_date"].strftime("%Y%m%d")
        dt_e = (lv["end_date"] + timedelta(days=1)).strftime("%Y%m%d")
        ics += ["BEGIN:VEVENT", f"DTSTART;VALUE=DATE:{dt_s}", f"DTEND;VALUE=DATE:{dt_e}", f"SUMMARY:{lv['leave_type']} ({lv['status']})", "END:VEVENT"]
    ics.append("END:VCALENDAR")
    return Response("\r\n".join(ics), mimetype="text/calendar", headers={"Content-Disposition": "attachment; filename=Basileus_Calendar_Sync.ics"})

# 8. CHECK-IN & CHECK-OUT (Per-Employee Server-Calculated Elapsed Seconds)
@app.route("/checkin", methods=["POST"])
def checkin():
    if "user_id" not in session:
        return jsonify({"error": "Unauthorized"}), 401
    now = now_ist()
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute(
        "SELECT COALESCE(SUM(duration_seconds), 0) AS prev_secs FROM attendance WHERE user_id = %s AND work_date = %s AND check_out IS NOT NULL",
        (session["user_id"], now.date())
    )
    prev_secs = int(cursor.fetchone()["prev_secs"])

    cursor.execute(
        "SELECT id, check_in FROM attendance WHERE user_id = %s AND work_date = %s AND check_out IS NULL ORDER BY id DESC LIMIT 1",
        (session["user_id"], now.date())
    )
    existing = cursor.fetchone()
    if existing:
        elapsed_secs = max(0, int((now - existing["check_in"]).total_seconds()))
        cursor.close()
        conn.close()
        return jsonify({"status": "checked_in", "check_in": iso_ist(existing["check_in"]), "base_secs": prev_secs, "elapsed_secs": elapsed_secs})

    cursor.execute(
        "INSERT INTO attendance (user_id, work_date, check_in, duration_seconds) VALUES (%s, %s, %s, 0)",
        (session["user_id"], now.date(), now)
    )
    conn.commit()
    cursor.close()
    conn.close()
    return jsonify({"status": "checked_in", "check_in": iso_ist(now), "base_secs": prev_secs, "elapsed_secs": 0})

@app.route("/checkout", methods=["POST"])
def checkout():
    if "user_id" not in session:
        return jsonify({"error": "Unauthorized"}), 401
    now = now_ist()
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute(
        "SELECT id, check_in FROM attendance WHERE user_id = %s AND work_date = %s AND check_out IS NULL ORDER BY id DESC LIMIT 1",
        (session["user_id"], now.date())
    )
    record = cursor.fetchone()
    if not record:
        cursor.execute(
            "SELECT COALESCE(SUM(duration_seconds), 0) AS total_today FROM attendance WHERE user_id = %s AND work_date = %s AND check_out IS NOT NULL",
            (session["user_id"], now.date())
        )
        total_today = int(cursor.fetchone()["total_today"])
        cursor.close()
        conn.close()
        return jsonify({"status": "checked_out", "total_today_secs": total_today})

    elapsed_secs = max(0, int((now - record["check_in"]).total_seconds()))
    cursor.execute("UPDATE attendance SET check_out = %s, duration_seconds = %s WHERE id = %s", (now, elapsed_secs, record["id"]))
    conn.commit()
    cursor.execute(
        "SELECT COALESCE(SUM(duration_seconds), 0) AS total_today FROM attendance WHERE user_id = %s AND work_date = %s AND check_out IS NOT NULL",
        (session["user_id"], now.date())
    )
    total_today = int(cursor.fetchone()["total_today"])
    cursor.close()
    conn.close()
    return jsonify({"status": "checked_out", "total_today_secs": total_today})

# 9. APPLY LEAVE (Supports Optional Holidays from Restricted Holidays) & CANCEL UPCOMING LEAVE
@app.route("/apply_leave", methods=["POST"])
def apply_leave():
    if "user_id" not in session:
        return redirect(url_for("signin"))
    today = today_ist()
    last_day = date(today.year, today.month, calendar.monthrange(today.year, today.month)[1])

    leave_type = request.form.get("leave_type")
    s_date = datetime.strptime(request.form.get("start_date"), "%Y-%m-%d").date()
    e_date = datetime.strptime(request.form.get("end_date"), "%Y-%m-%d").date()

    if s_date < today or e_date < today:
        flash("Cannot apply leave for past dates.", "error")
        return redirect(url_for("dashboard", year=today.year) + "#leave")

    if leave_type != "Optional Holidays" and (s_date > last_day or e_date > last_day):
        flash(f"Leave can only be applied within the current month (up to {last_day.strftime('%d-%b-%Y')}).", "error")
        return redirect(url_for("dashboard", year=today.year) + "#leave")

    if e_date < s_date:
        flash("End date cannot be earlier than Start date.", "error")
        return redirect(url_for("dashboard", year=s_date.year) + "#leave")

    working_days = 0
    cur_d = s_date
    while cur_d <= e_date:
        if cur_d.weekday() < 5:
            working_days += 1
        cur_d += timedelta(days=1)

    if working_days == 0:
        flash("Leave cannot be applied on weekends (Saturday/Sunday).", "error")
        return redirect(url_for("dashboard", year=s_date.year) + "#leave")

    day_type = request.form.get("day_type", "Full Day")
    half_session = request.form.get("half_session") if (working_days == 1 and day_type == "Half Day") else None
    total_days = 0.5 if (working_days == 1 and day_type == "Half Day") else float(working_days)

    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)

    # If applying Optional Holidays, ensure the date is a valid Restricted Holiday and within the 5/year quota
    reason_txt = request.form.get("reason", "").strip()
    status_val = "Pending"
    if leave_type == "Optional Holidays":
        if s_date != e_date:
            cursor.close()
            conn.close()
            flash("Optional Holidays must be availed one Restricted Holiday at a time.", "error")
            return redirect(url_for("dashboard", year=s_date.year) + "#leave")

        cursor.execute(
            "SELECT holiday_name FROM holidays WHERE holiday_date = %s AND holiday_type = 'Restricted Holiday'",
            (s_date,)
        )
        rh = cursor.fetchone()
        if not rh:
            cursor.close()
            conn.close()
            flash("Optional Holidays can only be applied on listed Restricted Holiday dates.", "error")
            return redirect(url_for("dashboard", year=s_date.year) + "#leave")

        cursor.execute("""
            SELECT COALESCE(SUM(total_days), 0) AS used_opt
            FROM leave_requests
            WHERE user_id = %s AND leave_type = 'Optional Holidays'
              AND status IN ('Pending', 'Approved', 'Auto-Approved') AND YEAR(start_date) = %s
        """, (session["user_id"], s_date.year))
        used_opt = float(cursor.fetchone()["used_opt"])
        if used_opt + total_days > 5.0:
            cursor.close()
            conn.close()
            flash("Optional Holiday limit (5 per year) exceeded.", "error")
            return redirect(url_for("dashboard", year=s_date.year) + "#leave")

        if not reason_txt:
            reason_txt = f"Restricted Holiday: {rh['holiday_name']}"
        status_val = "Approved"

    cursor.execute(
        """INSERT INTO leave_requests
           (user_id, leave_type, start_date, end_date, day_type, half_session, total_days, team_email, reason, status)
           VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)""",
        (session["user_id"], leave_type, s_date, e_date, day_type, half_session, total_days,
         request.form.get("team_email", "").strip(), reason_txt, status_val)
    )
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard", year=s_date.year) + "#leave")

@app.route("/cancel_leave/<int:leave_id>", methods=["POST"])
def cancel_leave(leave_id):
    if "user_id" not in session:
        return redirect(url_for("signin"))
    today = today_ist()
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute(
        "SELECT start_date FROM leave_requests WHERE id = %s AND user_id = %s",
        (leave_id, session["user_id"])
    )
    lv = cursor.fetchone()
    if not lv or lv["start_date"] < today:
        cursor.close()
        conn.close()
        flash("Past leaves cannot be cancelled. Please submit a Regularization request instead.", "error")
        return redirect(url_for("dashboard", year=request.form.get("selected_year", today.year)) + "#leave")

    cursor.execute(
        "UPDATE leave_requests SET status = 'Cancelled' WHERE id = %s AND user_id = %s AND start_date >= %s AND status IN ('Pending', 'Approved', 'Auto-Approved')",
        (leave_id, session["user_id"], today)
    )
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard", year=request.form.get("selected_year", today.year)) + "#leave")

@app.route("/leave_action/<int:leave_id>/<action>", methods=["POST"])
def leave_action(leave_id, action):
    user_role = session.get("user_role")
    if "user_id" not in session or user_role not in ("Supervisor", "Manager"):
        return "Access Denied", 403
    if action not in ("Approved", "Rejected"):
        return "Invalid action", 400
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("""
        SELECT l.id, l.user_id, l.status, u.supervisor_id
        FROM leave_requests l JOIN users u ON l.user_id = u.id
        WHERE l.id = %s
    """, (leave_id,))
    lv = cursor.fetchone()
    if not lv:
        cursor.close()
        conn.close()
        return "Leave request not found", 404
    if lv["user_id"] == session["user_id"]:
        cursor.close()
        conn.close()
        return "Access Denied: You cannot approve or reject your own leave request.", 403
    if user_role == "Supervisor" and lv["supervisor_id"] != session["user_id"]:
        cursor.close()
        conn.close()
        return "Access Denied: Only this employee's reporting supervisor can approve or reject this leave request.", 403

    cursor.execute("UPDATE leave_requests SET status = %s WHERE id = %s AND status = 'Pending'", (action, leave_id))
    conn.commit()
    cursor.close()
    conn.close()
    return redirect(url_for("dashboard"))

# 10. EXPORTS (Attendance & Leave - CSV & Excel for Supervisors)
def fetch_attendance_report():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("""
        SELECT u.first_name, u.last_name, u.email, u.role, a.work_date,
               MIN(a.check_in) AS first_in, MAX(a.check_out) AS last_out,
               COALESCE(SUM(a.duration_seconds), 0) AS total_secs
        FROM attendance a JOIN users u ON a.user_id = u.id
        GROUP BY u.id, a.work_date ORDER BY a.work_date DESC, first_in DESC
    """)
    rows = cursor.fetchall()
    cursor.close()
    conn.close()
    return rows

@app.route("/export_csv")
def export_csv():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    rows = fetch_attendance_report()
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(["Employee Name", "Email", "Role", "Date", "First Check-In", "Last Check-Out", "Total Worked"])
    for r in rows:
        w.writerow([f"{r['first_name']} {r['last_name']}", r["email"], r["role"], str(r["work_date"]),
                    r["first_in"].strftime("%Y-%m-%d %I:%M:%S %p") if r["first_in"] else "",
                    r["last_out"].strftime("%Y-%m-%d %I:%M:%S %p") if r["last_out"] else "Active",
                    format_hms(r["total_secs"])])
    out.seek(0)
    return Response(out.getvalue(), mimetype="text/csv", headers={"Content-Disposition": f"attachment; filename=Basileus_Attendance_{today_ist()}.csv"})

@app.route("/export_excel")
def export_excel():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    rows = fetch_attendance_report()
    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance"
    ws.append(["Employee Name", "Email", "Role", "Date", "First Check-In", "Last Check-Out", "Total Worked"])
    for r in rows:
        ws.append([f"{r['first_name']} {r['last_name']}", r["email"], r["role"], str(r["work_date"]),
                   r["first_in"].strftime("%Y-%m-%d %I:%M:%S %p") if r["first_in"] else "",
                   r["last_out"].strftime("%Y-%m-%d %I:%M:%S %p") if r["last_out"] else "Active",
                   format_hms(r["total_secs"])])
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return Response(bio.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename=Basileus_Attendance_{today_ist()}.xlsx"})

def fetch_leave_report():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("""
        SELECT u.first_name, u.last_name, u.email, u.role, l.leave_type, l.start_date,
               l.end_date, l.day_type, l.half_session, l.total_days, l.reason, l.status, l.created_at
        FROM leave_requests l JOIN users u ON l.user_id = u.id ORDER BY l.created_at DESC
    """)
    rows = cursor.fetchall()
    cursor.close()
    conn.close()
    return rows

@app.route("/export_leave_csv")
def export_leave_csv():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    rows = fetch_leave_report()
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(["Employee Name", "Email", "Role", "Leave Type", "Start Date", "End Date", "Day Type", "Session", "Total Days", "Reason", "Status", "Applied On"])
    for r in rows:
        w.writerow([f"{r['first_name']} {r['last_name']}", r["email"], r["role"], r["leave_type"], str(r["start_date"]),
                    str(r["end_date"]), r["day_type"], r["half_session"] or "-", float(r["total_days"]),
                    r["reason"] or "-", r["status"], r["created_at"].strftime("%Y-%m-%d %I:%M %p") if r["created_at"] else ""])
    out.seek(0)
    return Response(out.getvalue(), mimetype="text/csv", headers={"Content-Disposition": f"attachment; filename=Basileus_Leave_Report_{today_ist()}.csv"})

@app.route("/export_leave_excel")
def export_leave_excel():
    if "user_id" not in session or session.get("user_role") != "Supervisor":
        return "Access Denied", 403
    rows = fetch_leave_report()
    wb = Workbook()
    ws = wb.active
    ws.title = "Leave Report"
    ws.append(["Employee Name", "Email", "Role", "Leave Type", "Start Date", "End Date", "Day Type", "Session", "Total Days", "Reason", "Status", "Applied On"])
    for r in rows:
        ws.append([f"{r['first_name']} {r['last_name']}", r["email"], r["role"], r["leave_type"], str(r["start_date"]),
                   str(r["end_date"]), r["day_type"], r["half_session"] or "-", float(r["total_days"]),
                   r["reason"] or "-", r["status"], r["created_at"].strftime("%Y-%m-%d %I:%M %p") if r["created_at"] else ""])
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return Response(bio.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename=Basileus_Leave_Report_{today_ist()}.xlsx"})

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("signin"))

if __name__ == "__main__":
    port = int(os.getenv("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=not IS_PRODUCTION)
