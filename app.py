
import os, sqlite3, ipaddress, secrets, string, shutil, zipfile, tempfile
from datetime import datetime, date, time, timedelta
from zoneinfo import ZoneInfo
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file, abort, jsonify
from io import BytesIO
from urllib.parse import quote
import calendar, re, json, threading, math
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

try:
    import bikram_sambat_date as bs_calendar
except ImportError:
    bs_calendar = None

ROOT=os.path.dirname(os.path.abspath(__file__))
DB=os.path.join(ROOT,"nica.db")
app=Flask(__name__)
secret_file=os.path.join(ROOT,".nica_secret_key")
if os.environ.get("SECRET_KEY"):
    app.secret_key=os.environ["SECRET_KEY"]
else:
    if not os.path.exists(secret_file):
        with open(secret_file,"w",encoding="utf-8") as sf: sf.write(secrets.token_hex(32))
    with open(secret_file,"r",encoding="utf-8") as sf: app.secret_key=sf.read().strip()
app.config["MAX_CONTENT_LENGTH"]=128*1024*1024
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
# Persistent Flask session cookie for devices where Remember Me is selected.
app.config["SESSION_COOKIE_NAME"] = "nica_session"
app.config["SESSION_COOKIE_PATH"] = "/"
app.config["SESSION_COOKIE_SECURE"] = False  # NICA may be accessed over local HTTP.
app.config["SESSION_REFRESH_EACH_REQUEST"] = True
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(days=30)
TZ=ZoneInfo("Asia/Kathmandu")

# Installable mobile web app endpoints. The PWA shares this server and database.
@app.route("/manifest.webmanifest")
def pwa_manifest():
    return send_file(os.path.join(ROOT, "static", "manifest.webmanifest"), mimetype="application/manifest+json", max_age=0)

@app.route("/service-worker.js")
def pwa_service_worker():
    response = send_file(os.path.join(ROOT, "static", "sw.js"), mimetype="application/javascript", max_age=0)
    response.headers["Service-Worker-Allowed"] = "/"
    response.headers["Cache-Control"] = "no-cache"
    return response

@app.template_filter("from_json")
def template_from_json(value):
    try:
        parsed = json.loads(value or "[]")
        return parsed if isinstance(parsed, list) else []
    except (TypeError, ValueError):
        return []

def db():
    c=sqlite3.connect(DB); c.row_factory=sqlite3.Row; return c

def init():
    c=db()
    c.executescript("""
    CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS staff_users (id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL UNIQUE COLLATE NOCASE, display_name TEXT NOT NULL, password_hash TEXT NOT NULL, permissions TEXT NOT NULL DEFAULT '[]', active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL, updated_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS courses (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE NOT NULL);
    CREATE TABLE IF NOT EXISTS batches (id INTEGER PRIMARY KEY AUTOINCREMENT, course_id INTEGER NOT NULL, name TEXT NOT NULL, UNIQUE(course_id,name));
    CREATE TABLE IF NOT EXISTS students (id INTEGER PRIMARY KEY AUTOINCREMENT, student_code TEXT UNIQUE NOT NULL, name TEXT NOT NULL, pin_hash TEXT NOT NULL, course_id INTEGER, batch_id INTEGER, active INTEGER DEFAULT 1);
    CREATE TABLE IF NOT EXISTS attendance (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL, day TEXT NOT NULL, status TEXT NOT NULL, marked_at TEXT, UNIQUE(student_id,day));
    CREATE TABLE IF NOT EXISTS holidays (day TEXT PRIMARY KEY, title TEXT);
    CREATE TABLE IF NOT EXISTS attendance_changes (id INTEGER PRIMARY KEY AUTOINCREMENT, attendance_id INTEGER, student_id INTEGER, old_day TEXT, new_day TEXT, old_status TEXT, new_status TEXT, changed_at TEXT, changed_by TEXT);
    CREATE TABLE IF NOT EXISTS student_documents (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL, filename TEXT NOT NULL, stored_name TEXT NOT NULL, category TEXT, uploaded_at TEXT);
    CREATE TABLE IF NOT EXISTS student_results (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL, title TEXT NOT NULL, result TEXT, exam_date TEXT, remarks TEXT);
    CREATE TABLE IF NOT EXISTS fee_bills (id INTEGER PRIMARY KEY AUTOINCREMENT, bill_no TEXT UNIQUE NOT NULL, student_id INTEGER NOT NULL, bill_date TEXT NOT NULL, previous_due REAL NOT NULL DEFAULT 0, subtotal REAL NOT NULL DEFAULT 0, paid REAL NOT NULL DEFAULT 0, notes TEXT, created_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS fee_bill_items (id INTEGER PRIMARY KEY AUTOINCREMENT, bill_id INTEGER NOT NULL, description TEXT NOT NULL, amount REAL NOT NULL);
    CREATE TABLE IF NOT EXISTS notices (id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL, body TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS student_fee_plans (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER UNIQUE NOT NULL, total_fee REAL NOT NULL DEFAULT 0, installment1 REAL NOT NULL DEFAULT 0, installment2 REAL NOT NULL DEFAULT 0, installment3 REAL NOT NULL DEFAULT 0, updated_at TEXT NOT NULL, course_id INTEGER, batch_id INTEGER);
    CREATE TABLE IF NOT EXISTS course_fee_rates (course_id INTEGER PRIMARY KEY, standard_fee REAL NOT NULL DEFAULT 0, updated_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS fee_payments (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL, bill_id INTEGER, installment_no INTEGER NOT NULL DEFAULT 0, amount REAL NOT NULL, payment_date TEXT NOT NULL, receipt_no TEXT, note TEXT, created_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS student_concerns (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL, category TEXT NOT NULL, subject TEXT NOT NULL, message TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'Open', admin_note TEXT NOT NULL DEFAULT '', submitted_at TEXT NOT NULL, updated_at TEXT);
    CREATE TABLE IF NOT EXISTS counselling_enquiries (
      id INTEGER PRIMARY KEY AUTOINCREMENT, full_name TEXT NOT NULL, phone TEXT NOT NULL DEFAULT '',
      email TEXT NOT NULL DEFAULT '', address TEXT NOT NULL DEFAULT '', education TEXT NOT NULL DEFAULT '',
      course_interest TEXT NOT NULL DEFAULT '', source TEXT NOT NULL DEFAULT '',
      status TEXT NOT NULL DEFAULT 'New', next_followup TEXT, assigned_to TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL, updated_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS counselling_activities (
      id INTEGER PRIMARY KEY AUTOINCREMENT, enquiry_id INTEGER NOT NULL,
      activity_type TEXT NOT NULL, details TEXT NOT NULL, created_at TEXT NOT NULL,
      FOREIGN KEY(enquiry_id) REFERENCES counselling_enquiries(id)
    );
    CREATE INDEX IF NOT EXISTS idx_counselling_status ON counselling_enquiries(status, next_followup);
    CREATE INDEX IF NOT EXISTS idx_counselling_phone ON counselling_enquiries(phone);
    CREATE TABLE IF NOT EXISTS chat_messages (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        student_id INTEGER NOT NULL,
        sender_type TEXT NOT NULL CHECK(sender_type IN ('student','staff')),
        sender_id INTEGER,
        message TEXT NOT NULL,
        created_at TEXT NOT NULL,
        read_at TEXT
    );
    CREATE INDEX IF NOT EXISTS idx_chat_student_id ON chat_messages(student_id,id);
    CREATE INDEX IF NOT EXISTS idx_chat_unread ON chat_messages(sender_type,read_at);
    CREATE INDEX IF NOT EXISTS idx_student_concerns_student ON student_concerns(student_id, id DESC);
    CREATE INDEX IF NOT EXISTS idx_student_concerns_status ON student_concerns(status, id DESC);
    CREATE TABLE IF NOT EXISTS cashbook_days (day TEXT PRIMARY KEY, opening_cash REAL NOT NULL DEFAULT 0, opening_bank REAL NOT NULL DEFAULT 0, denominations_json TEXT NOT NULL DEFAULT '{}', pramila_balance REAL NOT NULL DEFAULT 0, anil_balance REAL NOT NULL DEFAULT 0, esewa_balance REAL NOT NULL DEFAULT 0, note TEXT NOT NULL DEFAULT '');
    CREATE TABLE IF NOT EXISTS cashbook_entries (id INTEGER PRIMARY KEY AUTOINCREMENT, day TEXT NOT NULL, entry_type TEXT NOT NULL CHECK(entry_type IN ('IN','OUT')), particulars TEXT NOT NULL, payment_mode TEXT NOT NULL CHECK(payment_mode IN ('CASH','BANK')), amount REAL NOT NULL CHECK(amount >= 0), created_at TEXT NOT NULL);
    CREATE INDEX IF NOT EXISTS idx_cashbook_entries_day ON cashbook_entries(day,id);
    CREATE TABLE IF NOT EXISTS stock_items (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE, unit TEXT NOT NULL DEFAULT 'piece', opening_stock REAL NOT NULL DEFAULT 0, reorder_level REAL NOT NULL DEFAULT 0, price REAL NOT NULL DEFAULT 0, active INTEGER NOT NULL DEFAULT 1);
    CREATE TABLE IF NOT EXISTS stock_movements (id INTEGER PRIMARY KEY AUTOINCREMENT, item_id INTEGER NOT NULL, day TEXT NOT NULL, movement_type TEXT NOT NULL CHECK(movement_type IN ('IN','OUT')), quantity REAL NOT NULL CHECK(quantity > 0), price REAL NOT NULL DEFAULT 0, note TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL, FOREIGN KEY(item_id) REFERENCES stock_items(id));
    CREATE INDEX IF NOT EXISTS idx_stock_movements_item_day ON stock_movements(item_id,day,id);
    CREATE TABLE IF NOT EXISTS equipment_items (id INTEGER PRIMARY KEY AUTOINCREMENT, asset_code TEXT UNIQUE, item_name TEXT NOT NULL, category TEXT NOT NULL DEFAULT 'Other', brand_model TEXT NOT NULL DEFAULT '', serial_no TEXT NOT NULL DEFAULT '', quantity INTEGER NOT NULL DEFAULT 1, item_condition TEXT NOT NULL DEFAULT 'Good', location TEXT NOT NULL DEFAULT '', purchase_date TEXT, purchase_cost REAL NOT NULL DEFAULT 0, assigned_to TEXT NOT NULL DEFAULT '', notes TEXT NOT NULL DEFAULT '', photo TEXT NOT NULL DEFAULT '', active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL, updated_at TEXT NOT NULL);
    CREATE INDEX IF NOT EXISTS idx_equipment_items_active ON equipment_items(active,item_name);
    CREATE TABLE IF NOT EXISTS admin_activity (id INTEGER PRIMARY KEY AUTOINCREMENT, actor TEXT NOT NULL, action TEXT NOT NULL, endpoint TEXT, details TEXT, created_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS admin_notes (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER, title TEXT NOT NULL, body TEXT NOT NULL, created_at TEXT NOT NULL, updated_at TEXT);
    CREATE TABLE IF NOT EXISTS certificates (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL, certificate_no TEXT, title TEXT NOT NULL, issue_date TEXT, remarks TEXT DEFAULT '', created_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS important_dates (id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL, event_date TEXT NOT NULL, category TEXT DEFAULT 'General', details TEXT DEFAULT '', created_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS admin_notifications (id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL, body TEXT NOT NULL, level TEXT DEFAULT 'info', read_at TEXT, created_at TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS assignment_units (id INTEGER PRIMARY KEY AUTOINCREMENT, unit_order INTEGER NOT NULL UNIQUE, unit_title TEXT NOT NULL UNIQUE);
    CREATE TABLE IF NOT EXISTS student_assignment_status (id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL, unit_id INTEGER NOT NULL, completed INTEGER NOT NULL DEFAULT 0, reattempt INTEGER NOT NULL DEFAULT 0, completed_at TEXT, updated_at TEXT NOT NULL, UNIQUE(student_id,unit_id), FOREIGN KEY(student_id) REFERENCES students(id), FOREIGN KEY(unit_id) REFERENCES assignment_units(id));
    CREATE TABLE IF NOT EXISTS recipes (id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL, category TEXT NOT NULL DEFAULT 'General', description TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL, updated_at TEXT);
    CREATE TABLE IF NOT EXISTS recipe_files (id INTEGER PRIMARY KEY AUTOINCREMENT, recipe_id INTEGER NOT NULL, filename TEXT NOT NULL, stored_name TEXT NOT NULL, file_type TEXT NOT NULL, uploaded_at TEXT NOT NULL, FOREIGN KEY(recipe_id) REFERENCES recipes(id));
    """)
    # Safe, additive migrations preserve existing student and attendance data.
    cashbook_columns={r[1] for r in c.execute("PRAGMA table_info(cashbook_days)")}
    if "opening_balance_type" not in cashbook_columns:
        c.execute("ALTER TABLE cashbook_days ADD COLUMN opening_balance_type TEXT NOT NULL DEFAULT 'CASH'")
    if "personal_cash" not in cashbook_columns:
        c.execute("ALTER TABLE cashbook_days ADD COLUMN personal_cash REAL NOT NULL DEFAULT 0")
    bill_columns={r[1] for r in c.execute("PRAGMA table_info(fee_bills)")}
    if "notice" not in bill_columns: c.execute("ALTER TABLE fee_bills ADD COLUMN notice TEXT DEFAULT ''")
    if "payment_logged" not in bill_columns: c.execute("ALTER TABLE fee_bills ADD COLUMN payment_logged INTEGER NOT NULL DEFAULT 0")
    # Import amounts already received on older bills once, preserving the original bill records.
    old_paid=c.execute("SELECT id,student_id,paid,bill_date,bill_no FROM fee_bills WHERE paid>0 AND payment_logged=0").fetchall()
    for old in old_paid:
        c.execute("INSERT INTO fee_payments(student_id,bill_id,installment_no,amount,payment_date,receipt_no,note,created_at) VALUES (?,?,?,?,?,?,?,?)",(old["student_id"],old["id"],0,old["paid"],old["bill_date"],old["bill_no"],"Imported from existing bill",datetime.now(TZ).isoformat()))
        c.execute("UPDATE fee_bills SET payment_logged=1 WHERE id=?",(old["id"],))
    plan_columns={r[1] for r in c.execute("PRAGMA table_info(student_fee_plans)")}
    if "course_id" not in plan_columns: c.execute("ALTER TABLE student_fee_plans ADD COLUMN course_id INTEGER")
    if "batch_id" not in plan_columns: c.execute("ALTER TABLE student_fee_plans ADD COLUMN batch_id INTEGER")
    stock_item_columns={r[1] for r in c.execute("PRAGMA table_info(stock_items)")}
    if "opening_stock" not in stock_item_columns: c.execute("ALTER TABLE stock_items ADD COLUMN opening_stock REAL NOT NULL DEFAULT 0")
    batch_columns={r[1] for r in c.execute("PRAGMA table_info(batches)")}
    if "start_date" not in batch_columns: c.execute("ALTER TABLE batches ADD COLUMN start_date TEXT")
    if "end_date" not in batch_columns: c.execute("ALTER TABLE batches ADD COLUMN end_date TEXT")
    existing={r[1] for r in c.execute("PRAGMA table_info(students)")}
    for col, typ in [("photo","TEXT"),("dob","TEXT"),("phone","TEXT"),("email","TEXT"),("address","TEXT"),("guardian_name","TEXT"),("guardian_phone","TEXT"),("emergency_phone","TEXT"),("admission_date","TEXT"),("internship_details","TEXT"),("student_status","TEXT DEFAULT 'Active'")]:
        if col not in existing: c.execute(f"ALTER TABLE students ADD COLUMN {col} {typ}")
    for col, typ in [("first_name","TEXT"),("middle_name","TEXT"),("last_name","TEXT"),("gender","TEXT"),("country_of_birth","TEXT"),("home_number","TEXT"),("mobile_number","TEXT"),("work_number","TEXT")]:
        if col not in existing: c.execute(f"ALTER TABLE students ADD COLUMN {col} {typ}")
    assignment_units = [
        "Language, Literacy, Numeracy and Digital skills Certificate III Level",
        "SITXFSA005 - Use Hygienic Practices for Food Safety",
        "SITXFSA006 - Participate in Safe Food Handling Practice",
        "SITHCCC027 - Prepare Dish Using Basic Method of Cookery",
        "SITHKOP009 - Clean Kitchen Premises And Equipment",
        "SITHCCC23 - Use Food Preparation Equipment",
        "SITHCCC028 - Prepare Appetisers And Salads",
        "SITHCCC029 - Prepare Stocks, Sauce And Soup",
        "SITHCCC020 - Prepare Vegetable, Fruit, Eggs And Farinaceous Dishes",
        "SITHCCC035 - Prepare Poultry Dishes",
        "SITHCCC036 - Prepare Meat Dishes",
        "SITHCCC037 - Prepare Seafood Dishes",
        "SITHCCC042 - Prepare Food to Meet Special Dietary Requirements",
        "SITHCCC041 - Produce Cakes, Pastries And Breads",
        "SITHCCC043 - Work Effectively as a Cook",
        "SITHPAT016 - Produce Desserts",
        "SITXINV007 - Purchase Goods",
        "SITXINV006 - Receive, Store And Maintain Stock",
        "SITXHRM007 - Coach Others In Job Skill",
        "SITXWHS005 - Participate In Safe Work Practices",
        "SITHKOP010 - Plan And Cost Recipes",
        "SITHCCC025 - Prepare And Present Sandwiches",
        "SITHCCC038 - Produce And Serve Food For Buffets",
        "SITHCCC040 - Prepare And Serve Cheese",
        "SITXCOM007 - Show Social And Cultural Sensitivity"
    ]
    for pos, unit_title in enumerate(assignment_units, 1):
        c.execute("INSERT OR IGNORE INTO assignment_units(unit_order,unit_title) VALUES (?,?)", (pos, unit_title))
    defaults={"admin_hash":generate_password_hash("ChangeThisAdminPassword123!"),"network_enabled":"1","allowed_networks":"","attendance_open":"06:30","present_before":"07:30","late_until":"08:00","attendance_close":"08:00","messenger_manual_photos_enabled":"1"}
    for k,v in defaults.items(): c.execute("INSERT OR IGNORE INTO settings VALUES (?,?)",(k,v))
    # Update only the old built-in default; preserve any custom administrator setting.
    c.execute("UPDATE settings SET value='07:30' WHERE key='present_before' AND value='07:05'")
    c.execute("UPDATE settings SET value='1' WHERE key='network_enabled'")
    c.execute("UPDATE settings SET value='27.34.64.89/32, 192.168.1.0/24, 192.168.0.0/24, 127.0.0.1/32, ::1/128' WHERE key='allowed_networks' AND trim(value)=''")
    if c.execute("SELECT COUNT(*) FROM notices").fetchone()[0] == 0:
        c.execute("INSERT INTO notices(title,body,active,created_at) VALUES (?,?,1,?)",(
            "Fee Payment Notice",
            "Please clear all outstanding fees on time. Students with pending fees may not be permitted to participate in coursework, assessments, or in-class tests until their dues are cleared. Timely fee payment is mandatory.",
            datetime.now(TZ).isoformat()))
    c.executescript("""
    CREATE TABLE IF NOT EXISTS messenger_conversations (
      id INTEGER PRIMARY KEY AUTOINCREMENT, kind TEXT NOT NULL CHECK(kind IN ('direct','group','announcement')),
      title TEXT NOT NULL DEFAULT '', batch_id INTEGER, direct_key TEXT UNIQUE,
      created_by_type TEXT NOT NULL, created_by_id INTEGER, created_at TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1
    );
    CREATE TABLE IF NOT EXISTS messenger_members (
      conversation_id INTEGER NOT NULL, member_type TEXT NOT NULL CHECK(member_type IN ('student','staff')),
      member_id INTEGER NOT NULL, role TEXT NOT NULL DEFAULT 'member', joined_at TEXT NOT NULL,
      PRIMARY KEY(conversation_id,member_type,member_id),
      FOREIGN KEY(conversation_id) REFERENCES messenger_conversations(id) ON DELETE CASCADE
    );
    CREATE TABLE IF NOT EXISTS messenger_messages (
      id INTEGER PRIMARY KEY AUTOINCREMENT, conversation_id INTEGER NOT NULL, sender_type TEXT NOT NULL,
      sender_id INTEGER NOT NULL, body TEXT NOT NULL DEFAULT '', attachment_name TEXT NOT NULL DEFAULT '',
      attachment_stored TEXT NOT NULL DEFAULT '', attachment_mime TEXT NOT NULL DEFAULT '', reply_to_id INTEGER,
      created_at TEXT NOT NULL, edited_at TEXT, deleted_at TEXT,
      FOREIGN KEY(conversation_id) REFERENCES messenger_conversations(id)
    );
    CREATE INDEX IF NOT EXISTS idx_mm_conversation ON messenger_messages(conversation_id,id);
    CREATE TABLE IF NOT EXISTS messenger_receipts (
      message_id INTEGER NOT NULL, recipient_type TEXT NOT NULL, recipient_id INTEGER NOT NULL,
      delivered_at TEXT, read_at TEXT, PRIMARY KEY(message_id,recipient_type,recipient_id),
      FOREIGN KEY(message_id) REFERENCES messenger_messages(id) ON DELETE CASCADE
    );
    CREATE TABLE IF NOT EXISTS messenger_blocks (
      student_id INTEGER NOT NULL, blocked_student_id INTEGER NOT NULL, created_at TEXT NOT NULL,
      PRIMARY KEY(student_id,blocked_student_id)
    );
    CREATE TABLE IF NOT EXISTS messenger_presence (
      member_type TEXT NOT NULL, member_id INTEGER NOT NULL, last_seen TEXT NOT NULL,
      PRIMARY KEY(member_type,member_id)
    );
    CREATE TABLE IF NOT EXISTS messenger_typing (
      conversation_id INTEGER NOT NULL, member_type TEXT NOT NULL, member_id INTEGER NOT NULL,
      updated_at TEXT NOT NULL, PRIMARY KEY(conversation_id,member_type,member_id),
      FOREIGN KEY(conversation_id) REFERENCES messenger_conversations(id) ON DELETE CASCADE
    );
    CREATE TABLE IF NOT EXISTS messenger_reports (
      id INTEGER PRIMARY KEY AUTOINCREMENT, message_id INTEGER NOT NULL, reporter_type TEXT NOT NULL,
      reporter_id INTEGER NOT NULL, reason TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'open', created_at TEXT NOT NULL,
      FOREIGN KEY(message_id) REFERENCES messenger_messages(id)
    );
    CREATE TABLE IF NOT EXISTS messenger_hidden_conversations (
      conversation_id INTEGER NOT NULL, member_type TEXT NOT NULL, member_id INTEGER NOT NULL,
      hidden_at TEXT NOT NULL, PRIMARY KEY(conversation_id,member_type,member_id),
      FOREIGN KEY(conversation_id) REFERENCES messenger_conversations(id) ON DELETE CASCADE
    );
    CREATE TABLE IF NOT EXISTS messenger_preferences (
      member_type TEXT NOT NULL, member_id INTEGER NOT NULL, browser_notifications INTEGER NOT NULL DEFAULT 0,
      sound_enabled INTEGER NOT NULL DEFAULT 1, updated_at TEXT NOT NULL,
      PRIMARY KEY(member_type,member_id)
    );
    CREATE TABLE IF NOT EXISTS messenger_admin_profile (
      id INTEGER PRIMARY KEY CHECK(id=1), photo TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL DEFAULT ''
    );
    CREATE TABLE IF NOT EXISTS messenger_profile_photos (
      member_type TEXT NOT NULL CHECK(member_type IN ('student','staff')),
      member_id INTEGER NOT NULL,
      photo_stored TEXT NOT NULL,
      updated_at TEXT NOT NULL,
      PRIMARY KEY(member_type,member_id)
    );
    """)
    # Additive counselling-to-student conversion link.
    counselling_columns = {row[1] for row in c.execute("PRAGMA table_info(counselling_enquiries)")}
    if "converted_student_id" not in counselling_columns:
        c.execute("ALTER TABLE counselling_enquiries ADD COLUMN converted_student_id INTEGER")
    # Additive profile-photo migration: existing staff accounts and data are preserved.
    staff_columns = {row[1] for row in c.execute("PRAGMA table_info(staff_users)")}
    if "photo" not in staff_columns:
        c.execute("ALTER TABLE staff_users ADD COLUMN photo TEXT NOT NULL DEFAULT ''")
    # Additive Messenger migration: keep every existing conversation and message.
    messenger_columns = {row[1] for row in c.execute("PRAGMA table_info(messenger_conversations)")}
    if "photo_stored" not in messenger_columns:
        c.execute("ALTER TABLE messenger_conversations ADD COLUMN photo_stored TEXT NOT NULL DEFAULT ''")
    if "updated_at" not in messenger_columns:
        c.execute("ALTER TABLE messenger_conversations ADD COLUMN updated_at TEXT NOT NULL DEFAULT ''")
    c.commit(); c.close()
init()

def setting(k):
    c=db(); r=c.execute("SELECT value FROM settings WHERE key=?",(k,)).fetchone(); c.close(); return r["value"] if r else ""
def set_setting(k,v):
    c=db(); c.execute("INSERT INTO settings VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",(k,v)); c.commit(); c.close()

def valid_student_pin(pin):
    return bool(re.fullmatch(r"[0-9]{4}", str(pin or "")))
STAFF_PERMISSION_LABELS = {
    "students": "Student Management & Documents",
    "attendance": "Attendance Management",
    "reports": "Reports & Exports",
    "fees": "Fees & Fee Collection",
    "cashbook": "Cashbook",
    "inventory": "Inventory / Stock",
    "equipment": "Kitchen Equipment Register",
    "courses_batches": "Courses & Batches",
    "communication": "NICA Connect, Messaging & Student Communication",
    "notices_holidays": "Notices & Holidays",
    "recipes": "Recipe Library",
    "assignments": "Assignment Tracker",
    "counselling": "Counselling & Admission Enquiries",
}

ENDPOINT_PERMISSION = {
    "dashboard": "dashboard",
    "staff_management": "admin_only", "settings": "admin_only",
    "database_backups": "admin_only",
    "students": "students", "edit_student": "students", "delete_student": "students",
    "assign_student": "students", "reset_pin": "students", "student_profile_admin": "students",
    "bulk_document_upload": "students", "delete_student_document": "students",
    "edit_student_result": "students", "delete_student_result": "students",
    "admin_student_photo": "students", "admin_document_download": "students",
    "student_information_pdf": "students",
    "manual_attendance": "attendance", "edit_attendance": "attendance", "attendance_history": "attendance",
    "attendance_reports": "reports", "export_report": "reports", "export": "reports",
    "fee_bills": "fees", "view_fee_bill": "fees", "delete_fee_payment": "fees",
    "delete_fee_plan": "fees", "delete_fee_bill": "fees", "fee_management": "fees",
    "fee_installments": "fees", "fee_payment_history": "fees", "fee_collection_reports": "fees",
    "cashbook": "cashbook", "inventory": "inventory", "equipment_inventory": "equipment",
    "courses": "courses_batches", "delete_course": "courses_batches", "edit_course": "courses_batches",
    "batches": "courses_batches", "delete_batch": "courses_batches", "edit_batch": "courses_batches",
    "communication_centre": "communication", "student_concerns": "communication",
    "admin_messages": "communication", "messenger_admin": "communication",
    "notice_management": "notices_holidays", "holidays": "notices_holidays", "delete_holiday": "notices_holidays",
    "recipe_library": "recipes", "edit_recipe": "recipes", "add_recipe_files": "recipes",
    "delete_recipe": "recipes", "recipe_file": "recipes", "delete_recipe_file": "recipes",
    "assignment_tracker": "assignments",
    "counselling": "counselling",

    # Additional endpoints that were missing from the first permission map.
    # Keep every admin route explicitly classified; unknown routes stay admin-only.
    "import_excel": "attendance",
    "export": "reports",
    "download_backup": "admin_only",
    "student_information_pdf": "students",
}

def current_staff():
    staff_id = session.get("staff_id")
    if not staff_id or session.get("admin"):
        return None
    c = db()
    row = c.execute("SELECT * FROM staff_users WHERE id=? AND active=1", (staff_id,)).fetchone()
    c.close()
    return row

def staff_permission_set():
    row = current_staff()
    if not row:
        return set()
    try:
        values = json.loads(row["permissions"] or "[]")
        return (set(values) if isinstance(values, list) else set()) | {"dashboard"}
    except (TypeError, ValueError):
        return {"dashboard"}

def staff_can(permission):
    return bool(session.get("admin") or (session.get("staff_id") and permission in staff_permission_set()))

def admin_required(f):
    @wraps(f)
    def w(*a,**kw):
        if session.get("admin"):
            return f(*a,**kw)
        staff = current_staff()
        if not staff:
            session.clear()
            return redirect(url_for("admin_login"))
        permission = ENDPOINT_PERMISSION.get(request.endpoint, "admin_only")
        if permission == "admin_only" or permission not in staff_permission_set():
            abort(403, "Your staff account does not have permission to access this page.")
        return f(*a,**kw)
    return w

@app.context_processor
def inject():
    staff = current_staff()
    return {"admin": bool(session.get("admin")), "staff_user": staff,
            "staff_can": staff_can}

def network_ok():
    """Allow check-in only from NICA networks.

    When Cloudflare Tunnel connects to this app through localhost, use the
    Cloudflare-provided client IP header. Trust it only when the TCP peer is
    loopback (the expected cloudflared-to-localhost connection); otherwise
    ignore all forwarded headers and use the direct peer address.
    """
    remote = request.remote_addr or ""
    client_address = remote
    try:
        peer_ip = ipaddress.ip_address(remote)
        if peer_ip.is_loopback:
            cf_client = request.headers.get("CF-Connecting-IP", "").strip()
            if cf_client:
                # Reject malformed or comma-separated values rather than
                # accepting an ambiguous client-supplied address.
                client_address = str(ipaddress.ip_address(cf_client))
    except ValueError:
        return False
    try:
        client_ip = ipaddress.ip_address(client_address)
    except ValueError:
        return False
    configured = setting("allowed_networks").strip()
    networks = [part.strip() for part in configured.split(",") if part.strip()]
    if not networks:
        networks = ["27.34.64.89/32", "192.168.1.0/24", "192.168.0.0/24", "127.0.0.1/32", "::1/128"]
    for entry in networks:
        try:
            if client_ip in ipaddress.ip_network(entry, strict=False):
                return True
        except ValueError:
            continue
    return False
@app.before_request
def check_network():
    # Only the attendance submission is network-restricted. The homepage,
    # student portal, attendance calendar, and admin pages remain reachable.
    if request.endpoint != "mark":
        return
    if not network_ok():
        abort(403, "Student attendance check-in is available only on NICA's approved college network.")

@app.route("/", methods=["GET", "POST"])
def home():
    print("NICA ACTIVE APP.PY IS RUNNING", flush=True)
    print(
        "NICA SESSION CHECK:",
        "Cookie received:", "nica_session" in request.cookies,
        "Session contents:", dict(session),
        "Permanent:", session.permanent,
        flush=True
    )

    # If already signed in, go directly to the correct dashboard.
    if request.method == "GET":
        if session.get("admin") or session.get("staff_id"):
            return redirect(url_for("dashboard"))

        if session.get("student_id"):
            return redirect(url_for("student_portal"))

    # One shared sign-in page for Admin, Staff and Students.
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        remember_value = request.form.get("remember_me", "").strip().lower()
        remember = remember_value in {"on", "1", "true", "yes"}

        print(
            "NICA REMEMBER TEST:",
            repr(remember_value),
            "Permanent:",
            remember,
            flush=True
        )

        # Main Admin account
        if username.upper() == "NICA" and check_password_hash(
            setting("admin_hash"), password
        ):
            session.clear()
            session["admin"] = True
            session.permanent = remember
            return redirect(url_for("dashboard"))

        # Staff account
        c = db()
        staff = c.execute(
            "SELECT * FROM staff_users WHERE username=? COLLATE NOCASE AND active=1",
            (username,)
        ).fetchone()

        if staff and check_password_hash(staff["password_hash"], password):
            c.close()
            session.clear()
            session["staff_id"] = staff["id"]
            session["staff_name"] = staff["display_name"]
            session.permanent = remember
            return redirect(url_for("dashboard"))

        # Student account
        student = c.execute(
            "SELECT id, pin_hash, active FROM students WHERE student_code=?",
            (username,)
        ).fetchone()
        c.close()

        if student and student["active"] and check_password_hash(
            student["pin_hash"], password
        ):
            session.clear()
            session["student_id"] = student["id"]
            session.permanent = remember
            return redirect(url_for("student_portal"))

        flash(
            "Username or password is incorrect, or the account is inactive.",
            "error"
        )

    return render_template(
        "home.html",
        attendance_network_ok=network_ok()
    )


@app.route("/mark",methods=["POST"])
def mark():
    code=request.form.get("student_code","").strip()
    pin=request.form.get("pin","").strip()
    c=db(); s=c.execute("""SELECT s.*,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE student_code=? AND active=1""",(code,)).fetchone()
    if not s or not check_password_hash(s["pin_hash"],pin):
        c.close(); flash("Student ID or PIN is incorrect.","error"); return redirect(url_for("home"))
    now=datetime.now(TZ); today_date=now.date(); today=today_date.isoformat()
    if today_date.weekday() == calendar.SATURDAY:
        c.close()
        flash("Today is Saturday, the weekly holiday. Attendance check-in is not required.", "error")
        return redirect(url_for("home"))
    holiday=c.execute("SELECT title FROM holidays WHERE day=?",(today,)).fetchone()
    if holiday:
        c.close()
        flash(f"Today is a holiday: {holiday['title'] or 'Holiday'}. Attendance is not required.","error")
        return redirect(url_for("home"))
    if c.execute("SELECT id FROM attendance WHERE student_id=? AND day=?",(s["id"],today)).fetchone():
        c.close(); flash("Attendance has already been recorded for today.","error"); return redirect(url_for("home"))
    # Apply the same fixed check-in window to the legacy attendance endpoint.
    check_in_time = now.time()
    if check_in_time < time(6, 30):
        c.close(); flash("Attendance check-in opens at 6:30 AM.", "error"); return redirect(url_for("home"))
    elif check_in_time < time(7, 30): status="P"
    elif check_in_time < time(8, 0): status="L"
    else:
        c.close(); flash("Attendance check-in is closed after 8:00 AM. Please contact the administrator.","error"); return redirect(url_for("home"))
    c.execute("INSERT INTO attendance(student_id,day,status,marked_at) VALUES (?,?,?,?)",(s["id"],today,status,now.isoformat()))
    c.commit(); c.close()
    flash(f"Attendance recorded: {status} — {s['name']} | {s['course'] or 'Course not assigned'} | {s['batch'] or 'Batch not assigned'}","success")
    return redirect(url_for("home"))

@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    # Backward-compatible URL: all account types now sign in from the homepage.
    return redirect(url_for("home"))


@app.route("/staff/login", methods=["GET", "POST"])
def staff_login():
    # Backward-compatible URL: all account types now sign in from the homepage.
    return redirect(url_for("home"))


@app.route("/admin/staff", methods=["GET", "POST"])
@admin_required
def staff_management():
    if not session.get("admin"):
        abort(403, "Only the Main Admin can manage staff accounts.")
    c = db()
    if request.method == "POST":
        def save_staff_photo(upload):
            if not upload or not upload.filename:
                return None
            ext = os.path.splitext(secure_filename(upload.filename))[1].lower()
            allowed = {".jpg": b"\xff\xd8\xff", ".jpeg": b"\xff\xd8\xff", ".png": b"\x89PNG\r\n\x1a\n", ".webp": b"RIFF"}
            if ext not in allowed:
                raise ValueError("Use a JPG, PNG or WEBP image for the staff photo.")
            upload.stream.seek(0, os.SEEK_END); size = upload.stream.tell(); upload.stream.seek(0)
            if size > 4 * 1024 * 1024:
                raise ValueError("Staff photos must be 4 MB or smaller.")
            head = upload.stream.read(16); upload.stream.seek(0)
            valid = (ext in (".jpg", ".jpeg") and head.startswith(b"\xff\xd8\xff")) or (ext == ".png" and head.startswith(b"\x89PNG\r\n\x1a\n")) or (ext == ".webp" and head.startswith(b"RIFF") and head[8:12] == b"WEBP")
            if not valid:
                raise ValueError("The selected file is not a valid JPG, PNG or WEBP image.")
            stored = "staff_" + secrets.token_hex(18) + ext
            upload.save(os.path.join(UPLOAD_DIR, stored))
            return stored
        action = request.form.get("action", "create")
        staff_id = request.form.get("staff_id", type=int)
        if action == "admin_photo":
            try:
                photo = save_staff_photo(request.files.get("photo"))
                if not photo:
                    raise ValueError("Choose a profile photo first.")
                old = c.execute("SELECT photo FROM messenger_admin_profile WHERE id=1").fetchone()
                c.execute("INSERT INTO messenger_admin_profile(id,photo,updated_at) VALUES(1,?,?) ON CONFLICT(id) DO UPDATE SET photo=excluded.photo,updated_at=excluded.updated_at", (photo, datetime.now(TZ).isoformat()))
                manual_override = messenger_clear_photo_override(c, "staff", 0)
                c.commit()
                for obsolete in (old["photo"] if old else "", manual_override):
                    if obsolete:
                        try: os.remove(os.path.join(UPLOAD_DIR, obsolete))
                        except OSError: pass
                flash("Main Admin profile photo updated. It will appear in NICA Connect.", "success")
            except ValueError as exc:
                flash(str(exc), "error")
        elif action == "create":
            username = request.form.get("username", "").strip()
            display_name = request.form.get("display_name", "").strip()
            password = request.form.get("password", "")
            permissions = [p for p in request.form.getlist("permissions") if p in STAFF_PERMISSION_LABELS]
            if not re.fullmatch(r"[A-Za-z0-9_.-]{3,40}", username) or not display_name or len(display_name) > 100 or len(password) < 10:
                flash("Enter a valid username (3–40 characters), staff name, and password of at least 10 characters.", "error")
            else:
                try:
                    now = datetime.now(TZ).isoformat()
                    photo = save_staff_photo(request.files.get("photo"))
                    c.execute("INSERT INTO staff_users(username,display_name,password_hash,permissions,active,created_at,updated_at,photo) VALUES (?,?,?,?,1,?,?,?)",
                              (username, display_name, generate_password_hash(password), json.dumps(permissions), now, now, photo or ""))
                    c.commit(); flash("Staff account created.", "success")
                except sqlite3.IntegrityError:
                    flash("That staff username already exists.", "error")
                except ValueError as exc:
                    flash(str(exc), "error")
        elif action == "update" and staff_id:
            permissions = [p for p in request.form.getlist("permissions") if p in STAFF_PERMISSION_LABELS]
            display_name = request.form.get("display_name", "").strip()
            if not display_name or len(display_name) > 100:
                flash("Enter a valid staff name.", "error")
            else:
                try:
                    photo = save_staff_photo(request.files.get("photo"))
                    if photo:
                        old_row = c.execute("SELECT photo FROM staff_users WHERE id=?", (staff_id,)).fetchone()
                        c.execute("UPDATE staff_users SET display_name=?,permissions=?,updated_at=?,photo=? WHERE id=?",
                                  (display_name, json.dumps(permissions), datetime.now(TZ).isoformat(), photo, staff_id))
                        manual_override = messenger_clear_photo_override(c, "staff", staff_id)
                        if old_row and old_row["photo"]:
                            try: os.remove(os.path.join(UPLOAD_DIR, old_row["photo"]))
                            except OSError: pass
                        if manual_override:
                            try: os.remove(os.path.join(UPLOAD_DIR, manual_override))
                            except OSError: pass
                    else:
                        c.execute("UPDATE staff_users SET display_name=?,permissions=?,updated_at=? WHERE id=?",
                                  (display_name, json.dumps(permissions), datetime.now(TZ).isoformat(), staff_id))
                    c.commit(); flash("Staff details and permissions saved.", "success")
                except ValueError as exc:
                    flash(str(exc), "error")
        elif action == "reset_password" and staff_id:
            password = request.form.get("new_password", "")
            if len(password) < 10:
                flash("New password must contain at least 10 characters.", "error")
            else:
                c.execute("UPDATE staff_users SET password_hash=?,updated_at=? WHERE id=?",
                          (generate_password_hash(password), datetime.now(TZ).isoformat(), staff_id))
                c.commit(); flash("Staff password reset.", "success")
        elif action in ("deactivate", "activate") and staff_id:
            c.execute("UPDATE staff_users SET active=?,updated_at=? WHERE id=?",
                      (0 if action == "deactivate" else 1, datetime.now(TZ).isoformat(), staff_id))
            c.commit(); flash("Staff account status updated.", "success")
        else:
            flash("Invalid staff management action.", "error")
        c.close()
        return redirect(url_for("staff_management"))
    staff_rows = c.execute("SELECT * FROM staff_users ORDER BY display_name COLLATE NOCASE").fetchall()
    c.close()
    return render_template("staff_management.html", staff_rows=staff_rows, permission_labels=STAFF_PERMISSION_LABELS)

@app.route("/admin/logout")
def admin_logout(): session.clear(); return redirect(url_for("home"))
def amount_in_words(number):
    number=int(round(float(number or 0)))
    ones=["Zero","One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten","Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen","Seventeen","Eighteen","Nineteen"]
    tens=["","","Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"]
    def under_thousand(n):
        parts=[]
        if n>=100:
            parts += [ones[n//100],"Hundred"]; n%=100
        if n>=20:
            parts.append(tens[n//10]); n%=10
        if n: parts.append(ones[n])
        return " ".join(parts)
    if number==0: return "Zero Rupees Only"
    parts=[]
    for value,label in [(10000000,"Crore"),(100000,"Lakh"),(1000,"Thousand"),(1,"")]:
        if number>=value:
            q,number=divmod(number,value)
            parts.append(under_thousand(q)+(" "+label if label else ""))
    return " ".join(parts)+" Rupees Only"

def financial_year_code(day_value):
    d=date.fromisoformat(day_value)
    start=d.year if d.month>=7 else d.year-1
    return f"{start%100:02d}/{(start+1)%100:02d}"

@app.route("/admin")
@admin_required
def dashboard():
    c=db()
    counts={t:c.execute("SELECT COUNT(*) n FROM "+t).fetchone()["n"] for t in ("courses","batches","students","attendance")}
    today=datetime.now(TZ).date().isoformat()
    counts["today_present"]=c.execute("SELECT COUNT(*) n FROM attendance WHERE day=? AND status='P'",(today,)).fetchone()["n"]
    counts["today_late"]=c.execute("SELECT COUNT(*) n FROM attendance WHERE day=? AND status='L'",(today,)).fetchone()["n"]
    counts["today_absent"]=c.execute("SELECT COUNT(*) n FROM attendance WHERE day=? AND status='A'",(today,)).fetchone()["n"]
    counts["today_excused"]=c.execute("SELECT COUNT(*) n FROM attendance WHERE day=? AND status IN ('E','S')",(today,)).fetchone()["n"]
    counts["today_holiday"]=c.execute("SELECT COUNT(*) n FROM holidays WHERE day=?",(today,)).fetchone()["n"]
    counts["active_students"]=c.execute("SELECT COUNT(*) n FROM students WHERE active=1").fetchone()["n"]
    recent_bills=c.execute("SELECT b.id,b.bill_no,b.bill_date,b.subtotal+b.previous_due total,b.paid,s.name,s.student_code FROM fee_bills b JOIN students s ON s.id=b.student_id ORDER BY b.id DESC LIMIT 5").fetchall()
    if not session.get("admin") and "fees" not in staff_permission_set():
        recent_bills=[]
    c.close(); return render_template("dashboard.html",counts=counts,recent_bills=recent_bills,today=today)

@app.route("/admin/counselling", methods=["GET", "POST"])
@admin_required
def counselling():
    statuses = ("New", "Contacted", "Interested", "Visited", "Admitted", "Not Interested")
    c = db()
    if request.method == "POST":
        action = (request.form.get("action") or "create").strip()
        now = datetime.now(TZ).isoformat(timespec="seconds")
        if action == "create":
            name = request.form.get("full_name", "").strip()
            phone = request.form.get("phone", "").strip()
            if not name:
                flash("Please enter the prospective student's name.", "error")
            else:
                cur = c.execute("""INSERT INTO counselling_enquiries
                    (full_name,phone,email,address,education,course_interest,source,status,next_followup,assigned_to,created_at,updated_at)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (name, phone, request.form.get("email", "").strip(), request.form.get("address", "").strip(),
                     request.form.get("education", "").strip(), request.form.get("course_interest", "").strip(),
                     request.form.get("source", "").strip(), "New", request.form.get("next_followup") or None,
                     request.form.get("assigned_to", "").strip(), now, now))
                c.execute("INSERT INTO counselling_activities(enquiry_id,activity_type,details,created_at) VALUES (?,?,?,?)",
                          (cur.lastrowid, "Enquiry Created", "New prospective student enquiry recorded.", now))
                c.commit(); flash("New counselling enquiry saved.", "success")
        elif action == "update":
            enquiry_id = request.form.get("enquiry_id", type=int)
            status = request.form.get("status", "New").strip()
            if status not in statuses:
                status = "New"
            row = c.execute("SELECT id,status FROM counselling_enquiries WHERE id=?", (enquiry_id,)).fetchone()
            if row:
                c.execute("""UPDATE counselling_enquiries SET full_name=?,phone=?,email=?,address=?,education=?,
                    course_interest=?,source=?,status=?,next_followup=?,assigned_to=?,updated_at=? WHERE id=?""",
                    (request.form.get("full_name", "").strip(), request.form.get("phone", "").strip(),
                     request.form.get("email", "").strip(), request.form.get("address", "").strip(),
                     request.form.get("education", "").strip(), request.form.get("course_interest", "").strip(),
                     request.form.get("source", "").strip(), status, request.form.get("next_followup") or None,
                     request.form.get("assigned_to", "").strip(), now, enquiry_id))
                if row["status"] != status:
                    c.execute("INSERT INTO counselling_activities(enquiry_id,activity_type,details,created_at) VALUES (?,?,?,?)",
                              (enquiry_id, "Status Changed", f"Status changed from {row['status']} to {status}.", now))
                c.commit(); flash("Enquiry details updated.", "success")
        elif action == "convert":
            enquiry_id = request.form.get("enquiry_id", type=int)
            enquiry = c.execute("SELECT * FROM counselling_enquiries WHERE id=?", (enquiry_id,)).fetchone()
            code = request.form.get("student_code", "").strip()
            course_id = request.form.get("course_id", type=int)
            batch_id = request.form.get("batch_id", type=int) or None
            pin = request.form.get("pin", "").strip() or "".join(secrets.choice(string.digits) for _ in range(4))
            if not enquiry:
                flash("Enquiry not found.", "error")
            elif enquiry["converted_student_id"]:
                flash("This enquiry has already been converted to a student.", "error")
            elif not code or not course_id:
                flash("Student ID and course are required for admission conversion.", "error")
            elif not valid_student_pin(pin):
                flash("Student PIN must be exactly 4 digits.", "error")
            elif not c.execute("SELECT 1 FROM courses WHERE id=?", (course_id,)).fetchone():
                flash("Please select a valid course.", "error")
            elif batch_id and not c.execute("SELECT 1 FROM batches WHERE id=? AND course_id=?", (batch_id, course_id)).fetchone():
                flash("The selected batch does not belong to the selected course.", "error")
            else:
                try:
                    full_name = enquiry["full_name"].strip()
                    parts = full_name.split()
                    first_name = parts[0] if parts else full_name
                    last_name = parts[-1] if len(parts) > 1 else ""
                    fields = ["student_code", "name", "pin_hash", "course_id", "batch_id", "first_name", "last_name", "phone", "mobile_number", "email", "address", "admission_date", "student_status"]
                    values = [code, full_name, generate_password_hash(pin), course_id, batch_id, first_name, last_name,
                              enquiry["phone"], enquiry["phone"], enquiry["email"], enquiry["address"],
                              datetime.now(TZ).date().isoformat(), "Active"]
                    cur = c.execute("INSERT INTO students(" + ",".join(fields) + ") VALUES (" + ",".join(["?"]*len(fields)) + ")", values)
                    student_id = cur.lastrowid
                    c.execute("UPDATE counselling_enquiries SET status='Admitted', converted_student_id=?, updated_at=? WHERE id=?", (student_id, now, enquiry_id))
                    c.execute("INSERT INTO counselling_activities(enquiry_id,activity_type,details,created_at) VALUES (?,?,?,?)",
                              (enquiry_id, "Admission Created", f"Converted to student ID {code}. Initial PIN generated; provide it securely to the student.", now))
                    c.commit()
                    flash(f"Admission created for {full_name}. Student ID: {code}. Initial PIN: {pin} — record it securely.", "success")
                except sqlite3.IntegrityError:
                    c.rollback()
                    flash("Student ID already exists. Choose a unique Student ID.", "error")
        elif action == "note":
            enquiry_id = request.form.get("enquiry_id", type=int)
            note = request.form.get("details", "").strip()
            kind = request.form.get("activity_type", "Counselling Note").strip()[:40] or "Counselling Note"
            if note and c.execute("SELECT 1 FROM counselling_enquiries WHERE id=?", (enquiry_id,)).fetchone():
                c.execute("INSERT INTO counselling_activities(enquiry_id,activity_type,details,created_at) VALUES (?,?,?,?)", (enquiry_id, kind, note, now))
                c.execute("UPDATE counselling_enquiries SET updated_at=? WHERE id=?", (now, enquiry_id))
                c.commit(); flash("Counselling note added to enquiry history.", "success")
        c.close()
        return redirect(url_for("counselling", q=request.args.get("q", ""), status=request.args.get("status", ""), selected=request.form.get("enquiry_id", "")))
    q = request.args.get("q", "").strip()
    status_filter = request.args.get("status", "").strip()
    followup_filter = request.args.get("followup", "").strip()
    selected_id = request.args.get("selected", type=int)
    today = datetime.now(TZ).date().isoformat()
    sql = "SELECT * FROM counselling_enquiries WHERE 1=1"; params = []
    if q:
        like = "%" + q + "%"
        sql += " AND (full_name LIKE ? OR phone LIKE ? OR email LIKE ? OR course_interest LIKE ?)"
        params.extend([like, like, like, like])
    if status_filter in statuses:
        sql += " AND status=?"; params.append(status_filter)
    open_followup = "status NOT IN ('Admitted','Not Interested')"
    if followup_filter == "overdue":
        sql += f" AND {open_followup} AND next_followup IS NOT NULL AND next_followup<>'' AND next_followup<?"; params.append(today)
    elif followup_filter == "today":
        sql += f" AND {open_followup} AND next_followup=?"; params.append(today)
    elif followup_filter == "upcoming":
        sql += f" AND {open_followup} AND next_followup>?"; params.append(today)
    elif followup_filter == "unscheduled":
        sql += f" AND {open_followup} AND (next_followup IS NULL OR next_followup='')"
    sql += " ORDER BY CASE WHEN next_followup IS NULL OR next_followup='' THEN 1 ELSE 0 END, next_followup, id DESC"
    enquiries = c.execute(sql, params).fetchall()
    counts = {st: c.execute("SELECT COUNT(*) FROM counselling_enquiries WHERE status=?", (st,)).fetchone()[0] for st in statuses}
    followup_counts = {
        "overdue": c.execute(f"SELECT COUNT(*) FROM counselling_enquiries WHERE {open_followup} AND next_followup IS NOT NULL AND next_followup<>'' AND next_followup<?", (today,)).fetchone()[0],
        "today": c.execute(f"SELECT COUNT(*) FROM counselling_enquiries WHERE {open_followup} AND next_followup=?", (today,)).fetchone()[0],
        "upcoming": c.execute(f"SELECT COUNT(*) FROM counselling_enquiries WHERE {open_followup} AND next_followup>?", (today,)).fetchone()[0],
        "unscheduled": c.execute(f"SELECT COUNT(*) FROM counselling_enquiries WHERE {open_followup} AND (next_followup IS NULL OR next_followup='')").fetchone()[0]
    }
    selected = c.execute("SELECT * FROM counselling_enquiries WHERE id=?", (selected_id,)).fetchone() if selected_id else None
    activities = c.execute("SELECT * FROM counselling_activities WHERE enquiry_id=? ORDER BY id DESC", (selected_id,)).fetchall() if selected else []
    courses = c.execute("SELECT id,name FROM courses ORDER BY name").fetchall()
    batches = c.execute("SELECT id,name,course_id FROM batches ORDER BY name").fetchall()
    c.close()
    return render_template("counselling.html", enquiries=enquiries, selected=selected, activities=activities,
                           statuses=statuses, counts=counts, followup_counts=followup_counts, followup_filter=followup_filter,
                           today=today, courses=courses, batches=batches, q=q, status_filter=status_filter)

@app.route("/admin/student-concerns", methods=["GET", "POST"])
@admin_required
def student_concerns():
    allowed_statuses = ("Open", "In Progress", "Resolved")
    c = db()
    if request.method == "POST":
        action = request.form.get("action", "").strip()
        concern_id = request.form.get("concern_id", type=int)
        existing = c.execute("SELECT id FROM student_concerns WHERE id=?", (concern_id,)).fetchone() if concern_id else None
        if not existing:
            flash("Concern not found.", "error")
        elif action == "delete":
            c.execute("DELETE FROM student_concerns WHERE id=?", (concern_id,))
            c.commit()
            flash("Student concern deleted.", "success")
        elif action == "status":
            status = request.form.get("status", "Open").strip()
            admin_note = request.form.get("admin_note", "").strip()
            if status not in allowed_statuses or len(admin_note) > 2000:
                flash("Invalid status or response is too long.", "error")
            else:
                c.execute("UPDATE student_concerns SET status=?, admin_note=?, updated_at=? WHERE id=?",
                          (status, admin_note, datetime.now(TZ).isoformat(), concern_id))
                c.commit()
                flash("Concern updated successfully.", "success")
        else:
            flash("Invalid action.", "error")
        c.close()
        return redirect(url_for("student_concerns", status=request.args.get("status", "All")))

    selected_status = request.args.get("status", "All")
    if selected_status not in ("All", *allowed_statuses):
        selected_status = "All"
    counts = {status: c.execute("SELECT COUNT(*) FROM student_concerns WHERE status=?", (status,)).fetchone()[0]
              for status in allowed_statuses}
    query = """SELECT sc.*, s.name student_name, s.student_code, co.name course_name, ba.name batch_name
               FROM student_concerns sc JOIN students s ON s.id=sc.student_id
               LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id"""
    params = ()
    if selected_status != "All":
        query += " WHERE sc.status=?"
        params = (selected_status,)
    query += " ORDER BY sc.id DESC"
    concerns = c.execute(query, params).fetchall()
    c.close()
    return render_template("student_concerns.html", concerns=concerns, counts=counts, selected_status=selected_status)

@app.route("/admin/fees",methods=["GET","POST"])
@admin_required
def fee_bills():
    c=db()
    if request.method=="POST":
        sid=request.form.get("student_id",type=int)
        bill_date=request.form.get("bill_date") or datetime.now(TZ).date().isoformat()
        previous_due=request.form.get("previous_due",type=float) or 0
        paid=request.form.get("paid",type=float) or 0
        descriptions=request.form.getlist("description[]")
        amounts=request.form.getlist("amount[]")
        try:
            date.fromisoformat(bill_date)
            if previous_due<0 or paid<0: raise ValueError
            student=c.execute("SELECT id FROM students WHERE id=?",(sid,)).fetchone()
            if not student: raise ValueError
            items=[]
            for desc,amt in zip(descriptions,amounts):
                desc=desc.strip()
                if not desc and not amt.strip(): continue
                value=float(amt)
                if not desc or value<0: raise ValueError
                items.append((desc,value))
            if not items: raise ValueError
            subtotal=sum(x[1] for x in items)
            fy=financial_year_code(bill_date)
            prefix="0"+fy+"/"
            last=c.execute("SELECT bill_no FROM fee_bills WHERE bill_no LIKE ? ORDER BY id DESC LIMIT 1",(prefix+"%",)).fetchone()
            try: serial=int(last["bill_no"].split("/")[-1])+1 if last else 1
            except Exception: serial=1
            bill_no=f"0{fy}/{serial:02d}"
            bill_notice=request.form.get("notice","").strip()
            cur=c.execute("INSERT INTO fee_bills(bill_no,student_id,bill_date,previous_due,subtotal,paid,notes,created_at,notice) VALUES (?,?,?,?,?,?,?,?,?)",(bill_no,sid,bill_date,previous_due,subtotal,paid,request.form.get("notes","").strip(),datetime.now(TZ).isoformat(),bill_notice))
            bill_id=cur.lastrowid
            c.executemany("INSERT INTO fee_bill_items(bill_id,description,amount) VALUES (?,?,?)",[(bill_id,d,a) for d,a in items])
            installment_no=request.form.get("installment_no",type=int) or 0
            if installment_no not in (0,1,2,3): installment_no=0
            if paid>0:
                c.execute("INSERT INTO fee_payments(student_id,bill_id,installment_no,amount,payment_date,receipt_no,note,created_at) VALUES (?,?,?,?,?,?,?,?)",(sid,bill_id,installment_no,paid,bill_date,bill_no,request.form.get("notes","").strip(),datetime.now(TZ).isoformat()))
                c.execute("UPDATE fee_bills SET payment_logged=1 WHERE id=?",(bill_id,))
            c.commit(); c.close(); return redirect(url_for("view_fee_bill",bill_id=bill_id))
        except (ValueError,TypeError):
            c.rollback(); flash("Please select a student and enter valid bill items and amounts.","error")
    students=c.execute("SELECT s.id,s.student_code,s.name,s.active,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.active=1 ORDER BY s.name").fetchall()
    bills=c.execute("SELECT b.*,s.name,s.student_code FROM fee_bills b JOIN students s ON s.id=b.student_id ORDER BY b.id DESC LIMIT 100").fetchall()
    default_notice=c.execute("SELECT body FROM notices WHERE active=1 ORDER BY id DESC LIMIT 1").fetchone()
    c.close(); return render_template("fee_bills.html",students=students,bills=bills,today=datetime.now(TZ).date().isoformat(),default_notice=default_notice["body"] if default_notice else "")

@app.route("/admin/fees/<int:bill_id>")
@admin_required
def view_fee_bill(bill_id):
    c=db(); bill=c.execute("SELECT b.*,s.name student_name,s.student_code,co.name course,ba.name batch FROM fee_bills b JOIN students s ON s.id=b.student_id LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE b.id=?",(bill_id,)).fetchone()
    if not bill: c.close(); abort(404)
    items=c.execute("SELECT * FROM fee_bill_items WHERE bill_id=? ORDER BY id",(bill_id,)).fetchall(); c.close()
    grand_total=float(bill["subtotal"])+float(bill["previous_due"])
    bill_date_display=datetime.strptime(bill["bill_date"],"%Y-%m-%d").strftime("%m/%d/%Y")
    return render_template("fee_bill_print.html",bill=bill,items=items,balance=max(0,grand_total-float(bill["paid"])),grand_total=grand_total,words=amount_in_words(grand_total),bill_date_display=bill_date_display)


@app.route("/admin/fees/payment-receipt/<int:payment_id>")
@admin_required
def view_fee_payment_receipt(payment_id):
    c=db()
    payment=c.execute("""SELECT p.*,s.name student_name,s.student_code,co.name course,ba.name batch,
        b.bill_no,b.bill_date bill_date,b.subtotal bill_subtotal,b.previous_due bill_previous_due
        FROM fee_payments p JOIN students s ON s.id=p.student_id
        LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id
        LEFT JOIN fee_bills b ON b.id=p.bill_id WHERE p.id=?""",(payment_id,)).fetchone()
    c.close()
    if not payment: abort(404)
    payment_date_display=payment["payment_date"]
    try: payment_date_display=datetime.strptime(payment["payment_date"],"%Y-%m-%d").strftime("%d %B %Y")
    except (TypeError,ValueError): pass
    return render_template("fee_payment_receipt.html",payment=payment,
        payment_date_display=payment_date_display,words=amount_in_words(payment["amount"]))

@app.route("/admin/fees/delete-payment/<int:payment_id>", methods=["POST"])
@admin_required
def delete_fee_payment(payment_id):
    c=db()
    payment=c.execute("SELECT * FROM fee_payments WHERE id=?",(payment_id,)).fetchone()
    if not payment:
        c.close(); flash("Payment record was not found.","error"); return redirect(request.referrer or url_for("fee_management"))
    if payment["bill_id"]:
        c.execute("UPDATE fee_bills SET paid=MAX(0,paid-?) WHERE id=?",(payment["amount"],payment["bill_id"]))
        # A deleted payment can be entered again later, so clear the migration marker.
        c.execute("UPDATE fee_bills SET payment_logged=0 WHERE id=? AND NOT EXISTS (SELECT 1 FROM fee_payments WHERE bill_id=?)",(payment["bill_id"],payment["bill_id"]))
    c.execute("DELETE FROM fee_payments WHERE id=?",(payment_id,))
    c.commit(); c.close(); flash("Payment record deleted.","success")
    return redirect(request.referrer or url_for("fee_management"))

@app.route("/admin/fees/delete-plan/<int:student_id>", methods=["POST"])
@admin_required
def delete_fee_plan(student_id):
    c=db(); c.execute("DELETE FROM student_fee_plans WHERE student_id=?",(student_id,)); c.commit(); c.close()
    flash("Student fee plan deleted. Payment records and bills were kept.","success")
    return redirect(request.referrer or url_for("fee_installments"))

@app.route("/admin/fees/delete-bill/<int:bill_id>", methods=["POST"])
@admin_required
def delete_fee_bill(bill_id):
    c=db()
    bill=c.execute("SELECT id FROM fee_bills WHERE id=?",(bill_id,)).fetchone()
    if not bill:
        c.close(); flash("Bill was not found.","error"); return redirect(request.referrer or url_for("fee_bills"))
    c.execute("DELETE FROM fee_payments WHERE bill_id=?",(bill_id,))
    c.execute("DELETE FROM fee_bill_items WHERE bill_id=?",(bill_id,))
    c.execute("DELETE FROM fee_bills WHERE id=?",(bill_id,))
    c.commit(); c.close(); flash("Bill and its linked payment records deleted.","success")
    return redirect(request.referrer or url_for("fee_bills"))

@app.route("/admin/fee-management")
@admin_required
def fee_management():
    c=db()
    collected=float(c.execute("SELECT COALESCE(SUM(amount),0) FROM fee_payments").fetchone()[0] or 0)
    planned=float(c.execute("SELECT COALESCE(SUM(total_fee),0) FROM student_fee_plans").fetchone()[0] or 0)
    planned_paid=float(c.execute("SELECT COALESCE(SUM(p.amount),0) FROM fee_payments p JOIN student_fee_plans f ON f.student_id=p.student_id").fetchone()[0] or 0)
    outstanding=max(0,planned-planned_paid)
    # For students without a configured three-installment plan, use their latest bill's balance.
    legacy_due=c.execute("SELECT COALESCE(SUM(MAX(0,b.previous_due+b.subtotal-b.paid)),0) FROM fee_bills b JOIN students s ON s.id=b.student_id LEFT JOIN student_fee_plans f ON f.student_id=s.id WHERE f.id IS NULL AND b.id=(SELECT MAX(b2.id) FROM fee_bills b2 WHERE b2.student_id=b.student_id)").fetchone()[0]
    outstanding += float(legacy_due or 0)
    unplanned=c.execute("SELECT COUNT(*) FROM students s LEFT JOIN student_fee_plans f ON f.student_id=s.id WHERE s.active=1 AND f.id IS NULL").fetchone()[0]
    recent=c.execute("SELECT p.*,s.name,s.student_code FROM fee_payments p JOIN students s ON s.id=p.student_id ORDER BY p.payment_date DESC,p.id DESC LIMIT 12").fetchall()
    plans=c.execute("SELECT f.*,s.id student_id,s.name,s.student_code,co.name course,ba.name batch,COALESCE((SELECT SUM(amount) FROM fee_payments p WHERE p.student_id=s.id),0) paid FROM student_fee_plans f JOIN students s ON s.id=f.student_id LEFT JOIN courses co ON co.id=COALESCE(f.course_id,s.course_id) LEFT JOIN batches ba ON ba.id=COALESCE(f.batch_id,s.batch_id) ORDER BY s.name LIMIT 12").fetchall()
    c.close()
    return render_template("fee_management.html",collected=collected,planned=planned,outstanding=outstanding,unplanned=unplanned,recent=recent,plans=plans)

@app.route("/admin/fee-installments",methods=["GET","POST"])
@admin_required
def fee_installments():
    c=db()
    if request.method=="POST":
        action=request.form.get("action","save_plan")
        try:
            if action=="save_course_fee":
                course_id=request.form.get("course_id",type=int)
                standard_fee=float(request.form.get("standard_fee",0) or 0)
                if not course_id or standard_fee<0 or not c.execute("SELECT id FROM courses WHERE id=?",(course_id,)).fetchone(): raise ValueError
                c.execute("INSERT INTO course_fee_rates(course_id,standard_fee,updated_at) VALUES (?,?,?) ON CONFLICT(course_id) DO UPDATE SET standard_fee=excluded.standard_fee,updated_at=excluded.updated_at",(course_id,standard_fee,datetime.now(TZ).isoformat()))
                c.commit(); flash("Course fee rate saved.","success")
            else:
                sid=request.form.get("student_id",type=int)
                student=c.execute("SELECT id,course_id,batch_id FROM students WHERE id=?",(sid,)).fetchone() if sid else None
                total=float(request.form.get("total_fee",0) or 0)
                a1=float(request.form.get("installment1",0) or 0); a2=float(request.form.get("installment2",0) or 0); a3=float(request.form.get("installment3",0) or 0)
                if not student or min(total,a1,a2,a3)<0 or round(a1+a2+a3,2)!=round(total,2): raise ValueError
                c.execute("INSERT INTO student_fee_plans(student_id,total_fee,installment1,installment2,installment3,updated_at,course_id,batch_id) VALUES (?,?,?,?,?,?,?,?) ON CONFLICT(student_id) DO UPDATE SET total_fee=excluded.total_fee,installment1=excluded.installment1,installment2=excluded.installment2,installment3=excluded.installment3,updated_at=excluded.updated_at,course_id=excluded.course_id,batch_id=excluded.batch_id",(sid,total,a1,a2,a3,datetime.now(TZ).isoformat(),student["course_id"],student["batch_id"]))
                c.commit(); flash("Three-installment fee plan saved.","success")
        except (ValueError,TypeError):
            c.rollback(); flash("Enter valid amounts. The three installments must add up to the selected course fee.","error")
        c.close(); return redirect(url_for("fee_installments"))
    students=c.execute("SELECT s.id,s.name,s.student_code,s.course_id,s.batch_id,co.name course,ba.name batch,COALESCE(f.total_fee,0) total_fee,COALESCE(f.installment1,0) installment1,COALESCE(f.installment2,0) installment2,COALESCE(f.installment3,0) installment3,COALESCE((SELECT SUM(amount) FROM fee_payments p WHERE p.student_id=s.id AND p.installment_no=1),0) paid1,COALESCE((SELECT SUM(amount) FROM fee_payments p WHERE p.student_id=s.id AND p.installment_no=2),0) paid2,COALESCE((SELECT SUM(amount) FROM fee_payments p WHERE p.student_id=s.id AND p.installment_no=3),0) paid3 FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id LEFT JOIN student_fee_plans f ON f.student_id=s.id ORDER BY s.name").fetchall()
    courses=c.execute("SELECT co.id,co.name,COALESCE(r.standard_fee,0) standard_fee FROM courses co LEFT JOIN course_fee_rates r ON r.course_id=co.id ORDER BY co.name").fetchall()
    c.close(); return render_template("fee_installments.html",students=students,courses=courses)

@app.route("/admin/fees/history",methods=["GET","POST"])
@admin_required
def fee_payment_history():
    c=db(); sid=request.values.get("student_id",type=int)
    if request.method == "POST":
        try:
            sid=request.form.get("student_id",type=int)
            amount=float(request.form.get("amount", "0") or 0)
            payment_date=request.form.get("payment_date") or datetime.now(TZ).date().isoformat()
            installment_no=request.form.get("installment_no",type=int) or 0
            student=c.execute("SELECT id FROM students WHERE id=?",(sid,)).fetchone() if sid else None
            date.fromisoformat(payment_date)
            if not student or amount <= 0 or installment_no not in (0,1,2,3):
                raise ValueError
            # Standalone receipts are separate from bill numbers and do not alter old bills.
            receipt_prefix=f"NICA/RCPT/{financial_year_code(payment_date)}/"
            last=c.execute("SELECT receipt_no FROM fee_payments WHERE receipt_no LIKE ? ORDER BY id DESC LIMIT 1",(receipt_prefix+"%",)).fetchone()
            try:
                serial=int(last["receipt_no"].rsplit("/",1)[-1])+1 if last else 1
            except (TypeError, ValueError):
                serial=1
            receipt_no=f"{receipt_prefix}{serial:04d}"
            while c.execute("SELECT 1 FROM fee_payments WHERE receipt_no=?",(receipt_no,)).fetchone():
                serial += 1
                receipt_no=f"{receipt_prefix}{serial:04d}"
            note=request.form.get("note", "").strip()
            c.execute("INSERT INTO fee_payments(student_id,bill_id,installment_no,amount,payment_date,receipt_no,note,created_at) VALUES (?,?,?,?,?,?,?,?)",
                      (sid,None,installment_no,amount,payment_date,receipt_no,note,datetime.now(TZ).isoformat()))
            payment_id=c.execute("SELECT last_insert_rowid()").fetchone()[0]
            c.commit(); c.close()
            flash("Payment recorded. Receipt is ready to print.","success")
            return redirect(url_for("view_fee_payment_receipt",payment_id=payment_id))
        except (ValueError,TypeError):
            c.rollback(); flash("Select a student, enter a valid payment date and an amount greater than zero.","error")
    students=c.execute("SELECT id,name,student_code FROM students ORDER BY name").fetchall()
    selected=None; payments=[]; bills=[]; plan=None; total_paid=0
    installment_summary=[]; fee_balance=None
    if sid:
        selected=c.execute("SELECT s.id,s.name,s.student_code,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.id=?",(sid,)).fetchone()
        if selected:
            payments=c.execute("SELECT * FROM fee_payments WHERE student_id=? ORDER BY payment_date DESC,id DESC",(sid,)).fetchall()
            bills=c.execute("SELECT * FROM fee_bills WHERE student_id=? ORDER BY bill_date DESC,id DESC",(sid,)).fetchall()
            plan=c.execute("SELECT * FROM student_fee_plans WHERE student_id=?",(sid,)).fetchone()
            total_paid=sum(float(p["amount"] or 0) for p in payments)
            if plan:
                fee_total=float(plan["total_fee"] or 0)
                fee_balance=max(0.0,fee_total-total_paid)
                for number in (1,2,3):
                    installment_total=float(plan[f"installment{number}"] or 0)
                    installment_paid=sum(float(p["amount"] or 0) for p in payments if int(p["installment_no"] or 0)==number)
                    installment_summary.append({"number":number,"total":installment_total,"paid":installment_paid,"remaining":max(0.0,installment_total-installment_paid)})
    c.close(); return render_template("fee_payment_history.html",students=students,selected=selected,payments=payments,bills=bills,plan=plan,total_paid=total_paid,fee_balance=fee_balance,installment_summary=installment_summary,today=datetime.now(TZ).date().isoformat())

@app.route("/admin/fees/reports")
@admin_required
def fee_collection_reports():
    start=request.args.get("start","").strip(); end=request.args.get("end","").strip()
    sid=request.args.get("student_id",type=int)
    course_id=request.args.get("course_id",type=int); batch_id=request.args.get("batch_id",type=int)
    where=[]; args=[]
    if start:
        try: date.fromisoformat(start); where.append("p.payment_date>=?"); args.append(start)
        except ValueError: start=""
    if end:
        try: date.fromisoformat(end); where.append("p.payment_date<=?"); args.append(end)
        except ValueError: end=""
    if sid: where.append("p.student_id=?"); args.append(sid)
    if course_id: where.append("COALESCE(fp.course_id,s.course_id)=?"); args.append(course_id)
    if batch_id: where.append("COALESCE(fp.batch_id,s.batch_id)=?"); args.append(batch_id)
    sql="""SELECT p.*,s.name,s.student_code,co.name course,ba.name batch
           FROM fee_payments p JOIN students s ON s.id=p.student_id
           LEFT JOIN student_fee_plans fp ON fp.student_id=s.id
           LEFT JOIN courses co ON co.id=COALESCE(fp.course_id,s.course_id)
           LEFT JOIN batches ba ON ba.id=COALESCE(fp.batch_id,s.batch_id)"""
    if where: sql+=" WHERE "+" AND ".join(where)
    sql+=" ORDER BY p.payment_date DESC,p.id DESC"
    c=db(); rows=c.execute(sql,args).fetchall(); total=sum(float(r["amount"] or 0) for r in rows)
    students=c.execute("SELECT id,name,student_code FROM students ORDER BY name").fetchall()
    courses=c.execute("SELECT id,name FROM courses ORDER BY name").fetchall()
    batches=c.execute("SELECT id,name FROM batches ORDER BY name").fetchall()
    daily={}
    for r in rows:
        day=r["payment_date"]
        daily[day]=daily.get(day,0.0)+float(r["amount"] or 0)
    daily_rows=[{"day":day,"total":amount,"count":sum(1 for r in rows if r["payment_date"]==day)} for day,amount in sorted(daily.items(),reverse=True)]
    c.close()
    if request.args.get("export")=="excel":
        wb=Workbook(); ws=wb.active; ws.title="Fee Collection"
        ws.append(["Date","Receipt / Bill No.","Student","Student Code","Course","Batch","Installment","Amount (Rs.)","Note"])
        for r in rows:
            ws.append([r["payment_date"],r["receipt_no"] or "",r["name"],r["student_code"],r["course"] or "",r["batch"] or "",("Installment "+str(r["installment_no"])) if r["installment_no"] else "Unassigned / Existing",float(r["amount"] or 0),r["note"] or ""])
        ws.append([]); ws.append(["TOTAL COLLECTION","", "", "", "", "", "", total])
        for cell in ws[1]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="7352A6")
        ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:I{len(rows)+1}"
        for col in ws.columns:
            letter=get_column_letter(col[0].column); ws.column_dimensions[letter].width=min(max(max(len(str(x.value or "")) for x in col)+2,12),32)
        daily_ws=wb.create_sheet("Daily Summary")
        daily_ws.append(["Payment Date","Number of Payments","Total Collection (Rs.)"])
        for item in daily_rows: daily_ws.append([item["day"],item["count"],item["total"]])
        daily_ws.append(["TOTAL",len(rows),total])
        for cell in daily_ws[1]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="7352A6")
        daily_ws.freeze_panes="A2"; daily_ws.auto_filter.ref=f"A1:C{len(daily_rows)+1}"
        for col in daily_ws.columns:
            letter=get_column_letter(col[0].column); daily_ws.column_dimensions[letter].width=min(max(max(len(str(x.value or "")) for x in col)+2,14),34)
        out=BytesIO(); wb.save(out); out.seek(0)
        return send_file(out,as_attachment=True,download_name="NICA_Fee_Collection_Report.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    return render_template("fee_collection_reports.html",rows=rows,total=total,students=students,courses=courses,batches=batches,daily_rows=daily_rows,start=start,end=end,selected_student=sid,selected_course=course_id,selected_batch=batch_id)

@app.route("/admin/fees/outstanding")
@admin_required
def fee_outstanding_report():
    course_id=request.args.get("course_id",type=int)
    batch_id=request.args.get("batch_id",type=int)
    sql="""SELECT s.id,s.name,s.student_code,co.name course,ba.name batch,
             f.total_fee,COALESCE((SELECT SUM(p.amount) FROM fee_payments p WHERE p.student_id=s.id),0) paid,
             (SELECT b.previous_due+b.subtotal-b.paid FROM fee_bills b WHERE b.student_id=s.id ORDER BY b.id DESC LIMIT 1) legacy_due,
             f.id plan_id
             FROM students s
             LEFT JOIN student_fee_plans f ON f.student_id=s.id
             LEFT JOIN courses co ON co.id=COALESCE(f.course_id,s.course_id)
             LEFT JOIN batches ba ON ba.id=COALESCE(f.batch_id,s.batch_id)
             WHERE s.active=1"""
    args=[]
    if course_id:
        sql += " AND COALESCE(f.course_id,s.course_id)=?"; args.append(course_id)
    if batch_id:
        sql += " AND COALESCE(f.batch_id,s.batch_id)=?"; args.append(batch_id)
    sql += " ORDER BY s.name"
    c=db(); source=c.execute(sql,args).fetchall()
    rows=[]
    for r in source:
        if r["plan_id"]:
            total_fee=float(r["total_fee"] or 0); paid=float(r["paid"] or 0)
            due=max(0,total_fee-paid); fee_basis="Fee Plan"
        else:
            total_fee=0.0; paid=0.0
            due=max(0,float(r["legacy_due"] or 0)); fee_basis="Latest Bill" if r["legacy_due"] is not None else "No Fee Plan / Bill"
        if due>0:
            rows.append({"name":r["name"],"student_code":r["student_code"],"course":r["course"] or "—","batch":r["batch"] or "—","fee_basis":fee_basis,"total_fee":total_fee,"paid":paid,"due":due})
    courses=c.execute("SELECT id,name FROM courses ORDER BY name").fetchall()
    batches=c.execute("SELECT id,name FROM batches ORDER BY name").fetchall()
    c.close()
    total_due=sum(r["due"] for r in rows)
    if request.args.get("export")=="excel":
        wb=Workbook(); ws=wb.active; ws.title="Outstanding Fees"
        ws.append(["Student","Student Code","Course","Batch","Calculation Basis","Course Fee (Rs.)","Paid (Rs.)","Outstanding (Rs.)"])
        for r in rows: ws.append([r["name"],r["student_code"],r["course"],r["batch"],r["fee_basis"],r["total_fee"],r["paid"],r["due"]])
        ws.append([]); ws.append(["TOTAL OUTSTANDING","","","","","","",total_due])
        for cell in ws[1]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="7352A6")
        for col in ws.columns:
            letter=get_column_letter(col[0].column); ws.column_dimensions[letter].width=min(max(max(len(str(x.value or "")) for x in col)+2,12),32)
        ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:H{len(rows)+1}"
        out=BytesIO(); wb.save(out); out.seek(0)
        return send_file(out,as_attachment=True,download_name="NICA_Fee_Outstanding_Report.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    return render_template("fee_outstanding_report.html",rows=rows,total_due=total_due,courses=courses,batches=batches,selected_course=course_id,selected_batch=batch_id)

@app.route("/admin/notices",methods=["GET","POST"])
@admin_required
def notice_management():
    c=db()
    if request.method=="POST":
        action=request.form.get("action","add")
        title=request.form.get("title","").strip()
        body=request.form.get("body","").strip()
        if action=="add":
            if title and body:
                c.execute("INSERT INTO notices(title,body,active,created_at) VALUES (?,?,1,?)",(title,body,datetime.now(TZ).isoformat()))
                c.execute("UPDATE notices SET active=0 WHERE id NOT IN (SELECT MAX(id) FROM notices)")
                c.commit(); flash("Notice saved and set as the default bill notice.","success")
            else: flash("Enter both notice title and notice text.","error")
        elif action=="activate":
            nid=request.form.get("notice_id",type=int)
            c.execute("UPDATE notices SET active=CASE WHEN id=? THEN 1 ELSE 0 END",(nid,)); c.commit()
            flash("Default notice updated.","success")
        elif action=="delete":
            nid=request.form.get("notice_id",type=int)
            c.execute("DELETE FROM notices WHERE id=?",(nid,)); c.commit(); flash("Notice deleted.","success")
        c.close(); return redirect(url_for("notice_management"))
    rows=c.execute("SELECT * FROM notices ORDER BY id DESC").fetchall(); c.close()
    return render_template("notice_management.html",rows=rows)

@app.route("/admin/courses",methods=["GET","POST"])
@admin_required
def courses():
    c=db()
    if request.method=="POST":
        name=request.form.get("name","").strip()
        if name:
            try: c.execute("INSERT INTO courses(name) VALUES (?)",(name,)); c.commit()
            except sqlite3.IntegrityError: flash("Course already exists.","error")
    rows=c.execute("SELECT * FROM courses ORDER BY name").fetchall(); c.close()
    return render_template("courses.html",rows=rows)
@app.route("/admin/courses/delete/<int:i>",methods=["POST"])
@admin_required
def delete_course(i):
    c=db(); c.execute("UPDATE students SET course_id=NULL,batch_id=NULL WHERE course_id=?",(i,)); c.execute("DELETE FROM batches WHERE course_id=?",(i,)); c.execute("DELETE FROM courses WHERE id=?",(i,)); c.commit(); c.close(); return redirect(url_for("courses"))

@app.route("/admin/batches",methods=["GET","POST"])
@admin_required
def batches():
    c=db()
    if request.method=="POST":
        start_date=request.form.get("start_date") or None
        end_date=request.form.get("end_date") or None
        if start_date and end_date and end_date < start_date:
            flash("Expected end date cannot be earlier than the start date.","error")
        else:
            try:
                c.execute("INSERT INTO batches(course_id,name,start_date,end_date) VALUES (?,?,?,?)",(request.form["course_id"],request.form["name"].strip(),start_date,end_date)); c.commit()
            except sqlite3.IntegrityError: flash("That batch already exists for this course.","error")
    rows=c.execute("SELECT b.*,c.name course FROM batches b JOIN courses c ON c.id=b.course_id ORDER BY c.name,b.name").fetchall()
    courses=c.execute("SELECT * FROM courses ORDER BY name").fetchall(); c.close()
    return render_template("batches.html",rows=rows,courses=courses)
@app.route("/admin/batches/delete/<int:i>",methods=["POST"])
@admin_required
def delete_batch(i):
    c=db(); c.execute("UPDATE students SET batch_id=NULL WHERE batch_id=?",(i,)); c.execute("DELETE FROM batches WHERE id=?",(i,)); c.commit(); c.close(); return redirect(url_for("batches"))

@app.route("/admin/students",methods=["GET","POST"])
@admin_required
def students():
    c=db()
    if request.method=="POST":
        code=request.form["student_code"].strip(); name=request.form["name"].strip(); pin=request.form.get("pin","").strip() or "".join(secrets.choice(string.digits) for _ in range(4))
        personal_fields=["first_name","middle_name","last_name","dob","gender","country_of_birth","home_number","mobile_number","work_number","email","address"]
        personal_values=[request.form.get(k,"").strip() for k in personal_fields]
        if not valid_student_pin(pin):
            flash("Student PIN must be exactly 4 digits.", "error")
        else:
            try:
                c.execute("INSERT INTO students(student_code,name,pin_hash,course_id,batch_id,"+",".join(personal_fields)+") VALUES (?,?,?,?,?,"+",".join(["?"]*len(personal_fields))+")",(code,name,generate_password_hash(pin),request.form.get("course_id") or None,request.form.get("batch_id") or None,*personal_values)); c.commit()
                flash(f"Student added. Initial 4-digit PIN: {pin} — record it securely.","success")
            except sqlite3.IntegrityError: flash("Student ID already exists.","error")
    rows=c.execute("SELECT s.*,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id ORDER BY s.student_code").fetchall()
    courses=c.execute("SELECT * FROM courses ORDER BY name").fetchall(); batches=c.execute("SELECT * FROM batches ORDER BY name").fetchall(); c.close()
    return render_template("students.html",rows=rows,courses=courses,batches=batches)

@app.route("/admin/students/export")
@admin_required
def export_students():
    course_id=request.args.get("course_id","").strip()
    batch_id=request.args.get("batch_id","").strip()
    search=request.args.get("q","").strip()
    status=request.args.get("status","").strip()
    profile_info=request.args.get("profile_info","").strip().lower()
    where=[]; params=[]
    if course_id:
        where.append("s.course_id=?"); params.append(course_id)
    if batch_id:
        where.append("s.batch_id=?"); params.append(batch_id)
    if status:
        where.append("LOWER(COALESCE(s.student_status, 'Active'))=?"); params.append(status.lower())
    # Profile completeness is based on the core contact/safeguarding fields shown in Student Management.
    profile_fields=["phone","mobile_number","email","address","guardian_name","guardian_phone","emergency_phone","dob","admission_date"]
    if profile_info == "missing":
        where.append("("+" OR ".join([f"TRIM(COALESCE(s.{field},''))=''" for field in profile_fields])+")")
    elif profile_info == "complete":
        where.append("("+" AND ".join([f"TRIM(COALESCE(s.{field},''))<>''" for field in profile_fields])+")")
    if search:
        where.append("(LOWER(s.student_code) LIKE ? OR LOWER(s.name) LIKE ?)")
        term="%"+search.lower()+"%"; params.extend([term,term])
    sql="SELECT s.student_code,s.name,co.name AS course,ba.name AS batch,s.first_name,s.middle_name,s.last_name,s.dob,s.gender,s.country_of_birth,s.home_number,s.mobile_number,s.work_number,s.phone,s.email,s.address,s.guardian_name,s.guardian_phone,s.emergency_phone,s.admission_date,COALESCE(s.student_status,'Active') AS student_status FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id"
    if where: sql += " WHERE "+" AND ".join(where)
    sql += " ORDER BY s.student_code COLLATE NOCASE"
    c=db(); rows=c.execute(sql,params).fetchall(); c.close()
    wb=Workbook(); ws=wb.active; ws.title="Student Register"
    headers=["No.","Student ID","Student Name","Course","Batch","First Name","Middle Name","Last Name","Date of Birth","Gender","Country of Birth","Home Number","Mobile Number","Work Number","Other Phone","Email","Home Address","Guardian Name","Guardian Phone","Emergency Phone","Admission Date","Status"]
    ws.append(["NICA — COMPREHENSIVE STUDENT REGISTER"]); ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    ws["A1"].font=Font(bold=True,size=15,color="FFFFFF"); ws["A1"].fill=PatternFill("solid",fgColor="7352A6"); ws["A1"].alignment=Alignment(horizontal="center")
    ws.append(headers)
    for cell in ws[2]:
        cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="8B70B8"); cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    for idx,row in enumerate(rows,1):
        ws.append([idx,row["student_code"],row["name"],row["course"] or "",row["batch"] or "",row["first_name"] or "",row["middle_name"] or "",row["last_name"] or "",row["dob"] or "",row["gender"] or "",row["country_of_birth"] or "",row["home_number"] or "",row["mobile_number"] or "",row["work_number"] or "",row["phone"] or "",row["email"] or "",row["address"] or "",row["guardian_name"] or "",row["guardian_phone"] or "",row["emergency_phone"] or "",row["admission_date"] or "",row["student_status"] or "Active"])
    ws.freeze_panes="A3"; ws.auto_filter.ref=f"A2:V{max(2,ws.max_row)}"
    widths=[8,18,28,25,22,18,18,18,16,14,20,16,18,18,18,30,36,24,20,20,18,15]
    for idx,width in enumerate(widths,1): ws.column_dimensions[get_column_letter(idx)].width=width
    ws.row_dimensions[2].height=34
    for row_cells in ws.iter_rows(min_row=3):
        for cell in row_cells:
            cell.alignment=Alignment(vertical="top",wrap_text=(cell.column==17))
    ws.sheet_view.showGridLines=False
    output=BytesIO(); wb.save(output); output.seek(0)
    return send_file(output,as_attachment=True,download_name="NICA_Student_Register.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/admin/students/<int:i>/edit",methods=["GET","POST"])
@admin_required
def edit_student(i):
    c=db()
    student=c.execute("SELECT * FROM students WHERE id=?",(i,)).fetchone()
    if not student:
        c.close(); abort(404)
    if request.method=="POST":
        code=request.form.get("student_code","").strip()
        name=request.form.get("name","").strip()
        course_id=request.form.get("course_id") or None
        batch_id=request.form.get("batch_id") or None
        pin=request.form.get("pin","").strip()
        if not code or not name:
            flash("Student ID and student name are required.","error")
        elif pin and not valid_student_pin(pin):
            flash("New student PIN must be exactly 4 digits.","error")
        else:
            try:
                if pin:
                    c.execute("UPDATE students SET student_code=?,name=?,course_id=?,batch_id=?,pin_hash=? WHERE id=?",
                              (code,name,course_id,batch_id,generate_password_hash(pin),i))
                else:
                    c.execute("UPDATE students SET student_code=?,name=?,course_id=?,batch_id=? WHERE id=?",
                              (code,name,course_id,batch_id,i))
                c.commit(); c.close()
                flash("Student details updated successfully.","success")
                return redirect(url_for("students"))
            except sqlite3.IntegrityError:
                flash("That Student ID is already used by another student.","error")
    courses=c.execute("SELECT * FROM courses ORDER BY name").fetchall()
    batches=c.execute("SELECT * FROM batches ORDER BY name").fetchall()
    c.close()
    return render_template("student_edit.html",student=student,courses=courses,batches=batches)

@app.route("/admin/students/<int:i>/delete",methods=["POST"])
@admin_required
def delete_student(i):
    c=db()
    student=c.execute("SELECT student_code,name FROM students WHERE id=?",(i,)).fetchone()
    if not student:
        c.close(); abort(404)
    # Remove private uploaded files and related records with the student.
    docs=c.execute("SELECT stored_name FROM student_documents WHERE student_id=?",(i,)).fetchall()
    for doc in docs:
        try: os.remove(os.path.join(UPLOAD_DIR,doc["stored_name"]))
        except (OSError,NameError): pass
    c.execute("DELETE FROM attendance_changes WHERE student_id=?",(i,))
    c.execute("DELETE FROM student_documents WHERE student_id=?",(i,))
    c.execute("DELETE FROM student_results WHERE student_id=?",(i,))
    c.execute("DELETE FROM attendance WHERE student_id=?",(i,))
    c.execute("DELETE FROM students WHERE id=?",(i,))
    c.commit(); c.close()
    flash(f"Student {student['student_code']} — {student['name']} and their attendance history were deleted.","success")
    return redirect(url_for("students"))

@app.route("/admin/students/<int:i>/assign",methods=["POST"])
@admin_required
def assign_student(i):
    c=db(); c.execute("UPDATE students SET course_id=?,batch_id=? WHERE id=?",(request.form.get("course_id") or None,request.form.get("batch_id") or None,i)); c.commit(); c.close(); return redirect(url_for("students"))
@app.route("/admin/students/<int:i>/pin",methods=["POST"])
@admin_required
def reset_pin(i):
    pin="".join(secrets.choice(string.digits) for _ in range(4))
    c=db(); c.execute("UPDATE students SET pin_hash=? WHERE id=?",(generate_password_hash(pin),i)); c.commit(); c.close()
    flash(f"New 4-digit PIN for student: {pin} — record it securely.","success"); return redirect(url_for("students"))

@app.route("/admin/settings",methods=["GET","POST"])
@admin_required
def settings():
    # Institute profile values are stored in the existing settings table.
    institute_keys = ("institute_name", "institute_address", "institute_phone", "institute_email")
    if request.method == "POST":
        form = request.form
        errors = []

        # Validate the password now, but never save it until every setting passes.
        new_password = form.get("new_password", "")
        if new_password and len(new_password) < 10:
            errors.append("Use at least 10 characters for the admin password.")

        attendance_open = form.get("attendance_open", "06:30")
        present_before = form.get("present_before", "07:30")
        late_until = form.get("late_until", "08:00")
        attendance_close = form.get("attendance_close", "08:00")
        try:
            open_value = time.fromisoformat(attendance_open)
            present_value = time.fromisoformat(present_before)
            late_value = time.fromisoformat(late_until)
            close_value = time.fromisoformat(attendance_close)
            if not (open_value < present_value < late_value <= close_value):
                errors.append("Set times in order: Opening < Present cutoff < Late cutoff ≤ Closing.")
        except ValueError:
            errors.append("Enter valid attendance times.")

        allowed_networks = form.get("allowed_networks", "").strip()
        entries = [x.strip() for x in allowed_networks.split(",") if x.strip()]
        if not entries:
            errors.append("Enter at least one approved NICA network. Student check-in restriction cannot be disabled.")
        else:
            for entry in entries:
                try:
                    ipaddress.ip_network(entry, strict=False)
                except ValueError:
                    errors.append("Invalid IP network: " + entry)
                    break

        if errors:
            for message in errors:
                flash(message, "error")
        else:
            # Apply the complete validated form as one SQLite transaction.
            c = db()
            try:
                updates = {
                    "network_enabled": "1",
                    "allowed_networks": allowed_networks,
                    "attendance_open": attendance_open,
                    "present_before": present_before,
                    "late_until": late_until,
                    "attendance_close": attendance_close,
                }
                updates.update({key: form.get(key, "").strip() for key in institute_keys})
                if new_password:
                    updates["admin_hash"] = generate_password_hash(new_password)
                for key, value in updates.items():
                    c.execute(
                        "INSERT INTO settings(key,value) VALUES (?,?) "
                        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                        (key, value),
                    )
                c.commit()
            except Exception:
                c.rollback()
                raise
            finally:
                c.close()
            if new_password:
                flash("Admin password updated.", "success")
            flash("System settings saved successfully.", "success")

    values = {key: setting(key) for key in institute_keys}
    return render_template(
        "settings.html",
        network_enabled=setting("network_enabled"),
        allowed_networks=setting("allowed_networks"),
        attendance_open=setting("attendance_open") or "06:30",
        present_before=setting("present_before"),
        late_until=setting("late_until"),
        attendance_close=setting("attendance_close") or "08:00",
        **values
    )


@app.route("/admin/reports")
@admin_required
def attendance_reports():
    kind=request.args.get("type","daily").lower()
    if kind not in ("daily","monthly","yearly"): kind="daily"
    today=datetime.now(TZ).date()
    day_value=request.args.get("day",today.isoformat())
    month_value=request.args.get("month",today.strftime("%Y-%m"))
    year_value=request.args.get("year",str(today.year))
    try: selected_day=date.fromisoformat(day_value)
    except ValueError: selected_day=today; day_value=today.isoformat()
    try:
        yy,mm=map(int,month_value.split("-")); calendar.monthrange(yy,mm)
    except Exception: yy,mm=today.year,today.month; month_value=today.strftime("%Y-%m")
    try: yy_year=int(year_value); assert 2000 <= yy_year <= 2100
    except Exception: yy_year=today.year; year_value=str(today.year)
    course_id=request.args.get("course_id","")
    batch_id=request.args.get("batch_id","")
    c=db()
    courses=c.execute("SELECT * FROM courses ORDER BY name").fetchall()
    batches=c.execute("SELECT * FROM batches WHERE (?='' OR course_id=?) ORDER BY name",(course_id,course_id)).fetchall()
    where=["s.active=1"]; args=[]
    if course_id:
        where.append("s.course_id=?"); args.append(course_id)
    if batch_id:
        where.append("s.batch_id=?"); args.append(batch_id)
    students=c.execute("SELECT s.*,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE "+" AND ".join(where)+" ORDER BY co.name,ba.name,s.student_code",args).fetchall()
    if kind=="daily": start=end=selected_day.isoformat()
    elif kind=="monthly": start=date(yy,mm,1).isoformat(); end=date(yy,mm,calendar.monthrange(yy,mm)[1]).isoformat()
    else: start=date(yy_year,1,1).isoformat(); end=date(yy_year,12,31).isoformat()
    att=c.execute("SELECT a.student_id,a.day,a.status FROM attendance a JOIN students s ON s.id=a.student_id WHERE a.day BETWEEN ? AND ?",(start,end)).fetchall()
    holidays={r["day"]:r["title"] or "Holiday" for r in c.execute("SELECT day,title FROM holidays WHERE day BETWEEN ? AND ?",(start,end))}
    c.close()
    student_ids={r["id"] for r in students}
    amap={(r["student_id"],r["day"]):r["status"] for r in att if r["student_id"] in student_ids}
    records=[]
    for st in students:
        statuses=[v for (sid,_),v in amap.items() if sid==st["id"]]
        counts={k:statuses.count(k) for k in ("P","L","A","E","S")}
        recorded=sum(counts.values()); attended=counts["P"]+counts["L"]
        denominator=counts["P"]+counts["L"]+counts["A"]
        if kind=="monthly":
            days_in_view=[date(yy,mm,d) for d in range(1,calendar.monthrange(yy,mm)[1]+1)]
        elif kind=="yearly":
            days_in_view=[date(yy_year,1,1)+timedelta(days=i) for i in range((date(yy_year+1,1,1)-date(yy_year,1,1)).days)]
        else:
            days_in_view=[]
        day_statuses={d.isoformat():amap.get((st["id"],d.isoformat()),"") for d in days_in_view}
        records.append({"student":st,"counts":counts,"recorded":recorded,"attended":attended,"percent":(attended/denominator*100 if denominator else 0),"status":amap.get((st["id"],selected_day.isoformat()),""),"day_statuses":day_statuses})
    daily_summary={k:sum(1 for r in records if r["status"]==k) for k in ("P","L","A","E","S")}
    month_days=[{"number":d,"date":date(yy,mm,d),"is_class_day":date(yy,mm,d).weekday()!=5 and date(yy,mm,d).isoformat() not in holidays,"holiday":holidays.get(date(yy,mm,d).isoformat(),"")} for d in range(1,calendar.monthrange(yy,mm)[1]+1)] if kind=="monthly" else []
    year_days=[]
    if kind=="yearly":
        year_start=date(yy_year,1,1)
        year_days=[{"number":(year_start+timedelta(days=i)).day,"date":year_start+timedelta(days=i),"is_class_day":(year_start+timedelta(days=i)).weekday()!=5 and (year_start+timedelta(days=i)).isoformat() not in holidays,"holiday":holidays.get((year_start+timedelta(days=i)).isoformat(),"")} for i in range((date(yy_year+1,1,1)-year_start).days)]
    return render_template("reports.html",kind=kind,courses=courses,batches=batches,records=records,
        course_id=course_id,batch_id=batch_id,day_value=day_value,month_value=month_value,year_value=year_value,
        daily_summary=daily_summary,holidays=holidays,selected_day=selected_day,month_days=month_days,year_days=year_days)

@app.route("/admin/reports/export")
@admin_required
def export_report():
    kind=request.args.get("type","monthly").lower()
    if kind not in ("daily","monthly","yearly"): abort(400)
    course_id=request.args.get("course_id",""); batch_id=request.args.get("batch_id","")
    today=datetime.now(TZ).date()
    try: day_value=date.fromisoformat(request.args.get("day",today.isoformat()))
    except ValueError: day_value=today
    try: yy,mm=map(int,request.args.get("month",today.strftime("%Y-%m")).split("-")); calendar.monthrange(yy,mm)
    except Exception: yy,mm=today.year,today.month
    try: year=int(request.args.get("year",str(today.year))); assert 2000<=year<=2100
    except Exception: year=today.year
    c=db(); where=["s.active=1"]; args=[]
    if course_id: where.append("s.course_id=?"); args.append(course_id)
    if batch_id: where.append("s.batch_id=?"); args.append(batch_id)
    students=c.execute("SELECT s.*,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE "+" AND ".join(where)+" ORDER BY co.name,ba.name,s.student_code",args).fetchall()
    courses={str(r["id"]):r["name"] for r in c.execute("SELECT id,name FROM courses")}; batches={str(r["id"]):r["name"] for r in c.execute("SELECT id,name FROM batches")}
    if kind=="daily": start=end=day_value.isoformat()
    elif kind=="monthly": start=date(yy,mm,1).isoformat(); end=date(yy,mm,calendar.monthrange(yy,mm)[1]).isoformat()
    else: start=date(year,1,1).isoformat(); end=date(year,12,31).isoformat()
    att=c.execute("SELECT student_id,day,status FROM attendance WHERE day BETWEEN ? AND ?",(start,end)).fetchall()
    holidays={r["day"] for r in c.execute("SELECT day FROM holidays WHERE day BETWEEN ? AND ?",(start,end))}; c.close()
    amap={(r["student_id"],r["day"]):r["status"] for r in att}
    wb=Workbook(); ws=wb.active
    course_name=courses.get(course_id,"All courses"); batch_name=batches.get(batch_id,"All batches")
    def style_header(sheet,row,first,last):
        for col in range(first,last+1):
            cell=sheet.cell(row,col); cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="7656A8"); cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    def add_month_sheet(sheet,y,m):
        nd=calendar.monthrange(y,m)[1]; sheet.title=calendar.month_abbr[m]+" "+str(y)
        lastcol=3+nd+8
        sheet.merge_cells(start_row=1,start_column=1,end_row=1,end_column=lastcol)
        sheet.cell(1,1,f"Attendance Register – {calendar.month_name[m]} {y}").font=Font(bold=True,size=16)
        sheet.merge_cells(start_row=2,start_column=1,end_row=2,end_column=lastcol)
        sheet.cell(2,1,f"Nepal Institute of Culinary Arts | {course_name} | {batch_name}").font=Font(bold=True)
        sheet.cell(3,1,"Class days this month:"); sheet.cell(3,3,sum(1 for d in range(1,nd+1) if date(y,m,d).weekday()!=5 and date(y,m,d).isoformat() not in holidays))
        sheet.cell(3,4,"Codes: P = Present | L = Late | A = Absent | E = Excused | S = Sick | grey = no class")
        headers=["No.","Student ID","Student Name"]+[str(d) for d in range(1,nd+1)]+["Present","Late","Absent","Excused","Sick","Days Recorded","Days Attended","Attendance %"]
        # Keep the familiar register's three header rows: class-day flag, weekday, then date.
        sheet.cell(4,3,"Class day? (1 = yes, 0 = no class)")
        sheet.cell(5,3,"Weekday")
        for d in range(1,nd+1):
            col=3+d; dt=date(y,m,d); active=dt.weekday()!=5 and dt.isoformat() not in holidays
            sheet.cell(4,col,1 if active else 0); sheet.cell(5,col,dt.strftime("%a")); sheet.cell(6,col,dt); sheet.cell(6,col).number_format="d-mmm"
            if not active:
                for rr in (4,5,6): sheet.cell(rr,col).fill=PatternFill("solid",fgColor="D9D9D9")
        for i,h in enumerate(["No.","Student ID","Student Name"],1): sheet.cell(6,i,h)
        firstdaycol=4; summary_start=firstdaycol+nd
        for j,h in enumerate(["Present","Late","Absent","Excused","Sick","Days Recorded","Days Attended","Attendance %"],summary_start): sheet.cell(6,j,h)
        style_header(sheet,6,1,lastcol)
        for i,st in enumerate(students,7):
            sheet.cell(i,1,i-6); sheet.cell(i,2,st["student_code"]); sheet.cell(i,3,st["name"])
            vals=[]
            for d in range(1,nd+1):
                dt=date(y,m,d).isoformat(); v="" if dt in holidays or date(y,m,d).weekday()==5 else amap.get((st["id"],dt),"")
                vals.append(v); cell=sheet.cell(i,firstdaycol+d-1,v)
                if date(y,m,d).weekday()==5 or dt in holidays: cell.fill=PatternFill("solid",fgColor="D9D9D9")
            cs={k:vals.count(k) for k in ("P","L","A","E","S")}; rec=sum(cs.values()); attn=cs["P"]+cs["L"]
            denominator=cs["P"]+cs["L"]+cs["A"]
            out=[cs["P"],cs["L"],cs["A"],cs["E"],cs["S"],rec,attn,(attn/denominator if denominator else 0)]
            for j,v in enumerate(out,summary_start): sheet.cell(i,j,v)
            sheet.cell(i,lastcol).number_format="0.0%"
        bottom=6+len(students)
        for label,rownum in [("Present on day (P + L)",bottom+2),("Away on day (A + E + S)",bottom+3),("Daily attendance %",bottom+4)]: sheet.cell(rownum,3,label)
        for d in range(1,nd+1):
            col=firstdaycol+d-1; letter=get_column_letter(col)
            vals=[sheet.cell(r,col).value for r in range(7,bottom+1)]
            sheet.cell(bottom+2,col,sum(1 for x in vals if x in ("P","L")))
            sheet.cell(bottom+3,col,sum(1 for x in vals if x in ("A","E","S")))
            total=sheet.cell(bottom+2,col).value+sheet.cell(bottom+3,col).value
            sheet.cell(bottom+4,col,(sheet.cell(bottom+2,col).value/total if total else None))
            sheet.cell(bottom+4,col).number_format="0.0%"
        for rownum in range(7,bottom+5):
            for cell in sheet[rownum]: cell.alignment=Alignment(horizontal="center",vertical="center")
        for col in range(1,lastcol+1): sheet.column_dimensions[get_column_letter(col)].width=11
        sheet.column_dimensions["C"].width=24; sheet.freeze_panes="D7"; sheet.sheet_view.showGridLines=False
        sheet.merge_cells(start_row=bottom+6,start_column=1,end_row=bottom+6,end_column=min(lastcol,8)); sheet.cell(bottom+6,1,"Trainer signature: ____________________________     Date: ________________")
        sheet.merge_cells(start_row=bottom+8,start_column=1,end_row=bottom+8,end_column=min(lastcol,8)); sheet.cell(bottom+8,1,"Reviewed by (course coordinator): ____________________________     Date: ________________")
    if kind=="daily":
        ws.title="Daily Attendance"; ws.append([f"Daily Attendance – {day_value.strftime('%d %B %Y')}"]); ws.append(["Nepal Institute of Culinary Arts",course_name,batch_name]); ws.append(["No.","Student ID","Student Name","Course","Batch","Status"]); style_header(ws,3,1,6)
        for i,st in enumerate(students,1): ws.append([i,st["student_code"],st["name"],st["course"] or "",st["batch"] or "",amap.get((st["id"],day_value.isoformat()),"")])
        for col,w in enumerate([8,16,26,32,18,12],1): ws.column_dimensions[get_column_letter(col)].width=w
    elif kind=="monthly": add_month_sheet(ws,yy,mm)
    else:
        # Yearly workbook: one Excel file with 12 monthly-format tabs
        # named Sheet 1 through Sheet 12, in calendar order.
        add_month_sheet(ws,year,1)
        ws.title="Sheet 1"
        for m in range(2,13):
            sh=wb.create_sheet(f"Sheet {m}")
            add_month_sheet(sh,year,m)
            sh.title=f"Sheet {m}"
    ws.sheet_view.showGridLines=False
    output=BytesIO(); wb.save(output); output.seek(0)
    suffix=day_value.isoformat() if kind=="daily" else (f"{yy}-{mm:02d}" if kind=="monthly" else str(year))
    return send_file(output,as_attachment=True,download_name=f"NICA_{kind.title()}_Attendance_{suffix}.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/admin/import", methods=["GET", "POST"])
@admin_required
def import_excel():
    if request.method == "POST":
        action=request.form.get("action","preview")
        if action == "commit":
            token=session.get("pending_attendance_token")
            pending_path=os.path.join(ROOT,".attendance_import_"+str(token)+".json") if token else ""
            if not token or not os.path.isfile(pending_path):
                flash("The import preview expired. Please upload the Excel file again.","error")
                return redirect(url_for("import_excel"))
            with open(pending_path,"r",encoding="utf-8") as f:
                pending=json.load(f)
            c=db()
            inserted=0
            duplicates=0
            unknown=0
            for item in pending:
                student=c.execute("SELECT id FROM students WHERE student_code=? AND active=1",(item["student_code"],)).fetchone()
                if not student:
                    unknown += 1
                    continue
                cur=c.execute(
                    "INSERT OR IGNORE INTO attendance(student_id,day,status,marked_at) VALUES (?,?,?,?)",
                    (student["id"],item["day"],item["status"],None)
                )
                if cur.rowcount:
                    inserted += 1
                else:
                    duplicates += 1
            c.commit()
            c.close()
            try:
                os.remove(pending_path)
            except OSError:
                pass
            session.pop("pending_attendance_token",None)
            session.pop("pending_attendance_summary",None)
            flash(f"Import finished: {inserted} attendance records added, {duplicates} duplicates skipped, {unknown} records skipped because the Student ID was not found.","success")
            return redirect(url_for("import_excel"))

        file=request.files.get("excel_file")
        if not file or not file.filename:
            flash("Choose an Excel .xlsx file first.","error")
            return redirect(url_for("import_excel"))
        if not file.filename.lower().endswith(".xlsx"):
            flash("Please upload an .xlsx Excel workbook.","error")
            return redirect(url_for("import_excel"))
        try:
            from openpyxl import load_workbook
            wb=load_workbook(BytesIO(file.read()),read_only=True,data_only=True)
            ws=wb.active
            rows=list(ws.iter_rows(values_only=True))
            header_idx=None
            id_col=None
            name_col=None
            for ri,row in enumerate(rows[:15]):
                normalized=[str(v).strip().lower() if v is not None else "" for v in row]
                for ci,val in enumerate(normalized):
                    if val in ("student id","student code","studentid","id"):
                        header_idx=ri
                        id_col=ci
                        break
                if header_idx is not None:
                    break
            if header_idx is None:
                raise ValueError("Could not find a 'Student ID' column in the first 15 rows.")
            header=rows[header_idx]
            for ci,v in enumerate(header):
                if str(v or "").strip().lower() in ("student name","name"):
                    name_col=ci
            title_text=" ".join(str(v) for row in rows[:header_idx+1] for v in row if v is not None)
            month_match=re.search(r"(January|February|March|April|May|June|July|August|September|October|November|December)\s+(20\d{2})",title_text,re.I)
            month_year=None
            if month_match:
                month_year=(list(calendar.month_name).index(month_match.group(1).title()),int(month_match.group(2)))
            date_cols=[]
            for ci,v in enumerate(header):
                if ci in (id_col,name_col):
                    continue
                if hasattr(v,"year") and hasattr(v,"month") and hasattr(v,"day"):
                    date_cols.append((ci,v.date().isoformat() if hasattr(v,"date") else v.isoformat()[:10]))
                elif month_year and str(v or "").strip().isdigit() and 1<=int(str(v).strip())<=31:
                    mm,yy=month_year
                    if int(str(v).strip())<=calendar.monthrange(yy,mm)[1]:
                        date_cols.append((ci,date(yy,mm,int(str(v).strip())).isoformat()))
            if not date_cols:
                raise ValueError("No attendance date columns found. The workbook should have day numbers (1–31) and a month/year title, such as 'Attendance Register – August 2026'.")
            valid_status={"P","L","A","E","S"}
            pending=[]
            seen=set()
            for row in rows[header_idx+1:]:
                if id_col>=len(row) or row[id_col] is None:
                    continue
                student_code=str(row[id_col]).strip()
                if not student_code or student_code.lower() in ("none","student id"):
                    continue
                for ci,day_value in date_cols:
                    if ci>=len(row) or row[ci] is None:
                        continue
                    status=str(row[ci]).strip().upper()
                    if status in valid_status:
                        key=(student_code,day_value)
                        if key not in seen:
                            seen.add(key)
                            pending.append({"student_code":student_code,"day":day_value,"status":status})
            if not pending:
                raise ValueError("No valid attendance cells found. Use P, L, A, E or S in the date columns.")
            c=db()
            known={r["student_code"] for r in c.execute("SELECT student_code FROM students WHERE active=1")}
            c.close()
            matched=sum(1 for item in pending if item["student_code"] in known)
            missing=len(pending)-matched
            old_token=session.get("pending_attendance_token")
            if old_token:
                try:
                    os.remove(os.path.join(ROOT,".attendance_import_"+str(old_token)+".json"))
                except OSError:
                    pass
            token=secrets.token_urlsafe(18)
            with open(os.path.join(ROOT,".attendance_import_"+token+".json"),"w",encoding="utf-8") as f:
                json.dump(pending,f)
            session["pending_attendance_token"]=token
            detected_months=sorted({item["day"][:7] for item in pending})
            if month_year:
                period_label=f"{calendar.month_name[month_year[0]]} {month_year[1]}"
            elif len(detected_months)==1:
                det_y,det_m=map(int,detected_months[0].split("-"))
                period_label=f"{calendar.month_name[det_m]} {det_y}"
            elif detected_months:
                period_label=f"{detected_months[0]} to {detected_months[-1]}"
            else:
                period_label="Detected dates"
            session["pending_attendance_summary"]={
                "total":len(pending),
                "matched":matched,
                "missing":missing,
                "month":period_label
            }
            flash("Excel file read successfully. Review the summary below, then confirm the import.","success")
        except Exception as e:
            flash(f"Could not read this workbook: {e}","error")
            return redirect(url_for("import_excel"))
    return render_template("import.html",summary=session.get("pending_attendance_summary"))

@app.route("/admin/export")
@admin_required
def export():
    month=request.args.get("month",datetime.now(TZ).strftime("%Y-%m"))
    y,m=map(int,month.split("-"))
    import calendar
    ndays=calendar.monthrange(y,m)[1]
    c=db()
    students=c.execute("SELECT s.*,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE active=1 ORDER BY co.name,ba.name,s.student_code").fetchall()
    att=c.execute("SELECT a.*,s.id sid FROM attendance a JOIN students s ON s.id=a.student_id WHERE substr(day,1,7)=?",(month,)).fetchall()
    hol={r["day"] for r in c.execute("SELECT day FROM holidays WHERE substr(day,1,7)=?",(month,))}
    c.close(); amap={(r["sid"],r["day"]):r["status"] for r in att}
    wb=Workbook(); ws=wb.active; ws.title="Attendance Register"
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ndays+12)
    ws.cell(1,1,f"Attendance Register – {calendar.month_name[m]} {y}").font=Font(bold=True,size=16)
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=ndays+12)
    ws.cell(2,1,"Nepal Institute of Culinary Arts | Course-wise and batch-wise attendance").font=Font(bold=True)
    headers=["No.","Student ID","Student Name","Course","Batch"]+[str(d) for d in range(1,ndays+1)]+["Present","Late","Absent","Excused","Sick","Days recorded","Days attended","Attendance %"]
    ws.append(headers)
    start=4
    for idx,s in enumerate(students,1):
        row=[idx,s["student_code"],s["name"],s["course"] or "",s["batch"] or ""]
        vals=[]
        for d in range(1,ndays+1):
            day=date(y,m,d).isoformat()
            vals.append("" if day in hol else amap.get((s["id"],day),""))
        row+=vals
        p=vals.count("P"); l=vals.count("L"); a=vals.count("A"); e=vals.count("E"); sick=vals.count("S")
        recorded=p+l+a+e+sick; attended=p+l
        row += [p,l,a,e,sick,recorded,attended,(attended/recorded if recorded else 0)]
        ws.append(row)
    last=ws.max_row
    for col in range(1,ws.max_column+1):
        cell=ws.cell(3,col); cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="24476B"); cell.alignment=Alignment(horizontal="center")
    for row in ws.iter_rows(min_row=4):
        for cell in row:
            cell.alignment=Alignment(horizontal="center")
            cell.border=Border(bottom=Side(style="hair",color="BBBBBB"))
        row[-1].number_format="0.0%"
    for col in range(1,ws.max_column+1): ws.column_dimensions[get_column_letter(col)].width=13
    ws.column_dimensions["C"].width=24; ws.column_dimensions["D"].width=30
    ws.freeze_panes="F4"; ws.auto_filter.ref=f"A3:{get_column_letter(ws.max_column)}{last}"
    ws.sheet_view.showGridLines=False
    path=os.path.join(ROOT,"attendance_export.xlsx"); wb.save(path)
    return send_file(path,as_attachment=True,download_name=f"NICA_Attendance_{month}.xlsx")

# ---------------- Additional attendance, student portal and database protection ----------------
UPLOAD_DIR=os.path.join(ROOT,"student_uploads")
RECIPE_DIR=os.path.join(ROOT,"recipe_uploads")
BACKUP_DIR=os.path.join(ROOT,"database_backups")
os.makedirs(UPLOAD_DIR,exist_ok=True); os.makedirs(RECIPE_DIR,exist_ok=True); os.makedirs(BACKUP_DIR,exist_ok=True)
ALLOWED_UPLOAD_EXT={"pdf","png","jpg","jpeg","webp","heic","heif","doc","docx","xls","xlsx","ppt","pptx","odt","ods","odp","rtf","txt","csv"}
BULK_STAGING_DIR=os.path.join(ROOT,"bulk_upload_staging")
os.makedirs(BULK_STAGING_DIR,exist_ok=True)

def create_db_backup():
    """Create a consistent full backup: SQLite database plus private student uploads."""
    stamp=datetime.now(TZ).strftime("%Y%m%d_%H%M%S")
    archive=os.path.join(BACKUP_DIR,f"nica_backup_{stamp}.zip")
    temp_db=os.path.join(BACKUP_DIR,".backup_snapshot_"+secrets.token_hex(6)+".db")
    src=sqlite3.connect(DB); out=sqlite3.connect(temp_db)
    try: src.backup(out)
    finally: out.close(); src.close()
    try:
        with zipfile.ZipFile(archive,"w",zipfile.ZIP_DEFLATED) as z:
            z.write(temp_db,"nica.db")
            for upload_folder in (UPLOAD_DIR, RECIPE_DIR):
                if os.path.isdir(upload_folder):
                    for root,dirs,files in os.walk(upload_folder):
                        for name in files:
                            path=os.path.join(root,name); z.write(path,os.path.relpath(path,ROOT))
    finally:
        try: os.remove(temp_db)
        except OSError: pass
    return archive

# Create one automatic daily backup when the application first starts each day.
try:
    today_key=datetime.now(TZ).date().isoformat()
    if setting("last_auto_backup") != today_key:
        create_db_backup(); set_setting("last_auto_backup",today_key)
except Exception as backup_error:
    print("Automatic database backup warning:", backup_error)

@app.before_request
def ensure_daily_backup():
    try:
        day_key=datetime.now(TZ).date().isoformat()
        if setting("last_auto_backup") != day_key:
            create_db_backup(); set_setting("last_auto_backup",day_key)
    except Exception as backup_error:
        print("Daily backup warning:", backup_error)

@app.route("/admin/attendance/manual",methods=["GET","POST"])
@admin_required
def manual_attendance():
    c=db()
    students=c.execute("SELECT s.id,s.student_code,s.name,s.active,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.active=1 ORDER BY s.name").fetchall()
    if request.method=="POST":
        sid=request.form.get("student_id",type=int); day_value=request.form.get("day",""); status=request.form.get("status","").upper()
        try: date.fromisoformat(day_value)
        except ValueError: day_value=""
        if not sid or not day_value or status not in ("P","L","A","E","S"):
            flash("Choose a student, valid date and status.","error")
        else:
            try:
                c.execute("INSERT INTO attendance(student_id,day,status,marked_at) VALUES (?,?,?,?)",(sid,day_value,status,datetime.now(TZ).isoformat()))
                c.commit(); flash("Attendance added successfully.","success")
            except sqlite3.IntegrityError:
                flash("Attendance already exists for this student and date. Edit the existing record instead.","error")
        c.close(); return redirect(url_for("manual_attendance"))
    rows=c.execute("SELECT a.id,a.day,a.status,s.student_code,s.name FROM attendance a JOIN students s ON s.id=a.student_id ORDER BY a.day DESC,a.id DESC LIMIT 250").fetchall()
    c.close(); return render_template("manual_attendance.html",students=students,rows=rows,today=datetime.now(TZ).date().isoformat())

@app.route("/admin/attendance/<int:record_id>/edit",methods=["GET","POST"])
@admin_required
def edit_attendance(record_id):
    c=db(); row=c.execute("SELECT a.*,s.student_code,s.name FROM attendance a JOIN students s ON s.id=a.student_id WHERE a.id=?",(record_id,)).fetchone()
    if not row: c.close(); abort(404)
    if request.method=="POST":
        new_day=request.form.get("day",""); new_status=request.form.get("status","").upper()
        try: date.fromisoformat(new_day)
        except ValueError: new_day=""
        if not new_day or new_status not in ("P","L","A","E","S"):
            flash("Enter a valid date and status.","error")
        else:
            try:
                c.execute("UPDATE attendance SET day=?,status=? WHERE id=?",(new_day,new_status,record_id))
                c.execute("INSERT INTO attendance_changes(attendance_id,student_id,old_day,new_day,old_status,new_status,changed_at,changed_by) VALUES (?,?,?,?,?,?,?,?)",(record_id,row["student_id"],row["day"],new_day,row["status"],new_status,datetime.now(TZ).isoformat(),"Admin"))
                c.commit(); c.close(); flash("Attendance updated. The correction was recorded in history.","success"); return redirect(url_for("manual_attendance"))
            except sqlite3.IntegrityError: flash("This student already has an attendance record on that date.","error")
    c.close(); return render_template("edit_attendance.html",row=row)

@app.route("/admin/attendance/history")
@admin_required
def attendance_history():
    c=db(); rows=c.execute("SELECT h.*,s.student_code,s.name FROM attendance_changes h JOIN students s ON s.id=h.student_id ORDER BY h.id DESC LIMIT 500").fetchall(); c.close()
    return render_template("attendance_history.html",rows=rows)

@app.route("/admin/courses/<int:i>/edit",methods=["GET","POST"])
@admin_required
def edit_course(i):
    c=db(); row=c.execute("SELECT * FROM courses WHERE id=?",(i,)).fetchone()
    if not row: c.close(); abort(404)
    if request.method=="POST":
        name=request.form.get("name","").strip()
        try: c.execute("UPDATE courses SET name=? WHERE id=?",(name,i)); c.commit(); c.close(); flash("Course updated.","success"); return redirect(url_for("courses"))
        except sqlite3.IntegrityError: flash("A course with that name already exists.","error")
    c.close(); return render_template("edit_named_item.html",item=row,title="Edit Course",back=url_for("courses"))

@app.route("/admin/batches/<int:i>/edit",methods=["GET","POST"])
@admin_required
def edit_batch(i):
    c=db(); row=c.execute("SELECT * FROM batches WHERE id=?",(i,)).fetchone(); courses=c.execute("SELECT * FROM courses ORDER BY name").fetchall()
    if not row: c.close(); abort(404)
    if request.method=="POST":
        start_date=request.form.get("start_date") or None
        end_date=request.form.get("end_date") or None
        if start_date and end_date and end_date < start_date:
            flash("Expected end date cannot be earlier than the start date.","error")
        else:
            try:
                c.execute("UPDATE batches SET name=?,course_id=?,start_date=?,end_date=? WHERE id=?",(request.form.get("name","").strip(),request.form.get("course_id"),start_date,end_date,i)); c.commit(); c.close(); flash("Batch updated.","success"); return redirect(url_for("batches"))
            except sqlite3.IntegrityError: flash("That batch already exists under this course.","error")
    c.close(); return render_template("edit_named_item.html",item=row,courses=courses,title="Edit Batch",back=url_for("batches"))

@app.route("/admin/students/<int:i>/profile",methods=["GET","POST"])
@admin_required
def student_profile_admin(i):
    c=db(); student=c.execute("SELECT s.*,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.id=?",(i,)).fetchone()
    if not student: c.close(); abort(404)
    if request.method=="POST":
        action=request.form.get("action")
        if action=="profile":
            fields=["phone","email","dob","address","guardian_name","guardian_phone","emergency_phone","admission_date","internship_details","student_status","first_name","middle_name","last_name","gender","country_of_birth","home_number","mobile_number","work_number"]
            vals=[request.form.get(k,"").strip() for k in fields]
            c.execute("UPDATE students SET "+",".join(k+"=?" for k in fields)+" WHERE id=?",(*vals,i)); c.commit(); flash("Student profile updated.","success")
        elif action=="result":
            title=request.form.get("title","").strip()
            if title: c.execute("INSERT INTO student_results(student_id,title,result,exam_date,remarks) VALUES (?,?,?,?,?)",(i,title,request.form.get("result",""),request.form.get("exam_date",""),request.form.get("remarks",""))); c.commit(); flash("Result added.","success")
        elif action=="photo":
            f=request.files.get("photo")
            if f and f.filename:
                ext=f.filename.rsplit(".",1)[-1].lower() if "." in f.filename else ""
                if ext in {"png","jpg","jpeg","webp"}:
                    stored=secrets.token_hex(16)+"."+ext; f.save(os.path.join(UPLOAD_DIR,stored))
                    old=student["photo"]
                    c.execute("UPDATE students SET photo=? WHERE id=?",(stored,i))
                    manual_override=messenger_clear_photo_override(c,"student",i)
                    c.commit()
                    for obsolete in (old,manual_override):
                        if obsolete:
                            try: os.remove(os.path.join(UPLOAD_DIR,obsolete))
                            except OSError: pass
                    flash("Student photo updated.","success")
                else: flash("Use a JPG, PNG or WEBP photo.","error")
        elif action=="upload":
            f=request.files.get("document")
            if f and f.filename:
                ext=f.filename.rsplit(".",1)[-1].lower() if "." in f.filename else ""
                if ext in ALLOWED_UPLOAD_EXT:
                    stored=secrets.token_hex(16)+"."+ext; f.save(os.path.join(UPLOAD_DIR,stored))
                    c.execute("INSERT INTO student_documents(student_id,filename,stored_name,category,uploaded_at) VALUES (?,?,?,?,?)",(i,secure_filename(f.filename),stored,request.form.get("category","Document"),datetime.now(TZ).isoformat())); c.commit(); flash("Document uploaded securely.","success")
                else: flash("This file type is not allowed.","error")
            else: flash("Choose a document first.","error")
        c.close(); return redirect(url_for("student_profile_admin",i=i))
    docs=c.execute("SELECT * FROM student_documents WHERE student_id=? ORDER BY id DESC",(i,)).fetchall(); results=c.execute("SELECT * FROM student_results WHERE student_id=? ORDER BY exam_date DESC,id DESC",(i,)).fetchall(); history=c.execute("SELECT * FROM attendance_changes WHERE student_id=? ORDER BY id DESC LIMIT 20",(i,)).fetchall(); c.close()
    return render_template("student_profile_admin.html",student=student,docs=docs,results=results,history=history)

@app.route("/admin/documents/bulk",methods=["GET","POST"])
@admin_required
def bulk_document_upload():
    # Step 1: stage files and show the Student ID matching preview.
    if request.method == "POST" and request.form.get("stage") == "1":
        token=secrets.token_urlsafe(18); folder=os.path.join(BULK_STAGING_DIR,token); os.makedirs(folder,exist_ok=False)
        staged=[]; errors=[]; total_bytes=0
        incoming=request.files.getlist("documents")
        for f in incoming:
            if not f or not f.filename: continue
            original=secure_filename(f.filename)
            if not original: errors.append("A file had an invalid filename."); continue
            ext=original.rsplit(".",1)[-1].lower() if "." in original else ""
            if ext == "zip":
                zpath=os.path.join(folder,secrets.token_hex(8)+".zip"); f.save(zpath)
                try:
                    with zipfile.ZipFile(zpath) as z:
                        infos=[i for i in z.infolist() if not i.is_dir()]
                        if len(infos)>500: raise ValueError("ZIP contains more than 500 files.")
                        for info in infos:
                            name=secure_filename(os.path.basename(info.filename))
                            if not name: continue
                            e=name.rsplit(".",1)[-1].lower() if "." in name else ""
                            if e not in ALLOWED_UPLOAD_EXT: continue
                            total_bytes += info.file_size
                            if total_bytes>100*1024*1024: raise ValueError("Expanded ZIP content exceeds 100 MB.")
                            if info.file_size>25*1024*1024: errors.append(f"Skipped {name}: file exceeds 25 MB."); continue
                            target=os.path.join(folder,secrets.token_hex(12)+"_"+name)
                            with z.open(info) as src, open(target,"wb") as dst: shutil.copyfileobj(src,dst)
                            staged.append({"path":os.path.basename(target),"name":name})
                except (zipfile.BadZipFile,ValueError,RuntimeError) as e: errors.append(f"Could not read {original}: {e}")
                finally:
                    try: os.remove(zpath)
                    except OSError: pass
            elif ext in ALLOWED_UPLOAD_EXT:
                target=os.path.join(folder,secrets.token_hex(12)+"_"+original); f.save(target)
                size=os.path.getsize(target); total_bytes+=size
                if size>25*1024*1024 or total_bytes>100*1024*1024:
                    os.remove(target); errors.append(f"Skipped {original}: file or total upload size limit exceeded.")
                else: staged.append({"path":os.path.basename(target),"name":original})
            else: errors.append(f"Skipped {original}: unsupported file type.")
        c=db(); students=c.execute("SELECT id,student_code,name FROM students").fetchall(); c.close()
        for item in staged:
            matches=[]
            stem=os.path.splitext(item["name"])[0].lower()
            for st in students:
                code=st["student_code"].lower()
                if re.search(r"(^|[^a-z0-9])"+re.escape(code)+r"($|[^a-z0-9])",stem): matches.append(st)
            item["matches"]=[{"id":x["id"],"code":x["student_code"],"name":x["name"]} for x in matches]
        session["bulk_upload_token"]=token
        session["bulk_upload_category"]=request.form.get("category","Certificate")[:80]
        return render_template("bulk_upload_preview.html",items=staged,errors=errors,token=token)
    # Step 2: commit only the files that matched exactly one student.
    if request.method == "POST" and request.form.get("confirm") == "1":
        token=session.get("bulk_upload_token"); folder=os.path.join(BULK_STAGING_DIR,token or "")
        if not token or not os.path.isdir(folder): flash("Upload preview expired. Please select the files again.","error"); return redirect(url_for("bulk_document_upload"))
        c=db(); students=c.execute("SELECT id,student_code,name FROM students").fetchall(); added=0; skipped=0
        for key in request.form.getlist("selected"):
            if not re.fullmatch(r"[a-f0-9]{24}_[A-Za-z0-9_.() -]+",key): skipped+=1; continue
            path=os.path.join(folder,key)
            if not os.path.isfile(path): skipped+=1; continue
            name=key.split("_",1)[1]; stem=os.path.splitext(name)[0].lower(); matches=[]
            for st in students:
                code=st["student_code"].lower()
                if re.search(r"(^|[^a-z0-9])"+re.escape(code)+r"($|[^a-z0-9])",stem): matches.append(st)
            if len(matches)!=1: skipped+=1; continue
            ext=name.rsplit(".",1)[-1].lower(); stored=secrets.token_hex(16)+"."+ext
            shutil.move(path,os.path.join(UPLOAD_DIR,stored))
            c.execute("INSERT INTO student_documents(student_id,filename,stored_name,category,uploaded_at) VALUES (?,?,?,?,?)",(matches[0]["id"],name,stored,session.get("bulk_upload_category","Certificate"),datetime.now(TZ).isoformat())); added+=1
        c.commit(); c.close(); shutil.rmtree(folder,ignore_errors=True); session.pop("bulk_upload_token",None); session.pop("bulk_upload_category",None)
        flash(f"Bulk upload complete: {added} file(s) added; {skipped} skipped.","success" if added else "error")
        return redirect(url_for("students"))
    return render_template("bulk_upload.html")

@app.route("/admin/documents/<int:doc_id>/delete",methods=["POST"])
@admin_required
def delete_student_document(doc_id):
    c=db(); doc=c.execute("SELECT * FROM student_documents WHERE id=?",(doc_id,)).fetchone()
    if doc:
        try: os.remove(os.path.join(UPLOAD_DIR,doc["stored_name"]))
        except OSError: pass
        c.execute("DELETE FROM student_documents WHERE id=?",(doc_id,)); c.commit(); sid=doc["student_id"]
    else: sid=0
    c.close(); return redirect(url_for("student_profile_admin",i=sid)) if sid else redirect(url_for("students"))

@app.route("/admin/results/<int:result_id>/edit",methods=["GET","POST"])
@admin_required
def edit_student_result(result_id):
    c=db(); row=c.execute("SELECT * FROM student_results WHERE id=?",(result_id,)).fetchone()
    if not row: c.close(); abort(404)
    if request.method=="POST":
        c.execute("UPDATE student_results SET title=?,result=?,exam_date=?,remarks=? WHERE id=?",(request.form.get("title",""),request.form.get("result",""),request.form.get("exam_date",""),request.form.get("remarks",""),result_id)); c.commit(); sid=row["student_id"]; c.close(); flash("Result updated.","success"); return redirect(url_for("student_profile_admin",i=sid))
    c.close(); return render_template("edit_result.html",row=row)

@app.route("/admin/results/<int:result_id>/delete",methods=["POST"])
@admin_required
def delete_student_result(result_id):
    c=db(); row=c.execute("SELECT student_id FROM student_results WHERE id=?",(result_id,)).fetchone()
    if row: sid=row["student_id"]; c.execute("DELETE FROM student_results WHERE id=?",(result_id,)); c.commit()
    else: sid=0
    c.close(); return redirect(url_for("student_profile_admin",i=sid)) if sid else redirect(url_for("students"))

@app.route("/admin/students/<int:i>/photo")
@admin_required
def admin_student_photo(i):
    c=db(); row=c.execute("SELECT photo FROM students WHERE id=?",(i,)).fetchone(); c.close()
    if not row or not row["photo"]: abort(404)
    return send_file(os.path.join(UPLOAD_DIR,row["photo"]))

@app.route("/admin/documents/<int:doc_id>/download")
@admin_required
def admin_document_download(doc_id):
    c=db(); doc=c.execute("SELECT * FROM student_documents WHERE id=?",(doc_id,)).fetchone(); c.close()
    if not doc: abort(404)
    return send_file(os.path.join(UPLOAD_DIR,doc["stored_name"]),as_attachment=True,download_name=doc["filename"])

@app.route("/student/login", methods=["GET", "POST"])
def student_login():
    # Backward-compatible URL: students also sign in from the shared homepage.
    return redirect(url_for("home"))


@app.route("/student/portal/check-in", methods=["POST"])
def student_portal_check_in():
    sid = session.get("student_id")
    if not sid:
        return redirect(url_for("student_login"))

    # The portal is accessible from anywhere, but attendance submission is
    # permitted only from NICA's configured approved network.
    if not network_ok():
        flash("Check-in is available only when your device is connected to NICA's approved college Wi-Fi/network.", "error")
        return redirect(url_for("student_portal"))

    c = db()
    student = c.execute(
        "SELECT id, name, active FROM students WHERE id=?", (sid,)
    ).fetchone()
    if not student or not student["active"]:
        c.close()
        session.pop("student_id", None)
        return redirect(url_for("student_login"))

    now = datetime.now(TZ)
    today_date = now.date()
    today = today_date.isoformat()

    if today_date.weekday() == calendar.SATURDAY:
        c.close()
        flash("Today is Saturday, the weekly holiday. Attendance check-in is not required.", "error")
        return redirect(url_for("student_portal"))

    holiday = c.execute("SELECT title FROM holidays WHERE day=?", (today,)).fetchone()
    if holiday:
        c.close()
        flash(f"Today is a holiday: {holiday['title'] or 'Holiday'}. Attendance is not required.", "error")
        return redirect(url_for("student_portal"))

    existing = c.execute(
        "SELECT id, status FROM attendance WHERE student_id=? AND day=?", (sid, today)
    ).fetchone()
    if existing:
        c.close()
        if now.time() >= time(8, 0) and existing["status"] == "A":
            flash("Attendance check-in is closed. You have been marked Absent for today.", "error")
        else:
            flash("Your attendance has already been recorded for today.", "error")
        return redirect(url_for("student_portal"))

    # Attendance windows are controlled by the administrator in System Settings.
    check_in_time = now.time()
    opening = time.fromisoformat(setting("attendance_open") or "06:30")
    present_cutoff = time.fromisoformat(setting("present_before") or "07:30")
    late_cutoff = time.fromisoformat(setting("late_until") or "08:00")
    closing = time.fromisoformat(setting("attendance_close") or "08:00")
    if check_in_time < opening:
        c.close()
        flash(f"Attendance check-in opens at {opening.strftime('%I:%M %p')}.", "error")
        return redirect(url_for("student_portal"))
    elif check_in_time < present_cutoff:
        status = "P"
    elif check_in_time < late_cutoff:
        status = "L"
    elif check_in_time < closing:
        c.close()
        flash(f"Late check-in has closed. Attendance will be finalized at {closing.strftime('%I:%M %p')}.", "error")
        return redirect(url_for("student_portal"))
    else:
        # Fallback in case the background worker has not yet completed its cycle.
        c.execute(
            "INSERT OR IGNORE INTO attendance(student_id,day,status,marked_at) VALUES (?,?,?,?)",
            (sid, today, "A", now.isoformat())
        )
        c.commit()
        c.close()
        flash("Attendance check-in is closed. You have been marked Absent for today.", "error")
        return redirect(url_for("student_portal"))

    c.execute(
        "INSERT INTO attendance(student_id,day,status,marked_at) VALUES (?,?,?,?)",
        (sid, today, status, now.isoformat())
    )
    c.commit()
    c.close()
    flash(f"Attendance recorded successfully: {status}.", "success")
    return redirect(url_for("student_portal"))


@app.route("/student/portal")
def student_portal():
    sid = session.get("student_id")
    if not sid:
        return redirect(url_for("student_login"))

    c = db()

    st = c.execute("""
        SELECT s.*, co.name course, ba.name batch,
               ba.start_date, ba.end_date
        FROM students s
        LEFT JOIN courses co ON co.id=s.course_id
        LEFT JOIN batches ba ON ba.id=s.batch_id
        WHERE s.id=? AND s.active=1
    """, (sid,)).fetchone()

    if not st:
        session.pop("student_id", None)
        c.close()
        return redirect(url_for("student_login"))

    # Student portal and attendance history/calendar are available from
    # anywhere. Only submitting a new check-in is network-restricted.
    attendance_access = True
    attendance = []

    # Calendar month selection.
    today = datetime.now(TZ).date()
    month_value = request.args.get("month", today.strftime("%Y-%m"))

    try:
        year, month = map(int, month_value.split("-"))
        date(year, month, 1)
    except (ValueError, TypeError):
        year, month = today.year, today.month

    selected_month = date(year, month, 1)
    month_label = selected_month.strftime("%B %Y")

    # Fetch this student's attendance for the selected month only.
    month_start = selected_month.isoformat()
    month_end = date(
        year, month, calendar.monthrange(year, month)[1]
    ).isoformat()

    attendance_map = {}
    holiday_map = {}
    if attendance_access:
        attendance = c.execute("""
            SELECT day,status
            FROM attendance
            WHERE student_id=?
            ORDER BY day DESC
            LIMIT 120
        """, (sid,)).fetchall()
        calendar_attendance = c.execute("""
            SELECT day,status
            FROM attendance
            WHERE student_id=? AND day BETWEEN ? AND ?
        """, (sid, month_start, month_end)).fetchall()
        attendance_map = {row["day"]: row["status"] for row in calendar_attendance}

        # Fetch holidays for the selected month only when attendance is visible.
        holiday_rows = c.execute("""
            SELECT day,title
            FROM holidays
            WHERE day BETWEEN ? AND ?
        """, (month_start, month_end)).fetchall()
        holiday_map = {row["day"]: row["title"] or "Holiday" for row in holiday_rows}

    # Sunday-first bilingual calendar with accurate Bikram Sambat dates.
    calendar_weekdays = [
        {"en": en, "ne": ne}
        for en, ne in [("Sun", "आइत"), ("Mon", "सोम"), ("Tue", "मंगल"),
                       ("Wed", "बुध"), ("Thu", "बिही"), ("Fri", "शुक्र"), ("Sat", "शनि")]
    ]
    nepali_months = ["बैशाख", "जेठ", "असार", "साउन", "भदौ", "असोज",
                     "कार्तिक", "मंसिर", "पुष", "माघ", "फागुन", "चैत"]
    devanagari_digits = str.maketrans("0123456789", "०१२३४५६७८९")
    month_calendar = calendar.Calendar(firstweekday=calendar.SUNDAY)
    calendar_days = []
    selected_bs = None

    for week in month_calendar.monthdatescalendar(year, month):
        for current_day in week:
            if current_day.month != month:
                calendar_days.append(None)
                continue

            day_key = current_day.isoformat()
            is_saturday = current_day.weekday() == calendar.SATURDAY
            holiday_label = holiday_map.get(day_key, "")
            if is_saturday and not holiday_label:
                holiday_label = "शनिबार · Weekly Holiday"

            bs_year = bs_month = bs_day = ""
            if bs_calendar is not None:
                try:
                    bs_date = bs_calendar.date.from_datetime_date(current_day)
                    bs_year = str(bs_date.year).translate(devanagari_digits)
                    bs_month = nepali_months[bs_date.month - 1]
                    bs_day = str(bs_date.day).translate(devanagari_digits)
                    if selected_bs is None:
                        selected_bs = (bs_year, bs_month)
                except (ValueError, TypeError, IndexError):
                    pass

            calendar_days.append({
                "number": current_day.day,
                "bs_day": bs_day,
                "date": day_key,
                "status": attendance_map.get(day_key, ""),
                "holiday": holiday_label,
                "is_saturday": is_saturday,
                "is_today": current_day == today
            })

    bs_month_label = (selected_bs[1] + " " + selected_bs[0]) if selected_bs else ""

    # Previous and next month navigation.
    previous_date = (
        selected_month - timedelta(days=1)
    ).replace(day=1)

    if month == 12:
        next_date = date(year + 1, 1, 1)
    else:
        next_date = date(year, month + 1, 1)

    results = c.execute("""
        SELECT * FROM student_results
        WHERE student_id=?
        ORDER BY exam_date DESC,id DESC
    """, (sid,)).fetchall()

    docs = c.execute("""
        SELECT * FROM student_documents
        WHERE student_id=?
        ORDER BY id DESC
    """, (sid,)).fetchall()

    concerns = c.execute("""
        SELECT id, category, subject, message, status, admin_note, submitted_at, updated_at
        FROM student_concerns WHERE student_id=? ORDER BY id DESC
    """, (sid,)).fetchall()
    chat_messages = c.execute("""
        SELECT id, sender_type, message, created_at
        FROM chat_messages WHERE student_id=? ORDER BY id DESC LIMIT 200
    """, (sid,)).fetchall()
    chat_messages = list(reversed(chat_messages))
    c.execute("UPDATE chat_messages SET read_at=? WHERE student_id=? AND sender_type='staff' AND read_at IS NULL",
              (datetime.now(TZ).isoformat(), sid))
    assignment_units = []
    if st["course"] and "certificate iii" in st["course"].lower() and "commercial cookery" in st["course"].lower():
        assignment_units = c.execute("""
            SELECT u.id,u.unit_order,u.unit_title,COALESCE(a.completed,0) completed,COALESCE(a.reattempt,0) reattempt
            FROM assignment_units u LEFT JOIN student_assignment_status a ON a.unit_id=u.id AND a.student_id=?
            ORDER BY u.unit_order
        """, (sid,)).fetchall()

    upcoming_holidays = c.execute("""
        SELECT day,title FROM holidays
        WHERE day>=?
        ORDER BY day LIMIT 20
    """, (today.isoformat(),)).fetchall()

    course_start_date = st["start_date"]
    course_end_date = st["end_date"]

    try:
        start_day = date.fromisoformat(course_start_date) if course_start_date else None
    except ValueError:
        start_day = None

    try:
        end_day = date.fromisoformat(course_end_date) if course_end_date else None
    except ValueError:
        end_day = None

    if start_day and today < start_day:
        course_running_status = "Upcoming"
    elif end_day and today > end_day:
        course_running_status = "Completed"
    elif start_day or end_day:
        course_running_status = "Ongoing"
    else:
        course_running_status = "Dates not set"

    status_counts = {
        key: sum(1 for row in attendance if row["status"] == key)
        for key in ("P", "L", "A", "E", "S")
    }

    counted_days = (
        status_counts["P"] +
        status_counts["L"] +
        status_counts["A"]
    )

    percent = round(
        (status_counts["P"] + status_counts["L"]) / counted_days * 100, 1
    ) if counted_days else 0

    c.commit()
    chat_csrf_token = session.setdefault("chat_csrf_token", secrets.token_urlsafe(32))
    c.close()

    return render_template(
        "student_portal.html",
        student=st,
        attendance_access=attendance_access,
        attendance_checkin_network_ok=network_ok(),
        attendance=attendance,
        results=results,
        docs=docs,
        concerns=concerns,
        chat_messages=chat_messages,
        chat_csrf_token=chat_csrf_token,
        assignment_units=assignment_units,
        concern_categories=["Fee & Payment", "Attendance", "Trainer & Classes", "Practical & Kitchen", "Internship & Job Placement", "Certificate & Documents", "Other"],
        percent=percent,
        status_counts=status_counts,
        course_start_date=course_start_date,
        course_end_date=course_end_date,
        course_running_status=course_running_status,
        upcoming_holidays=upcoming_holidays,
        calendar_days=calendar_days,
        calendar_weekdays=calendar_weekdays,
        today_date=today.isoformat(),
        calendar_month_label=month_label,
        calendar_bs_month_label=bs_month_label,
        previous_month=previous_date.strftime("%Y-%m"),
        next_month=next_date.strftime("%Y-%m")
    )

@app.route("/student/concerns", methods=["POST"])
def student_submit_concern():
    sid = session.get("student_id")
    if not sid:
        return redirect(url_for("student_login"))
    category = request.form.get("category", "").strip()
    subject = request.form.get("subject", "").strip()
    message = request.form.get("message", "").strip()
    allowed_categories = {"Fee & Payment", "Attendance", "Trainer & Classes", "Practical & Kitchen",
                          "Internship & Job Placement", "Certificate & Documents", "Other"}
    if category not in allowed_categories:
        flash("Please select a valid concern category.", "error")
    elif not subject or len(subject) > 150:
        flash("Subject is required and must be 150 characters or fewer.", "error")
    elif not message or len(message) > 5000:
        flash("Message is required and must be 5,000 characters or fewer.", "error")
    else:
        c = db()
        active_student = c.execute("SELECT id FROM students WHERE id=? AND active=1", (sid,)).fetchone()
        if not active_student:
            c.close()
            session.pop("student_id", None)
            return redirect(url_for("student_login"))
        c.execute("""INSERT INTO student_concerns(student_id,category,subject,message,status,admin_note,submitted_at)
                     VALUES (?,?,?,?, 'Open', '', ?)""",
                  (sid, category, subject, message, datetime.now(TZ).isoformat()))
        c.commit()
        c.close()
        flash("Your concern has been submitted to NICA administration.", "success")
    return redirect(url_for("student_portal") + "#student-concerns")

@app.route("/student/chat", methods=["GET", "POST"])
def student_chat():
    sid = session.get("student_id")
    if not sid:
        return redirect(url_for("student_login"))
    c = db()
    student = c.execute("SELECT id,active FROM students WHERE id=?", (sid,)).fetchone()
    if not student or not student["active"]:
        c.close()
        session.pop("student_id", None)
        return redirect(url_for("student_login"))
    if request.method == "POST":
        if not secrets.compare_digest(request.form.get("csrf_token", ""), session.get("chat_csrf_token", "")):
            abort(400, "Invalid form token. Refresh the page and try again.")
        message = request.form.get("message", "").strip()
        if not message or len(message) > 3000:
            flash("Message must be between 1 and 3,000 characters.", "error")
        else:
            c.execute("INSERT INTO chat_messages(student_id,sender_type,sender_id,message,created_at) VALUES(?,'student',?,?,?)",
                      (sid, sid, message, datetime.now(TZ).isoformat()))
            c.commit()
            flash("Message sent to NICA administration.", "success")
        c.close()
        return redirect(url_for("student_portal") + "#student-chat")
    messages = c.execute("SELECT sender_type,message,created_at FROM chat_messages WHERE student_id=? ORDER BY id DESC LIMIT 200", (sid,)).fetchall()
    chat_csrf_token = session.setdefault("chat_csrf_token", secrets.token_urlsafe(32))
    c.execute("UPDATE chat_messages SET read_at=? WHERE student_id=? AND sender_type='staff' AND read_at IS NULL", (datetime.now(TZ).isoformat(), sid))
    c.commit(); c.close()
    return render_template("student_chat.html", messages=list(reversed(messages)), chat_csrf_token=chat_csrf_token)

@app.route("/admin/messages", methods=["GET", "POST"])
@admin_required
def admin_messages():
    c = db()
    if request.method == "POST":
        if not secrets.compare_digest(request.form.get("csrf_token", ""), session.get("chat_csrf_token", "")):
            abort(400, "Invalid form token. Refresh the page and try again.")
        sid = request.form.get("student_id", type=int)
        message = request.form.get("message", "").strip()
        student = c.execute("SELECT id FROM students WHERE id=? AND active=1", (sid,)).fetchone() if sid else None
        if not student:
            flash("Active student not found.", "error")
        elif not message or len(message) > 3000:
            flash("Message must be between 1 and 3,000 characters.", "error")
        else:
            sender_id = session.get("staff_id")
            c.execute("INSERT INTO chat_messages(student_id,sender_type,sender_id,message,created_at) VALUES(?,'staff',?,?,?)",
                      (sid, sender_id, message, datetime.now(TZ).isoformat()))
            c.commit()
            flash("Reply sent.", "success")
        c.close()
        return redirect(url_for("admin_messages", student_id=sid or ""))
    chat_csrf_token = session.setdefault("chat_csrf_token", secrets.token_urlsafe(32))
    selected_id = request.args.get("student_id", type=int)
    conversations = c.execute("""
        SELECT s.id student_id,s.name,s.student_code,coalesce(b.name,'No batch') batch_name,
               MAX(m.id) last_id, MAX(m.created_at) last_message,
               SUM(CASE WHEN m.sender_type='student' AND m.read_at IS NULL THEN 1 ELSE 0 END) unread
        FROM students s JOIN chat_messages m ON m.student_id=s.id
        LEFT JOIN batches b ON b.id=s.batch_id
        LEFT JOIN courses co ON co.id=s.course_id
        GROUP BY s.id ORDER BY last_id DESC
    """).fetchall()
    selected = None
    messages = []
    if selected_id:
        selected = c.execute("SELECT id,name,student_code FROM students WHERE id=?", (selected_id,)).fetchone()
        if selected:
            messages = c.execute("SELECT sender_type,message,created_at FROM chat_messages WHERE student_id=? ORDER BY id DESC LIMIT 200", (selected_id,)).fetchall()
            c.execute("UPDATE chat_messages SET read_at=? WHERE student_id=? AND sender_type='student' AND read_at IS NULL", (datetime.now(TZ).isoformat(), selected_id))
            c.commit()
    c.close()
    return render_template("admin_messages.html", conversations=conversations, selected=selected, messages=list(reversed(messages)), chat_csrf_token=chat_csrf_token)


# ----------------------- NICA MESSENGER -----------------------
def messenger_actor():
    sid = session.get("student_id")
    if sid:
        return ("student", int(sid))
    if session.get("admin"):
        return ("staff", 0)
    staff_id = session.get("staff_id")
    if staff_id and current_staff():
        return ("staff", int(staff_id))
    return None

def messenger_csrf():
    token = session.setdefault("messenger_csrf", secrets.token_urlsafe(32))
    supplied = request.headers.get("X-CSRF-Token") or request.form.get("csrf_token", "")
    if not secrets.compare_digest(str(supplied), str(token)):
        abort(400, "Invalid security token. Refresh and try again.")

def messenger_profile_photo_stored(c, member_type, member_id):
    """Return the manual Messenger photo first, otherwise the linked NICA profile photo."""
    override = c.execute(
        "SELECT photo_stored FROM messenger_profile_photos WHERE member_type=? AND member_id=?",
        (member_type, member_id)
    ).fetchone()
    if override and override["photo_stored"]:
        return override["photo_stored"]
    if member_type == "student":
        row = c.execute("SELECT photo FROM students WHERE id=? AND active=1", (member_id,)).fetchone()
        return row["photo"] if row and row["photo"] else ""
    if member_type == "staff":
        if int(member_id) == 0:
            row = c.execute("SELECT photo FROM messenger_admin_profile WHERE id=1").fetchone()
        else:
            row = c.execute("SELECT photo FROM staff_users WHERE id=? AND active=1", (member_id,)).fetchone()
        return row["photo"] if row and row["photo"] else ""
    return ""


def messenger_photo_url(c, member_type, member_id):
    stored = messenger_profile_photo_stored(c, member_type, member_id)
    if stored:
        return url_for("messenger_member_avatar", member_type=member_type, member_id=member_id, v=stored)
    return None


def messenger_clear_photo_override(c, member_type, member_id):
    row = c.execute(
        "SELECT photo_stored FROM messenger_profile_photos WHERE member_type=? AND member_id=?",
        (member_type, member_id)
    ).fetchone()
    c.execute(
        "DELETE FROM messenger_profile_photos WHERE member_type=? AND member_id=?",
        (member_type, member_id)
    )
    return row["photo_stored"] if row else ""


def messenger_save_profile_photo(upload):
    if not upload or not upload.filename:
        raise ValueError("Choose a photo from your gallery or camera.")
    ext = os.path.splitext(secure_filename(upload.filename))[1].lower()
    if ext not in {".jpg", ".jpeg", ".png", ".webp"}:
        raise ValueError("Use a JPG, PNG or WEBP image.")
    upload.stream.seek(0, os.SEEK_END)
    size = upload.stream.tell()
    upload.stream.seek(0)
    if size <= 0 or size > 4 * 1024 * 1024:
        raise ValueError("Profile photos must be 4 MB or smaller.")
    head = upload.stream.read(16)
    upload.stream.seek(0)
    valid = (
        (ext in (".jpg", ".jpeg") and head.startswith(b"\xff\xd8\xff")) or
        (ext == ".png" and head.startswith(b"\x89PNG\r\n\x1a\n")) or
        (ext == ".webp" and head.startswith(b"RIFF") and head[8:12] == b"WEBP")
    )
    if not valid:
        raise ValueError("The selected file is not a valid JPG, PNG or WEBP image.")
    stored = "messenger_profile_" + secrets.token_hex(18) + ext
    upload.save(os.path.join(UPLOAD_DIR, stored))
    return stored


def messenger_member(c, conversation_id, actor):
    return c.execute("SELECT 1 FROM messenger_members WHERE conversation_id=? AND member_type=? AND member_id=?",
                     (conversation_id, actor[0], actor[1])).fetchone() is not None

def messenger_student_active(c, sid):
    return c.execute("SELECT id,name,student_code,batch_id FROM students WHERE id=? AND active=1", (sid,)).fetchone()


def messenger_upload_signature_ok(ext, stream):
    """Reject files whose content does not match the supported attachment type."""
    stream.seek(0)
    head=stream.read(8192)
    stream.seek(0)
    if ext in ('.jpg','.jpeg'): return head.startswith(b'\xff\xd8\xff')
    if ext=='.png': return head.startswith(b'\x89PNG\r\n\x1a\n')
    if ext=='.webp': return len(head)>=12 and head.startswith(b'RIFF') and head[8:12]==b'WEBP'
    if ext=='.gif': return head.startswith((b'GIF87a',b'GIF89a'))
    if ext=='.pdf': return head.startswith(b'%PDF-')
    if ext in ('.doc','.xls'): return head.startswith(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1')
    if ext in ('.docx','.xlsx'): return head.startswith(b'PK\x03\x04')
    if ext in ('.mp4','.mov'): return len(head)>=12 and head[4:8]==b'ftyp'
    if ext=='.webm': return head.startswith(b'\x1a\x45\xdf\xa3')
    if ext=='.txt':
        if b'\x00' in head: return False
        try: head.decode('utf-8'); return True
        except UnicodeDecodeError: return False
    return False

def messenger_create_direct(c, a, b):
    # Stable key supports private chats between any two member types.
    pair=sorted([(str(a[0]),int(a[1])),(str(b[0]),int(b[1]))])
    key='|'.join(f"{t}:{i}" for t,i in pair)
    row=c.execute("SELECT id FROM messenger_conversations WHERE direct_key=?",(key,)).fetchone()
    if row:
        c.execute("DELETE FROM messenger_hidden_conversations WHERE conversation_id=? AND member_type=? AND member_id=?",(row["id"],a[0],a[1]))
        return row["id"]
    now=datetime.now(TZ).isoformat()
    cur=c.execute("INSERT INTO messenger_conversations(kind,title,direct_key,created_by_type,created_by_id,created_at) VALUES('direct','',?,?,?,?)",(key,a[0],a[1],now))
    cid=cur.lastrowid
    for t,i in pair:
        c.execute("INSERT INTO messenger_members VALUES(?,?,?,'member',?)",(cid,t,i,now))
    return cid


def messenger_member_name(c, member_type, member_id):
    if member_type=='student':
        row=c.execute("SELECT name FROM students WHERE id=?",(member_id,)).fetchone()
        return row['name'] if row else 'Former student'
    if int(member_id)==0: return 'NICA Admin'
    row=c.execute("SELECT display_name FROM staff_users WHERE id=?",(member_id,)).fetchone()
    return row['display_name'] if row else 'NICA Staff'


def messenger_sync_auto_groups(c):
    """Keep automatic course/batch groups aligned with active student records."""
    now=datetime.now(TZ).isoformat()
    groups=[('course',r['id'],'Course · '+r['name']) for r in c.execute("SELECT id,name FROM courses ORDER BY id")]
    groups += [('batch',r['id'],'Batch · '+r['name']) for r in c.execute("SELECT id,name FROM batches ORDER BY id")]
    valid_keys=set()
    communication_staff=[]
    for staff in c.execute("SELECT id,permissions FROM staff_users WHERE active=1"):
        try: perms=json.loads(staff['permissions'] or '[]')
        except (TypeError,ValueError): perms=[]
        if 'communication' in perms: communication_staff.append(int(staff['id']))
    for typ,ref,title in groups:
        key=f'auto:{typ}:{ref}'; valid_keys.add(key)
        row=c.execute("SELECT id FROM messenger_conversations WHERE direct_key=?",(key,)).fetchone()
        if row: cid=row['id']
        else:
            cur=c.execute("INSERT INTO messenger_conversations(kind,title,direct_key,created_by_type,created_by_id,created_at,updated_at) VALUES('group',?,?, 'staff',0,?,?)",(title,key,now,now)); cid=cur.lastrowid
        c.execute("UPDATE messenger_conversations SET title=?,active=1 WHERE id=?",(title,cid))
        c.execute("INSERT OR IGNORE INTO messenger_members VALUES(?, 'staff',0,'admin',?)",(cid,now))
        current_staff=c.execute("SELECT member_id FROM messenger_members WHERE conversation_id=? AND member_type='staff' AND member_id<>0",(cid,)).fetchall()
        for member in current_staff:
            if int(member['member_id']) not in communication_staff:
                c.execute("DELETE FROM messenger_members WHERE conversation_id=? AND member_type='staff' AND member_id=?",(cid,member['member_id']))
        for staff_id in communication_staff:
            c.execute("INSERT OR IGNORE INTO messenger_members VALUES(?, 'staff',?,'admin',?)",(cid,staff_id,now))
        if typ=='batch': students=c.execute("SELECT id FROM students WHERE batch_id=? AND active=1",(ref,)).fetchall()
        else: students=c.execute("SELECT id FROM students WHERE course_id=? AND active=1",(ref,)).fetchall()
        wanted={int(x['id']) for x in students}
        current=c.execute("SELECT member_id FROM messenger_members WHERE conversation_id=? AND member_type='student'",(cid,)).fetchall()
        for x in current:
            if int(x['member_id']) not in wanted:
                c.execute("DELETE FROM messenger_members WHERE conversation_id=? AND member_type='student' AND member_id=?",(cid,x['member_id']))
        for sid in wanted: c.execute("INSERT OR IGNORE INTO messenger_members VALUES(?, 'student',?,'member',?)",(cid,sid,now))
    # Keep old automatic-group messages for audit, but revoke access if the course/batch was removed.
    for old in c.execute("SELECT id,direct_key FROM messenger_conversations WHERE direct_key LIKE 'auto:%' AND active=1").fetchall():
        if old['direct_key'] not in valid_keys:
            c.execute("UPDATE messenger_conversations SET active=0 WHERE id=?",(old['id'],))
            c.execute("DELETE FROM messenger_members WHERE conversation_id=?",(old['id'],))

def messenger_conversation_json(c, cid, actor):
    conv=c.execute("SELECT * FROM messenger_conversations WHERE id=? AND active=1",(cid,)).fetchone()
    if not conv or not messenger_member(c,cid,actor): return None
    last=c.execute("SELECT body,attachment_name,created_at FROM messenger_messages WHERE conversation_id=? ORDER BY id DESC LIMIT 1",(cid,)).fetchone()
    unread=c.execute("SELECT COUNT(*) FROM messenger_messages m JOIN messenger_receipts r ON r.message_id=m.id WHERE m.conversation_id=? AND r.recipient_type=? AND r.recipient_id=? AND r.read_at IS NULL AND NOT(m.sender_type=? AND m.sender_id=?)",(cid,actor[0],actor[1],actor[0],actor[1])).fetchone()[0]
    title=conv["title"]
    if conv["kind"]=="direct":
        other=c.execute("SELECT member_type,member_id FROM messenger_members WHERE conversation_id=? AND NOT(member_type=? AND member_id=?) LIMIT 1",(cid,actor[0],actor[1])).fetchone()
        if other: title=messenger_member_name(c,other['member_type'],other['member_id'])
    member_count=c.execute("SELECT COUNT(*) FROM messenger_members WHERE conversation_id=?",(cid,)).fetchone()[0]
    photo_url=url_for('messenger_group_photo',cid=cid) if conv['photo_stored'] else None
    if conv["kind"]=="direct":
        other=c.execute("SELECT member_type,member_id FROM messenger_members WHERE conversation_id=? AND NOT(member_type=? AND member_id=?) LIMIT 1",(cid,actor[0],actor[1])).fetchone()
        if other:
            photo_url=messenger_photo_url(c, other["member_type"], other["member_id"])
    return {"id":cid,"kind":conv["kind"],"title":title or "Conversation","last":(last["body"] or last["attachment_name"] or "Attachment")[:90] if last else "No messages yet","unread":unread,"member_count":member_count,"photo_url":photo_url,"auto_group":bool((conv['direct_key'] or '').startswith('auto:'))}

@app.route("/messenger")
def messenger_home():
    actor=messenger_actor()
    if not actor:
        if session.get("staff_id") or session.get("admin"):
            abort(403, "NICA Connect access is not enabled for this staff account. Ask the Main Admin to enable the Communication permission.")
        return redirect(url_for("student_login"))
    if actor[0] == "staff" and not (session.get("admin") or staff_can("communication")):
        abort(403, "NICA Connect access is not enabled for this staff account. Ask the Main Admin to enable the Communication permission.")
    c=db()
    messenger_sync_auto_groups(c)
    c.commit()
    if actor[0]=="student" and not messenger_student_active(c,actor[1]):
        c.close(); session.pop("student_id",None); return redirect(url_for("student_login"))
    token=session.setdefault("messenger_csrf",secrets.token_urlsafe(32))
    conversations=[]
    rows=c.execute("SELECT conversation_id FROM messenger_members WHERE member_type=? AND member_id=? AND NOT EXISTS (SELECT 1 FROM messenger_hidden_conversations h WHERE h.conversation_id=messenger_members.conversation_id AND h.member_type=messenger_members.member_type AND h.member_id=messenger_members.member_id) ORDER BY COALESCE((SELECT MAX(id) FROM messenger_messages WHERE conversation_id=messenger_members.conversation_id),0) DESC, conversation_id DESC",actor).fetchall()
    for row in rows:
        item=messenger_conversation_json(c,row["conversation_id"],actor)
        if item: conversations.append(item)
    c.close()
    return render_template("messenger.html",conversations=conversations,csrf_token=token,actor_type=actor[0],actor_id=actor[1],actor_is_admin=bool(session.get("admin")))

@app.route("/api/messenger/conversations",methods=["GET","POST"])
def messenger_create_conversation():
    actor=messenger_actor()
    if not actor: abort(401)
    c=db()
    if request.method=="GET":
        rows=c.execute("SELECT conversation_id FROM messenger_members WHERE member_type=? AND member_id=? AND NOT EXISTS (SELECT 1 FROM messenger_hidden_conversations h WHERE h.conversation_id=messenger_members.conversation_id AND h.member_type=messenger_members.member_type AND h.member_id=messenger_members.member_id) ORDER BY COALESCE((SELECT MAX(id) FROM messenger_messages WHERE conversation_id=messenger_members.conversation_id),0) DESC, conversation_id DESC",actor).fetchall()
        items=[item for row in rows if (item:=messenger_conversation_json(c,row["conversation_id"],actor))]
        c.close(); return jsonify(items)
    messenger_csrf(); data=request.get_json(silent=True) or request.form
    kind=str(data.get("kind","direct")); title=str(data.get("title","")).strip()[:100]
    now=datetime.now(TZ).isoformat()
    if actor[0]=="student":
        if kind!="direct": c.close(); abort(403,"Students can start private chats only. Batch groups are created by staff.")
        other_id=int(data.get("student_id",0) or 0)
        other=messenger_student_active(c,other_id)
        me=messenger_student_active(c,actor[1])
        if not other or not me or other_id==actor[1]: c.close(); abort(400,"Choose another active student.")
        if c.execute("SELECT 1 FROM messenger_blocks WHERE (student_id=? AND blocked_student_id=?) OR (student_id=? AND blocked_student_id=?)",(actor[1],other_id,other_id,actor[1])).fetchone(): c.close(); abort(403,"This private chat is unavailable.")
        cid=messenger_create_direct(c,actor,("student",other_id))
    else:
        if not (session.get("admin") or staff_can("communication")): c.close(); abort(403)
        if kind not in ("group","announcement"): c.close(); abort(400,"Staff can create batch groups or announcements.")
        batch_id=int(data.get("batch_id",0) or 0) if kind=="group" else None
        if kind=="group":
            batch=c.execute("SELECT id,name FROM batches WHERE id=?",(batch_id,)).fetchone()
            if not batch: c.close(); abort(400,"Select a valid batch.")
            title=title or batch["name"]
        else:
            if not session.get("admin"): c.close(); abort(403,"Only the administrator can publish announcements.")
            if not title: c.close(); abort(400,"Announcement title is required.")
        cur=c.execute("INSERT INTO messenger_conversations(kind,title,batch_id,created_by_type,created_by_id,created_at) VALUES(?,?,?,?,?,?)",(kind,title,batch_id,"staff",actor[1],now)); cid=cur.lastrowid
        c.execute("INSERT INTO messenger_members VALUES(?,?,?,'admin',?)",(cid,"staff",actor[1],now))
        if kind=="group":
            students=c.execute("SELECT id FROM students WHERE batch_id=? AND active=1",(batch_id,)).fetchall()
            for st in students: c.execute("INSERT OR IGNORE INTO messenger_members VALUES(?,?,?,'member',?)",(cid,"student",st["id"],now))
        else:
            students=c.execute("SELECT id FROM students WHERE active=1").fetchall()
            for st in students: c.execute("INSERT OR IGNORE INTO messenger_members VALUES(?,?,?,'member',?)",(cid,"student",st["id"],now))
    c.commit(); item=messenger_conversation_json(c,cid,actor); c.close(); return jsonify(item),201

@app.route("/api/messenger/students")
def messenger_students():
    actor=messenger_actor()
    if not actor: abort(401)
    if actor[0]!="student": abort(403)
    c=db(); rows=c.execute("SELECT id,name,student_code FROM students WHERE active=1 AND id<>? ORDER BY name",(actor[1],)).fetchall(); c.close()
    return jsonify([dict(x) for x in rows])

@app.route("/api/messenger/batches")
def messenger_batches():
    actor=messenger_actor()
    if not actor or actor[0]!="staff" or not (session.get("admin") or staff_can("communication")): abort(403)
    c=db(); rows=c.execute("SELECT id,name FROM batches ORDER BY name").fetchall(); c.close(); return jsonify([dict(x) for x in rows])

@app.route("/api/messenger/conversations/<int:cid>/messages")
def messenger_messages(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    c=db()
    if not messenger_member(c,cid,actor): c.close(); abort(404)
    after=request.args.get("after",0,type=int)
    before=request.args.get("before",0,type=int)
    latest=request.args.get("latest",0,type=int)
    if before:
        rows=c.execute("SELECT * FROM (SELECT * FROM messenger_messages WHERE conversation_id=? AND id<? ORDER BY id DESC LIMIT 50) ORDER BY id",(cid,before)).fetchall()
    elif latest:
        rows=c.execute("SELECT * FROM (SELECT * FROM messenger_messages WHERE conversation_id=? ORDER BY id DESC LIMIT 100) ORDER BY id",(cid,)).fetchall()
    else:
        rows=c.execute("SELECT * FROM messenger_messages WHERE conversation_id=? AND id>? ORDER BY id LIMIT 100",(cid,after)).fetchall()
    for msg in rows:
        if msg["sender_type"]!=actor[0] or msg["sender_id"]!=actor[1]:
            c.execute("UPDATE messenger_receipts SET delivered_at=COALESCE(delivered_at,?) WHERE message_id=? AND recipient_type=? AND recipient_id=?",(datetime.now(TZ).isoformat(),msg["id"],actor[0],actor[1]))
    c.commit()
    out=[]
    for m in rows:
        receipt=c.execute("SELECT COUNT(*) total, SUM(CASE WHEN delivered_at IS NOT NULL THEN 1 ELSE 0 END) delivered_count, SUM(CASE WHEN read_at IS NOT NULL THEN 1 ELSE 0 END) read_count FROM messenger_receipts WHERE message_id=?",(m["id"],)).fetchone()
        parent=c.execute("SELECT body FROM messenger_messages WHERE id=?",(m["reply_to_id"],)).fetchone() if m["reply_to_id"] else None
        sender_name=messenger_member_name(c,m["sender_type"],m["sender_id"])
        out.append({"id":m["id"],"sender_type":m["sender_type"],"sender_id":m["sender_id"],"sender_name":sender_name,"body":"[Message deleted]" if m["deleted_at"] else m["body"],"attachment":m["attachment_name"],"attachment_mime":m["attachment_mime"],"attachment_url":url_for("messenger_attachment",message_id=m["id"]) if m["attachment_stored"] and not m["deleted_at"] else None,"reply_to":parent["body"] if parent else "","created_at":m["created_at"],"edited":bool(m["edited_at"]),"deleted":bool(m["deleted_at"]),"read_count":receipt["read_count"] or 0,"delivered_count":receipt["delivered_count"] or 0,"recipient_count":receipt["total"] or 0,"mine":m["sender_type"]==actor[0] and m["sender_id"]==actor[1]})
    c.execute("UPDATE messenger_receipts SET read_at=COALESCE(read_at,?) WHERE recipient_type=? AND recipient_id=? AND message_id IN (SELECT id FROM messenger_messages WHERE conversation_id=? AND NOT(sender_type=? AND sender_id=?))",(datetime.now(TZ).isoformat(),actor[0],actor[1],cid,actor[0],actor[1])); c.commit(); c.close()
    return jsonify(out)

@app.route("/api/messenger/conversations/<int:cid>/send",methods=["POST"])
def messenger_send(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); c=db()
    if not messenger_member(c,cid,actor): c.close(); abort(404)
    conv=c.execute("SELECT kind FROM messenger_conversations WHERE id=? AND active=1",(cid,)).fetchone()
    if not conv: c.close(); abort(404)
    if actor[0]=="student" and conv["kind"]=="announcement": c.close(); abort(403,"Announcements are read-only for students.")
    if actor[0]=="student" and conv["kind"]=="direct":
        other=c.execute("SELECT member_id FROM messenger_members WHERE conversation_id=? AND member_type='student' AND member_id<>?",(cid,actor[1])).fetchone()
        if other and c.execute("SELECT 1 FROM messenger_blocks WHERE (student_id=? AND blocked_student_id=?) OR (student_id=? AND blocked_student_id=?)",(actor[1],other["member_id"],other["member_id"],actor[1])).fetchone():
            c.close(); abort(403,"This private chat is unavailable because one participant has blocked the other.")
    body=request.form.get("message","").strip(); upload=request.files.get("attachment")
    if len(body)>3000: c.close(); abort(400,"Messages are limited to 3,000 characters.")
    stored=name=mime=""
    if upload and upload.filename:
        ext=os.path.splitext(secure_filename(upload.filename))[1].lower()
        allowed={".jpg":"image/jpeg",".jpeg":"image/jpeg",".png":"image/png",".webp":"image/webp",".gif":"image/gif",".pdf":"application/pdf",".doc":"application/msword",".docx":"application/vnd.openxmlformats-officedocument.wordprocessingml.document",".xls":"application/vnd.ms-excel",".xlsx":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",".txt":"text/plain",".mp4":"video/mp4",".webm":"video/webm",".mov":"video/quicktime"}
        if ext not in allowed: c.close(); abort(400,"File type is not allowed.")
        upload.stream.seek(0,os.SEEK_END); size=upload.stream.tell(); upload.stream.seek(0)
        if size>15*1024*1024: c.close(); abort(400,"Attachments must be 15 MB or smaller.")
        if not messenger_upload_signature_ok(ext,upload.stream): c.close(); abort(400,"The file content does not match its file type.")
        name=secure_filename(upload.filename)[:150] or "attachment"; mime=allowed[ext]
        folder=os.path.join(ROOT,"chat_uploads"); os.makedirs(folder,exist_ok=True); stored=secrets.token_hex(20)+ext; upload.save(os.path.join(folder,stored))
    if not body and not stored: c.close(); abort(400,"Write a message or attach a file.")
    now=datetime.now(TZ).isoformat()
    reply_to=request.form.get("reply_to_id",type=int)
    if reply_to and not c.execute("SELECT 1 FROM messenger_messages WHERE id=? AND conversation_id=?",(reply_to,cid)).fetchone(): c.close(); abort(400,"Invalid reply target.")
    cur=c.execute("INSERT INTO messenger_messages(conversation_id,sender_type,sender_id,body,attachment_name,attachment_stored,attachment_mime,reply_to_id,created_at) VALUES(?,?,?,?,?,?,?,?,?)",(cid,actor[0],actor[1],body,name,stored,mime,reply_to,now)); mid=cur.lastrowid
    members=c.execute("SELECT member_type,member_id FROM messenger_members WHERE conversation_id=? AND NOT(member_type=? AND member_id=?)",(cid,actor[0],actor[1])).fetchall()
    for member in members:
        c.execute("INSERT OR IGNORE INTO messenger_receipts(message_id,recipient_type,recipient_id) VALUES(?,?,?)",(mid,member["member_type"],member["member_id"]))
        # A fresh incoming message brings a previously hidden chat back to that member's inbox.
        c.execute("DELETE FROM messenger_hidden_conversations WHERE conversation_id=? AND member_type=? AND member_id=?",(cid,member["member_type"],member["member_id"]))
    c.commit(); c.close(); return jsonify({"ok":True,"id":mid}),201

@app.route("/messenger/attachment/<int:message_id>")
def messenger_attachment(message_id):
    actor=messenger_actor()
    if not actor: abort(401)
    c=db(); row=c.execute("SELECT m.attachment_stored,m.attachment_name,m.attachment_mime,m.conversation_id FROM messenger_messages m WHERE m.id=? AND m.deleted_at IS NULL",(message_id,)).fetchone()
    if not row or not messenger_member(c,row["conversation_id"],actor): c.close(); abort(404)
    path=os.path.join(ROOT,"chat_uploads",row["attachment_stored"]); name=row["attachment_name"]; mime=row["attachment_mime"]; c.close()
    if not os.path.isfile(path): abort(404)
    response=send_file(path,download_name=name,mimetype=mime,as_attachment=not (mime.startswith("image/") or mime.startswith("video/")),max_age=0)
    response.headers["X-Content-Type-Options"]="nosniff"
    return response

@app.route("/api/messenger/presence",methods=["POST"])
def messenger_presence():
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); c=db(); now=datetime.now(TZ).isoformat()
    c.execute("INSERT INTO messenger_presence VALUES(?,?,?) ON CONFLICT(member_type,member_id) DO UPDATE SET last_seen=excluded.last_seen",(actor[0],actor[1],now)); c.commit(); c.close()
    return jsonify({"ok":True})

@app.route("/api/messenger/conversations/<int:cid>/typing",methods=["GET","POST"])
def messenger_typing(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    c=db()
    if not messenger_member(c,cid,actor): c.close(); abort(404)
    now=datetime.now(TZ).isoformat()
    if request.method=="POST":
        messenger_csrf(); c.execute("INSERT INTO messenger_typing VALUES(?,?,?,?) ON CONFLICT(conversation_id,member_type,member_id) DO UPDATE SET updated_at=excluded.updated_at",(cid,actor[0],actor[1],now)); c.commit(); c.close(); return jsonify({"ok":True})
    rows=c.execute("SELECT mm.member_type,mm.member_id,p.last_seen,t.updated_at typing_at FROM messenger_members mm LEFT JOIN messenger_presence p ON p.member_type=mm.member_type AND p.member_id=mm.member_id LEFT JOIN messenger_typing t ON t.conversation_id=mm.conversation_id AND t.member_type=mm.member_type AND t.member_id=mm.member_id WHERE mm.conversation_id=? AND NOT(mm.member_type=? AND mm.member_id=?)",(cid,actor[0],actor[1])).fetchall()
    online=sum(1 for r in rows if r["last_seen"] and datetime.now(TZ)-datetime.fromisoformat(r["last_seen"])<timedelta(seconds=90))
    typing=any(r["typing_at"] and datetime.now(TZ)-datetime.fromisoformat(r["typing_at"])<timedelta(seconds=8) for r in rows)
    c.close(); return jsonify({"typing":typing,"online":online})

@app.route("/api/messenger/messages/<int:mid>/edit",methods=["POST"])
def messenger_edit(mid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); data=request.get_json(silent=True) or {}; body=str(data.get("message","")).strip()
    if not body or len(body)>3000: abort(400,"Message must be 1-3,000 characters.")
    c=db(); row=c.execute("SELECT * FROM messenger_messages WHERE id=?",(mid,)).fetchone()
    if not row or row["sender_type"]!=actor[0] or row["sender_id"]!=actor[1] or row["deleted_at"] or not messenger_member(c,row["conversation_id"],actor): c.close(); abort(403)
    if datetime.now(TZ)-datetime.fromisoformat(row["created_at"])>timedelta(minutes=15): c.close(); abort(400,"Messages can only be edited for 15 minutes.")
    c.execute("UPDATE messenger_messages SET body=?,edited_at=? WHERE id=?",(body,datetime.now(TZ).isoformat(),mid)); c.commit(); c.close(); return jsonify({"ok":True})

@app.route("/api/messenger/messages/<int:mid>/delete",methods=["POST"])
def messenger_delete(mid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); c=db(); row=c.execute("SELECT * FROM messenger_messages WHERE id=?",(mid,)).fetchone()
    if not row or row["sender_type"]!=actor[0] or row["sender_id"]!=actor[1] or not messenger_member(c,row["conversation_id"],actor): c.close(); abort(403)
    c.execute("UPDATE messenger_messages SET body='',attachment_stored='',attachment_name='',deleted_at=? WHERE id=?",(datetime.now(TZ).isoformat(),mid)); c.commit(); c.close(); return jsonify({"ok":True})

@app.route("/api/messenger/conversations/<int:cid>/search")
def messenger_search(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    q=request.args.get("q","").strip()[:100]
    if not q: return jsonify([])
    c=db()
    if not messenger_member(c,cid,actor): c.close(); abort(404)
    rows=c.execute("SELECT id,sender_type,sender_id,body,created_at FROM messenger_messages WHERE conversation_id=? AND deleted_at IS NULL AND body LIKE ? ORDER BY id DESC LIMIT 50",(cid,'%'+q+'%')).fetchall(); c.close()
    return jsonify([dict(r) for r in rows])

@app.route("/api/messenger/messages/<int:mid>/report",methods=["POST"])
def messenger_report(mid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); data=request.get_json(silent=True) or {}; reason=str(data.get("reason","" )).strip()[:500]
    if not reason: abort(400,"Please provide a reason.")
    c=db(); row=c.execute("SELECT conversation_id FROM messenger_messages WHERE id=?",(mid,)).fetchone()
    if not row or not messenger_member(c,row["conversation_id"],actor): c.close(); abort(404)
    c.execute("INSERT INTO messenger_reports(message_id,reporter_type,reporter_id,reason,created_at) VALUES(?,?,?,?,?)",(mid,actor[0],actor[1],reason,datetime.now(TZ).isoformat())); c.commit(); c.close(); return jsonify({"ok":True})

@app.route("/api/messenger/conversations/<int:cid>/participants")
def messenger_participants(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    c=db()
    if not messenger_member(c,cid,actor): c.close(); abort(404)
    rows=c.execute("SELECT mm.member_type,mm.member_id,s.name,s.student_code,u.display_name FROM messenger_members mm LEFT JOIN students s ON mm.member_type='student' AND s.id=mm.member_id LEFT JOIN staff_users u ON mm.member_type='staff' AND u.id=mm.member_id WHERE mm.conversation_id=? ORDER BY mm.role DESC,mm.member_type,mm.member_id",(cid,)).fetchall()
    result=[{"type":r["member_type"],"id":r["member_id"],"name":r["name"] or ("NICA Admin" if r["member_type"]=='staff' and r["member_id"]==0 else r["display_name"] or "NICA Staff"),"student_code":r["student_code"] or "","photo_url":messenger_photo_url(c,r["member_type"],r["member_id"])} for r in rows]
    c.close()
    return jsonify(result)

@app.route("/api/messenger/block/<int:other_id>",methods=["POST"])
def messenger_block(other_id):
    actor=messenger_actor()
    if not actor or actor[0]!="student": abort(403)
    messenger_csrf(); c=db()
    if not messenger_student_active(c,other_id) or other_id==actor[1]: c.close(); abort(400)
    c.execute("INSERT OR IGNORE INTO messenger_blocks VALUES(?,?,?)",(actor[1],other_id,datetime.now(TZ).isoformat())); c.commit(); c.close(); return jsonify({"ok":True})

@app.route("/admin/messenger/reports")
@admin_required
def messenger_reports():
    c=db(); rows=c.execute("SELECT r.*,m.body,m.conversation_id FROM messenger_reports r JOIN messenger_messages m ON m.id=r.message_id WHERE r.status='open' ORDER BY r.id DESC").fetchall(); c.close()
    return render_template("messenger_reports.html",reports=rows,csrf_token=session.setdefault("messenger_csrf",secrets.token_urlsafe(32)))

@app.route("/admin/messenger/reports/<int:rid>/close",methods=["POST"])
@admin_required
def messenger_report_close(rid):
    messenger_csrf()
    c=db(); c.execute("UPDATE messenger_reports SET status='closed' WHERE id=?",(rid,)); c.commit(); c.close(); return redirect(url_for("messenger_reports"))


# Expanded Messenger directory, private conversations and manually managed groups.
@app.route("/api/messenger/people")
def messenger_people():
    actor=messenger_actor()
    if not actor: abort(401)
    q=request.args.get('q','').strip()[:80]
    c=db(); people=[]
    for r in c.execute("SELECT id,name,student_code FROM students WHERE active=1 ORDER BY name"):
        if actor==('student',int(r['id'])): continue
        label=f"{r['name']} ({r['student_code']})"
        if q and q.casefold() not in label.casefold(): continue
        people.append({'type':'student','id':r['id'],'name':r['name'],'detail':r['student_code'],'photo_url':messenger_photo_url(c,'student',r['id'])})
    for r in c.execute("SELECT id,display_name,username,photo FROM staff_users WHERE active=1 ORDER BY display_name"):
        if actor==('staff',int(r['id'])): continue
        label=f"{r['display_name']} {r['username']}"
        if q and q.casefold() not in label.casefold(): continue
        people.append({'type':'staff','id':r['id'],'name':r['display_name'],'detail':'Staff','photo_url':messenger_photo_url(c,'staff',r['id'])})
    if actor!=('staff',0) and (not q or 'admin' in q.casefold()):
        people.append({'type':'staff','id':0,'name':'NICA Admin','detail':'Administrator','photo_url':messenger_photo_url(c,'staff',0)})
    c.close(); return jsonify(people)

@app.route("/api/messenger/direct",methods=['POST'])
def messenger_direct_any():
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); data=request.get_json(silent=True) or {}
    typ=str(data.get('member_type',''))
    try: mid=int(data.get('member_id',0))
    except (TypeError,ValueError): mid=-1
    if typ not in ('student','staff') or mid<0 or (typ,mid)==actor: abort(400,'Choose another active person.')
    c=db()
    if typ=='student': valid=bool(messenger_student_active(c,mid))
    elif mid==0: valid=True
    else: valid=bool(c.execute("SELECT 1 FROM staff_users WHERE id=? AND active=1",(mid,)).fetchone())
    if not valid: c.close(); abort(404,'Person not found or inactive.')
    if actor[0]=='student' and typ=='student':
        blocked=c.execute("SELECT 1 FROM messenger_blocks WHERE (student_id=? AND blocked_student_id=?) OR (student_id=? AND blocked_student_id=?)",(actor[1],mid,mid,actor[1])).fetchone()
        if blocked: c.close(); abort(403,'This private chat is unavailable.')
    cid=messenger_create_direct(c,actor,(typ,mid)); c.commit(); item=messenger_conversation_json(c,cid,actor); c.close(); return jsonify(item),201

@app.route("/api/messenger/groups",methods=['POST'])
def messenger_create_custom_group():
    actor=messenger_actor()
    if not actor: abort(401)
    if actor[0]!='staff' or not (session.get('admin') or staff_can('communication')): abort(403)
    messenger_csrf(); data=request.get_json(silent=True) or {}
    title=str(data.get('title','')).strip()[:100]
    members=data.get('members',[])
    if not title: abort(400,'Group name is required.')
    if not isinstance(members,list) or len(members)>250: abort(400,'Invalid member selection.')
    c=db(); now=datetime.now(TZ).isoformat()
    cur=c.execute("INSERT INTO messenger_conversations(kind,title,created_by_type,created_by_id,created_at) VALUES('group',?,'staff',?,?)",(title,actor[1],now)); cid=cur.lastrowid
    c.execute("INSERT INTO messenger_members VALUES(?,?,?,'admin',?)",(cid,actor[0],actor[1],now))
    added=set()
    for item in members:
        if not isinstance(item,dict): continue
        typ=item.get('type');
        try: mid=int(item.get('id'))
        except (TypeError,ValueError): continue
        if typ=='student' and messenger_student_active(c,mid): added.add((typ,mid))
        elif typ=='staff' and (mid==0 or c.execute("SELECT 1 FROM staff_users WHERE id=? AND active=1",(mid,)).fetchone()): added.add((typ,mid))
    for typ,mid in added: c.execute("INSERT OR IGNORE INTO messenger_members VALUES(?,?,?,'member',?)",(cid,typ,mid,now))
    c.commit(); item=messenger_conversation_json(c,cid,actor); c.close(); return jsonify(item),201

@app.route("/api/messenger/conversations/<int:cid>/members",methods=['GET','POST','DELETE'])
def messenger_manage_members(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    c=db()
    conv=c.execute("SELECT kind FROM messenger_conversations WHERE id=? AND active=1",(cid,)).fetchone()
    if not conv or not messenger_member(c,cid,actor): c.close(); abort(404)
    if conv['kind']!='group': c.close(); abort(400,'Members can only be managed in groups.')
    if request.method=='GET':
        rows=c.execute("SELECT member_type,member_id,role FROM messenger_members WHERE conversation_id=? ORDER BY role DESC,member_type,member_id",(cid,)).fetchall()
        result=[{'type':r['member_type'],'id':r['member_id'],'name':messenger_member_name(c,r['member_type'],r['member_id']),'role':r['role'],'photo_url':messenger_photo_url(c,r['member_type'],r['member_id'])} for r in rows]
        c.close(); return jsonify(result)
    messenger_csrf()
    mine=c.execute("SELECT role FROM messenger_members WHERE conversation_id=? AND member_type=? AND member_id=?",(cid,actor[0],actor[1])).fetchone()
    if not (mine and mine['role']=='admin') and not session.get('admin'): c.close(); abort(403,'Only group admins can manage members.')
    data=request.get_json(silent=True) or {}
    try: mid=int(data.get('member_id',0))
    except (TypeError,ValueError): c.close(); abort(400)
    typ=data.get('member_type')
    if typ not in ('student','staff'): c.close(); abort(400)
    if request.method=='POST':
        if (typ,mid)==actor and data.get('role')=='member': c.close(); abort(400,'You cannot remove your own group-admin role.')
        valid=bool(messenger_student_active(c,mid)) if typ=='student' else (mid==0 or bool(c.execute("SELECT 1 FROM staff_users WHERE id=? AND active=1",(mid,)).fetchone()))
        if not valid: c.close(); abort(404,'Person not found or inactive.')
        role='admin' if data.get('role')=='admin' else 'member'
        c.execute("INSERT INTO messenger_members VALUES(?,?,?,?,?) ON CONFLICT(conversation_id,member_type,member_id) DO UPDATE SET role=excluded.role",(cid,typ,mid,role,datetime.now(TZ).isoformat()))
    else:
        if (typ,mid)==actor: c.close(); abort(400,'You cannot remove yourself here.')
        c.execute("DELETE FROM messenger_members WHERE conversation_id=? AND member_type=? AND member_id=?",(cid,typ,mid))
    c.commit(); c.close(); return jsonify({'ok':True})

@app.route("/api/messenger/conversations/<int:cid>/settings",methods=["POST"])
def messenger_group_settings(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); data=request.get_json(silent=True) or {}
    title=str(data.get("title","")).strip()[:100]
    c=db(); conv=c.execute("SELECT kind FROM messenger_conversations WHERE id=? AND active=1",(cid,)).fetchone()
    mine=c.execute("SELECT role FROM messenger_members WHERE conversation_id=? AND member_type=? AND member_id=?",(cid,actor[0],actor[1])).fetchone()
    if not conv or conv["kind"]!="group" or not mine or mine["role"]!="admin": c.close(); abort(403,"Only group admins can update group details.")
    if not title: c.close(); abort(400,"Group name is required.")
    c.execute("UPDATE messenger_conversations SET title=?,updated_at=? WHERE id=?",(title,datetime.now(TZ).isoformat(),cid)); c.commit()
    item=messenger_conversation_json(c,cid,actor); c.close(); return jsonify(item)

@app.route("/api/messenger/conversations/<int:cid>/photo",methods=["POST"])
def messenger_group_photo_upload(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); c=db()
    conv=c.execute("SELECT kind,photo_stored FROM messenger_conversations WHERE id=? AND active=1",(cid,)).fetchone()
    mine=c.execute("SELECT role FROM messenger_members WHERE conversation_id=? AND member_type=? AND member_id=?",(cid,actor[0],actor[1])).fetchone()
    if not conv or conv["kind"]!="group" or not mine or mine["role"]!="admin": c.close(); abort(403,"Only group admins can change the group photo.")
    upload=request.files.get("photo")
    if not upload or not upload.filename: c.close(); abort(400,"Choose a group photo.")
    ext=os.path.splitext(secure_filename(upload.filename))[1].lower()
    allowed={".jpg":"image/jpeg",".jpeg":"image/jpeg",".png":"image/png",".webp":"image/webp",".gif":"image/gif"}
    if ext not in allowed: c.close(); abort(400,"Use JPG, PNG, WEBP or GIF.")
    upload.stream.seek(0,os.SEEK_END); size=upload.stream.tell(); upload.stream.seek(0)
    if size>4*1024*1024: c.close(); abort(400,"Group photos must be 4 MB or smaller.")
    head=upload.stream.read(16); upload.stream.seek(0)
    valid=(ext in (".jpg",".jpeg") and head.startswith(b"\xff\xd8\xff")) or (ext==".png" and head.startswith(b"\x89PNG\r\n\x1a\n")) or (ext==".gif" and head.startswith((b"GIF87a",b"GIF89a"))) or (ext==".webp" and head.startswith(b"RIFF") and head[8:12]==b"WEBP")
    if not valid: c.close(); abort(400,"The selected file is not a valid supported image.")
    folder=os.path.join(ROOT,"chat_uploads","group_photos"); os.makedirs(folder,exist_ok=True)
    stored=secrets.token_hex(20)+ext; upload.save(os.path.join(folder,stored))
    old=conv["photo_stored"]
    c.execute("UPDATE messenger_conversations SET photo_stored=?,updated_at=? WHERE id=?",(stored,datetime.now(TZ).isoformat(),cid)); c.commit(); c.close()
    if old:
        try: os.remove(os.path.join(folder,old))
        except OSError: pass
    return jsonify({"ok":True,"photo_url":url_for("messenger_group_photo",cid=cid)})

@app.route("/api/messenger/conversations/<int:cid>/hide",methods=["POST"])
def messenger_hide_conversation(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); c=db()
    if not messenger_member(c,cid,actor): c.close(); abort(404)
    c.execute("INSERT INTO messenger_hidden_conversations VALUES(?,?,?,?) ON CONFLICT(conversation_id,member_type,member_id) DO UPDATE SET hidden_at=excluded.hidden_at",(cid,actor[0],actor[1],datetime.now(TZ).isoformat()))
    c.commit(); c.close(); return jsonify({"ok":True})

@app.route("/api/messenger/conversations/<int:cid>/leave",methods=["POST"])
def messenger_leave_group(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); c=db()
    conv=c.execute("SELECT kind,direct_key FROM messenger_conversations WHERE id=? AND active=1",(cid,)).fetchone()
    mine=c.execute("SELECT role FROM messenger_members WHERE conversation_id=? AND member_type=? AND member_id=?",(cid,actor[0],actor[1])).fetchone()
    if not conv or not mine or conv["kind"]!="group" or (conv["direct_key"] or "").startswith("auto:"):
        c.close(); abort(403,"You cannot leave this conversation.")
    admins=c.execute("SELECT COUNT(*) FROM messenger_members WHERE conversation_id=? AND role='admin'",(cid,)).fetchone()[0]
    if mine["role"]=="admin" and admins<=1:
        c.close(); abort(400,"Promote another group admin before leaving.")
    c.execute("DELETE FROM messenger_members WHERE conversation_id=? AND member_type=? AND member_id=?",(cid,actor[0],actor[1]))
    c.commit(); c.close(); return jsonify({"ok":True})

@app.route("/api/messenger/conversations/<int:cid>/delete",methods=["POST"])
def messenger_delete_group(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    messenger_csrf(); c=db()
    conv=c.execute("SELECT kind,direct_key FROM messenger_conversations WHERE id=? AND active=1",(cid,)).fetchone()
    mine=c.execute("SELECT role FROM messenger_members WHERE conversation_id=? AND member_type=? AND member_id=?",(cid,actor[0],actor[1])).fetchone()
    if not conv or not mine or conv["kind"]!="group" or mine["role"]!="admin" or (conv["direct_key"] or "").startswith("auto:"):
        c.close(); abort(403,"Only a group admin can delete a custom group.")
    c.execute("UPDATE messenger_conversations SET active=0 WHERE id=?",(cid,)); c.commit(); c.close(); return jsonify({"ok":True})

@app.route("/api/messenger/notifications")
def messenger_notifications():
    actor=messenger_actor()
    if not actor: abort(401)
    c=db()
    pref=c.execute("SELECT browser_notifications,sound_enabled FROM messenger_preferences WHERE member_type=? AND member_id=?",actor).fetchone()
    rows=c.execute("SELECT m.id,m.conversation_id,m.body,m.attachment_name,m.created_at,m.sender_type,m.sender_id,cv.kind,cv.title FROM messenger_receipts r JOIN messenger_messages m ON m.id=r.message_id JOIN messenger_conversations cv ON cv.id=m.conversation_id WHERE r.recipient_type=? AND r.recipient_id=? AND r.read_at IS NULL AND NOT(m.sender_type=? AND m.sender_id=?) AND cv.active=1 AND m.deleted_at IS NULL AND NOT EXISTS (SELECT 1 FROM messenger_hidden_conversations h WHERE h.conversation_id=cv.id AND h.member_type=r.recipient_type AND h.member_id=r.recipient_id) ORDER BY m.id DESC LIMIT 15",(actor[0],actor[1],actor[0],actor[1])).fetchall()
    out=[]
    for row in rows:
        if not messenger_member(c,row["conversation_id"],actor): continue
        title=row["title"] if row["kind"]!="direct" else messenger_member_name(c,row["sender_type"],row["sender_id"])
        out.append({"id":row["id"],"conversation_id":row["conversation_id"],"title":title or "NICA Messenger","kind":row["kind"],"body":(row["body"] or row["attachment_name"] or "New attachment")[:140]})
    c.close(); return jsonify({"items":out,"browser":bool(pref and pref["browser_notifications"]),"sound":bool(pref["sound_enabled"]) if pref else True})

@app.route("/api/messenger/preferences",methods=["GET","POST"])
def messenger_preferences():
    actor=messenger_actor()
    if not actor: abort(401)
    c=db()
    if request.method=="GET":
        row=c.execute("SELECT browser_notifications,sound_enabled FROM messenger_preferences WHERE member_type=? AND member_id=?",actor).fetchone(); c.close()
        return jsonify({"browser_notifications":bool(row and row["browser_notifications"]),"sound_enabled":bool(row["sound_enabled"]) if row else True})
    messenger_csrf(); data=request.get_json(silent=True) or {}
    browser=1 if data.get("browser_notifications") else 0; sound=1 if data.get("sound_enabled",True) else 0
    c.execute("INSERT INTO messenger_preferences VALUES(?,?,?,?,?) ON CONFLICT(member_type,member_id) DO UPDATE SET browser_notifications=excluded.browser_notifications,sound_enabled=excluded.sound_enabled,updated_at=excluded.updated_at",(actor[0],actor[1],browser,sound,datetime.now(TZ).isoformat()))
    c.commit(); c.close(); return jsonify({"ok":True})

@app.route("/messenger/group-photo/<int:cid>")
def messenger_group_photo(cid):
    actor=messenger_actor()
    if not actor: abort(401)
    c=db(); row=c.execute("SELECT photo_stored FROM messenger_conversations WHERE id=? AND kind='group' AND active=1",(cid,)).fetchone()
    if not row or not row["photo_stored"] or not messenger_member(c,cid,actor): c.close(); abort(404)
    path=os.path.join(ROOT,"chat_uploads","group_photos",row["photo_stored"]); c.close()
    if not os.path.isfile(path): abort(404)
    return send_file(path,conditional=True,max_age=300)

@app.route("/api/messenger/profile-photo", methods=["GET", "POST", "DELETE"])
def messenger_profile_photo_api():
    actor = messenger_actor()
    if not actor:
        abort(401)
    c = db()
    if actor[0] == "student" and not messenger_student_active(c, actor[1]):
        c.close()
        abort(403, "Your student account is inactive.")
    if actor[0] == "staff" and actor[1] != 0 and not c.execute("SELECT 1 FROM staff_users WHERE id=? AND active=1", (actor[1],)).fetchone():
        c.close()
        abort(403, "Your staff account is inactive.")
    enabled = setting("messenger_manual_photos_enabled") != "0"
    if request.method == "GET":
        stored = messenger_profile_photo_stored(c, actor[0], actor[1])
        override = c.execute(
            "SELECT photo_stored FROM messenger_profile_photos WHERE member_type=? AND member_id=?",
            actor
        ).fetchone()
        c.close()
        return jsonify({
            "photo_url": url_for("messenger_my_avatar", v=stored) if stored else None,
            "has_manual_photo": bool(override),
            "manual_photos_enabled": enabled,
            "can_manage_policy": bool(session.get("admin"))
        })

    messenger_csrf()
    if request.method == "POST":
        if request.form.get("action") == "set_policy":
            if not session.get("admin"):
                c.close()
                abort(403)
            value = "1" if request.form.get("enabled") == "1" else "0"
            c.execute("INSERT INTO settings(key,value) VALUES('messenger_manual_photos_enabled',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (value,))
            c.commit()
            c.close()
            return jsonify({"ok": True, "manual_photos_enabled": value == "1"})

        if not enabled:
            c.close()
            abort(403, "Manual Messenger profile photos are currently disabled by the Main Admin.")
        try:
            stored = messenger_save_profile_photo(request.files.get("photo"))
            old = c.execute(
                "SELECT photo_stored FROM messenger_profile_photos WHERE member_type=? AND member_id=?",
                actor
            ).fetchone()
            c.execute(
                "INSERT INTO messenger_profile_photos(member_type,member_id,photo_stored,updated_at) VALUES(?,?,?,?) "
                "ON CONFLICT(member_type,member_id) DO UPDATE SET photo_stored=excluded.photo_stored,updated_at=excluded.updated_at",
                (actor[0], actor[1], stored, datetime.now(TZ).isoformat())
            )
            c.commit()
            if old and old["photo_stored"]:
                try:
                    os.remove(os.path.join(UPLOAD_DIR, old["photo_stored"]))
                except OSError:
                    pass
            c.close()
            return jsonify({"ok": True, "photo_url": url_for("messenger_my_avatar", v=stored)})
        except ValueError as exc:
            c.close()
            return jsonify({"error": str(exc)}), 400

    # DELETE restores the automatic Student/Staff Management profile photo.
    old = c.execute(
        "SELECT photo_stored FROM messenger_profile_photos WHERE member_type=? AND member_id=?",
        actor
    ).fetchone()
    c.execute("DELETE FROM messenger_profile_photos WHERE member_type=? AND member_id=?", actor)
    c.commit()
    c.close()
    if old and old["photo_stored"]:
        try:
            os.remove(os.path.join(UPLOAD_DIR, old["photo_stored"]))
        except OSError:
            pass
    return jsonify({"ok": True})


@app.route("/messenger/my-avatar")
def messenger_my_avatar():
    actor = messenger_actor()
    if not actor:
        abort(401)
    c = db()
    if actor[0] == "student" and not messenger_student_active(c, actor[1]):
        c.close()
        abort(403)
    if actor[0] == "staff" and actor[1] != 0 and not c.execute("SELECT 1 FROM staff_users WHERE id=? AND active=1", (actor[1],)).fetchone():
        c.close()
        abort(403)
    stored = messenger_profile_photo_stored(c, actor[0], actor[1])
    c.close()
    if not stored:
        abort(404)
    path = os.path.join(UPLOAD_DIR, stored)
    if not os.path.isfile(path):
        abort(404)
    return send_file(path, conditional=True, max_age=60)


@app.route("/messenger/avatar/<member_type>/<int:member_id>")
def messenger_member_avatar(member_type, member_id):
    actor=messenger_actor()
    if not actor or member_type not in ("student", "staff"): abort(404)
    c=db()
    # A profile image is visible only when the viewer shares an active conversation with its owner.
    shared=c.execute("SELECT 1 FROM messenger_members mine JOIN messenger_members other ON other.conversation_id=mine.conversation_id JOIN messenger_conversations cv ON cv.id=mine.conversation_id WHERE mine.member_type=? AND mine.member_id=? AND other.member_type=? AND other.member_id=? AND cv.active=1 LIMIT 1",(actor[0],actor[1],member_type,member_id)).fetchone()
    if not shared: c.close(); abort(404)
    stored = messenger_profile_photo_stored(c, member_type, member_id)
    if member_type=="student":
        row=c.execute("SELECT active FROM students WHERE id=?",(member_id,)).fetchone()
        if not row or not row["active"]:
            c.close(); abort(404)
    elif int(member_id) != 0:
        row=c.execute("SELECT active FROM staff_users WHERE id=?",(member_id,)).fetchone()
        if not row or not row["active"]:
            c.close(); abort(404)
    c.close()
    if not stored: abort(404)
    path=os.path.join(UPLOAD_DIR,stored)
    if not os.path.isfile(path): abort(404)
    return send_file(path,conditional=True,max_age=120)

@app.route("/student/photo")
def student_photo():
    sid=session.get("student_id")
    if not sid: abort(403)
    c=db(); row=c.execute("SELECT photo,active FROM students WHERE id=?",(sid,)).fetchone(); c.close()
    if not row or not row["active"]:
        session.pop("student_id", None)
        return redirect(url_for("student_login"))
    if not row["photo"]: abort(404)
    return send_file(os.path.join(UPLOAD_DIR,row["photo"]))

@app.route("/student/document/<int:doc_id>")
def student_document(doc_id):
    sid=session.get("student_id")
    if not sid: return redirect(url_for("student_login"))
    c=db()
    active=c.execute("SELECT active FROM students WHERE id=?",(sid,)).fetchone()
    if not active or not active["active"]:
        c.close()
        session.pop("student_id", None)
        return redirect(url_for("student_login"))
    doc=c.execute("SELECT * FROM student_documents WHERE id=? AND student_id=?",(doc_id,sid)).fetchone()
    c.close()
    if not doc: abort(404)
    return send_file(os.path.join(UPLOAD_DIR,doc["stored_name"]),as_attachment=False,download_name=doc["filename"])

@app.route("/student/logout")
def student_logout(): session.pop("student_id",None); return redirect(url_for("home"))


@app.route("/admin/holidays", methods=["GET", "POST"])
@admin_required
def holidays():
    c = db()

    def save_holiday(day_value, title):
        c.execute(
            "INSERT INTO holidays(day,title) VALUES (?,?)",
            (day_value, title)
        )

        # Preserve the existing rule: convert absent records on a holiday to H.
        absent_records = c.execute(
            "SELECT id, student_id FROM attendance WHERE day=? AND status='A'",
            (day_value,)
        ).fetchall()

        for record in absent_records:
            c.execute("""
                INSERT INTO attendance_changes
                (attendance_id, student_id, old_day, new_day,
                 old_status, new_status, changed_at, changed_by)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                record["id"], record["student_id"],
                day_value, day_value, "A", "H",
                datetime.now(TZ).isoformat(timespec="seconds"),
                "admin"
            ))

        c.execute(
            "UPDATE attendance SET status='H' WHERE day=? AND status='A'",
            (day_value,)
        )

    if request.method == "POST":
        action = request.form.get("action", "add")
        title = request.form.get("title", "").strip()

        try:
            if action == "add":
                day_value = request.form.get("day", "").strip()
                date.fromisoformat(day_value)
                if not title:
                    raise ValueError

                save_holiday(day_value, title)
                c.commit()
                flash("Holiday added successfully. Existing absent records updated to Holiday.", "success")

            elif action == "bulk":
                if not title:
                    raise ValueError

                dates_text = request.form.get("bulk_dates", "")
                dates = list(dict.fromkeys(
                    line.strip() for line in dates_text.splitlines()
                    if line.strip()
                ))
                if not dates:
                    raise ValueError

                # Validate every date before saving any of them.
                for day_value in dates:
                    date.fromisoformat(day_value)

                added = skipped = 0
                for day_value in dates:
                    try:
                        save_holiday(day_value, title)
                        added += 1
                    except sqlite3.IntegrityError:
                        skipped += 1

                c.commit()
                flash(
                    f"Bulk entry complete: {added} holiday(s) added; {skipped} existing date(s) skipped.",
                    "success" if added else "error"
                )

            elif action == "range":
                start_day = request.form.get("start_day", "").strip()
                end_day = request.form.get("end_day", "").strip()
                start = date.fromisoformat(start_day)
                end = date.fromisoformat(end_day)

                if not title or end < start or (end - start).days > 365:
                    raise ValueError

                added = skipped = 0
                current = start
                while current <= end:
                    day_value = current.isoformat()
                    try:
                        save_holiday(day_value, title)
                        added += 1
                    except sqlite3.IntegrityError:
                        skipped += 1
                    current += timedelta(days=1)

                c.commit()
                flash(
                    f"Date range complete: {added} holiday(s) added; {skipped} existing date(s) skipped.",
                    "success" if added else "error"
                )

            elif action == "update":
                old_day = request.form.get("old_day", "").strip()
                day_value = request.form.get("day", "").strip()
                date.fromisoformat(day_value)
                if not title:
                    raise ValueError

                result = c.execute(
                    "UPDATE holidays SET day=?, title=? WHERE day=?",
                    (day_value, title, old_day)
                )
                if result.rowcount:
                    c.commit()
                    flash("Holiday updated successfully.", "success")
                else:
                    c.rollback()
                    flash("Holiday was not found.", "error")

        except ValueError:
            c.rollback()
            flash("Please enter a holiday name and valid date(s). Check that the end date is not before the start date.", "error")
        except sqlite3.IntegrityError:
            c.rollback()
            flash("A holiday already exists for one of those dates.", "error")
        except Exception:
            c.rollback()
            flash("Unable to save holidays. Please check the information and try again.", "error")

        c.close()
        return redirect(url_for("holidays"))

    today = datetime.now(TZ).date().isoformat()
    rows = c.execute(
        "SELECT day,title FROM holidays ORDER BY day DESC"
    ).fetchall()
    upcoming = c.execute(
        "SELECT day,title FROM holidays WHERE day>=? ORDER BY day",
        (today,)
    ).fetchall()
    c.close()

    return render_template(
        "holidays.html",
        rows=rows,
        upcoming=upcoming,
        today=today
    )
@app.route("/admin/holidays/delete", methods=["POST"])
@admin_required
def delete_holiday():
    day_value=request.form.get("day","").strip()
    c=db()
    c.execute("DELETE FROM holidays WHERE day=?",(day_value,))
    c.commit()
    c.close()
    flash("Holiday deleted. Existing attendance records, if any, were not changed.","success")
    return redirect(url_for("holidays"))

@app.route("/admin/backups",methods=["GET","POST"])
@admin_required
def database_backups():
    if request.method=="POST":
        action=request.form.get("action")
        if action=="create":
            path=create_db_backup(); flash("Backup created: "+os.path.basename(path),"success")
        elif action=="restore":
            f=request.files.get("backup_file")
            if not f or not f.filename: flash("Choose a backup .db file.","error")
            else:
                incoming=os.path.join(BACKUP_DIR,"restore_incoming_"+secrets.token_hex(8)); os.makedirs(incoming,exist_ok=True)
                uploaded=os.path.join(incoming,secure_filename(f.filename)); f.save(uploaded)
                tmpdb=os.path.join(incoming,"nica.db")
                try:
                    if uploaded.lower().endswith(".zip"):
                        with zipfile.ZipFile(uploaded) as z:
                            names=z.namelist()
                            if any(n.startswith("/") or ".." in n.split("/") for n in names): raise ValueError("Unsafe backup archive")
                            if "nica.db" not in names: raise ValueError("Backup ZIP does not contain nica.db")
                            z.extract("nica.db",incoming)
                            for n in names:
                                if (n.startswith("student_uploads/") or n.startswith("recipe_uploads/")) and not n.endswith("/"):
                                    z.extract(n,incoming)
                    elif uploaded.lower().endswith(".db"):
                        shutil.copy2(uploaded,tmpdb)
                    else: raise ValueError("Choose a .zip full backup or legacy .db backup")
                    test=sqlite3.connect(tmpdb); ok=test.execute("PRAGMA integrity_check").fetchone()[0]=="ok"; test.close()
                    if not ok: raise ValueError("Database integrity check failed")
                    create_db_backup()
                    os.replace(tmpdb,DB)
                    restored_uploads=os.path.join(incoming,"student_uploads")
                    if os.path.isdir(restored_uploads):
                        if os.path.isdir(UPLOAD_DIR): shutil.rmtree(UPLOAD_DIR)
                        shutil.copytree(restored_uploads,UPLOAD_DIR)
                    restored_recipes=os.path.join(incoming,"recipe_uploads")
                    if os.path.isdir(restored_recipes):
                        if os.path.isdir(RECIPE_DIR): shutil.rmtree(RECIPE_DIR)
                        shutil.copytree(restored_recipes,RECIPE_DIR)
                    flash("Database restored successfully. A safety backup of the previous data was created first.","success")
                except Exception as e:
                    flash("Restore failed: "+str(e),"error")
                finally: shutil.rmtree(incoming,ignore_errors=True)
        return redirect(url_for("database_backups"))
    files=[]
    for name in sorted(os.listdir(BACKUP_DIR),reverse=True):
        path=os.path.join(BACKUP_DIR,name)
        if name.endswith((".db",".zip")) and os.path.isfile(path): files.append({"name":name,"size":round(os.path.getsize(path)/1024,1),"modified":datetime.fromtimestamp(os.path.getmtime(path),TZ).strftime("%Y-%m-%d %H:%M")})
    return render_template("backups.html",files=files)

@app.route("/admin/backups/download/<path:name>")
@admin_required
def download_backup(name):
    safe=os.path.basename(name); path=os.path.join(BACKUP_DIR,safe)
    if not safe.endswith((".db",".zip")) or not os.path.isfile(path): abort(404)
    return send_file(path,as_attachment=True,download_name=safe)


@app.route("/admin/communication", methods=["GET", "POST"])
@admin_required
def communication_centre():
    c = db()
    courses = c.execute("SELECT id, name FROM courses ORDER BY name").fetchall()
    batches = c.execute("SELECT b.id, b.name, b.course_id, co.name course_name FROM batches b JOIN courses co ON co.id=b.course_id ORDER BY co.name,b.name").fetchall()
    prepared = []
    missing_phone = []
    message = ""
    selected_mode = "selected"
    selected_course = ""
    selected_batch = ""
    if request.method == "POST":
        message = request.form.get("message", "").strip()
        selected_mode = request.form.get("recipient_mode", "selected")
        selected_course = request.form.get("course_id", "")
        selected_batch = request.form.get("batch_id", "")
        if not message or len(message) > 1500:
            flash("Enter a message of 1–1500 characters.", "error")
        else:
            if selected_mode == "all":
                recipients = c.execute("SELECT s.id,s.name,s.student_code,s.phone,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.active=1 ORDER BY s.name").fetchall()
            elif selected_mode == "course" and selected_course.isdigit():
                recipients = c.execute("SELECT s.id,s.name,s.student_code,s.phone,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.active=1 AND s.course_id=? ORDER BY s.name", (int(selected_course),)).fetchall()
            elif selected_mode == "batch" and selected_batch.isdigit():
                recipients = c.execute("SELECT s.id,s.name,s.student_code,s.phone,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.active=1 AND s.batch_id=? ORDER BY s.name", (int(selected_batch),)).fetchall()
            elif selected_mode == "selected":
                ids = [int(x) for x in request.form.getlist("student_ids") if x.isdigit()]
                if ids:
                    marks = ",".join("?" for _ in ids)
                    recipients = c.execute("SELECT s.id,s.name,s.student_code,s.phone,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.active=1 AND s.id IN ("+marks+") ORDER BY s.name", ids).fetchall()
                else:
                    recipients = []
            else:
                recipients = []
                flash("Choose a valid recipient group.", "error")
            if not recipients:
                flash("No active students matched your selection.", "error")
            else:
                for student in recipients:
                    raw = re.sub(r"\D", "", student["phone"] or "")
                    if raw.startswith("00"):
                        raw = raw[2:]
                    if raw.startswith("0"):
                        raw = "977" + raw[1:]
                    elif len(raw) == 10 and raw.startswith(("97", "98")):
                        raw = "977" + raw
                    if not raw:
                        missing_phone.append(student)
                        continue
                    personalized = message.replace("{name}", student["name"] or "").replace("{student_id}", student["student_code"] or "").replace("{course}", student["course"] or "").replace("{batch}", student["batch"] or "")
                    prepared.append({"id": student["id"], "name": student["name"], "student_code": student["student_code"], "phone": student["phone"], "url": "https://wa.me/" + raw + "?text=" + quote(personalized)})
                if prepared:
                    flash(str(len(prepared)) + " WhatsApp message(s) prepared. Open each chat and press Send in WhatsApp.", "success")
                if missing_phone:
                    flash(str(len(missing_phone)) + " selected student(s) have no phone number saved.", "error")
    students = c.execute("SELECT s.id,s.name,s.student_code,s.phone,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.active=1 ORDER BY s.name").fetchall()
    c.close()
    return render_template("communication_centre.html", courses=courses, batches=batches, students=students, prepared=prepared, missing_phone=missing_phone, message=message, selected_mode=selected_mode, selected_course=selected_course, selected_batch=selected_batch)


# ---------------- Cashbook / Daily Cash Reconciliation ----------------
CASH_DENOMINATIONS=(1000,500,100,50,20,10,5,2,1)

def cashbook_day_summary(c, day_value):
    day_row=c.execute("SELECT * FROM cashbook_days WHERE day=?",(day_value,)).fetchone()
    previous=c.execute("""SELECT day FROM (
        SELECT day FROM cashbook_days WHERE day<?
        UNION SELECT day FROM cashbook_entries WHERE day<?
    ) ORDER BY day DESC LIMIT 1""",(day_value,day_value)).fetchone()
    if previous:
        prior=cashbook_day_summary(c,previous["day"])
        opening_cash=prior["remaining_balance"]
    elif day_row:
        opening_cash=float(day_row["opening_cash"] or 0)
    else:
        opening_cash=0.0

    # The cashbook is cash-only. Older BANK entries are retained in the database
    # for record preservation but are not included in this cash ledger.
    entries=c.execute("""SELECT * FROM cashbook_entries
        WHERE day=? AND payment_mode='CASH' ORDER BY id""",(day_value,)).fetchall()
    cash_in=sum(float(x["amount"]) for x in entries if x["entry_type"]=="IN")
    cash_out=sum(float(x["amount"]) for x in entries if x["entry_type"]=="OUT")
    remaining_balance=opening_cash+cash_in-cash_out
    return {"day":day_value,"opening_cash":opening_cash,"cash_in":cash_in,
            "cash_out":cash_out,"remaining_balance":remaining_balance,
            "closing_cash":remaining_balance,"entries":entries,"day_row":day_row}

@app.route("/admin/cashbook",methods=["GET","POST"])
@admin_required
def cashbook():
    selected=request.values.get("day","").strip()
    try: selected=date.fromisoformat(selected).isoformat() if selected else datetime.now(TZ).date().isoformat()
    except ValueError: selected=datetime.now(TZ).date().isoformat()
    c=db()
    if request.method=="POST":
        action=request.form.get("action","entry")
        try:
            if action=="entry":
                entry_type=request.form.get("entry_type","").upper()
                particulars=request.form.get("particulars","").strip()
                amount=float(request.form.get("amount","0"))
                if entry_type not in ("IN","OUT") or not particulars or not (0<amount<=1000000000): raise ValueError
                c.execute("INSERT INTO cashbook_entries(day,entry_type,particulars,payment_mode,amount,created_at) VALUES (?,?,?,?,?,?)",
                          (selected,entry_type,particulars,"CASH",amount,datetime.now(TZ).isoformat()))
                c.commit(); flash("Cashbook transaction added.","success")
            elif action=="day_details":
                summary=cashbook_day_summary(c,selected)
                prior_day=c.execute("""SELECT day FROM (
                    SELECT day FROM cashbook_days WHERE day<?
                    UNION SELECT day FROM cashbook_entries WHERE day<?
                ) ORDER BY day DESC LIMIT 1""",(selected,selected)).fetchone()
                if prior_day:
                    opening_cash=summary["opening_cash"]
                else:
                    opening_cash=float(request.form.get("opening_amount","0") or 0)
                    if opening_cash<0: raise ValueError
                denominations={}
                for denom in CASH_DENOMINATIONS:
                    count=int(request.form.get("denom_"+str(denom),"0") or 0)
                    if count<0 or count>1000000: raise ValueError
                    denominations[str(denom)]=count
                account_values=[float(request.form.get(k,"0") or 0) for k in ("pramila_balance","anil_balance","esewa_balance")]
                if min(account_values)<0: raise ValueError
                counted_cash=sum(d*denominations[str(d)] for d in CASH_DENOMINATIONS)
                cash_hand=summary["remaining_balance"]
                personal_cash=max(0.0,counted_cash-cash_hand+account_values[0]+account_values[2])
                c.execute("""INSERT INTO cashbook_days(day,opening_cash,opening_bank,opening_balance_type,denominations_json,pramila_balance,anil_balance,esewa_balance,note,personal_cash)
                    VALUES (?,?,0,'CASH',?,?,?,?,?,?) ON CONFLICT(day) DO UPDATE SET
                    opening_cash=excluded.opening_cash,denominations_json=excluded.denominations_json,
                    pramila_balance=excluded.pramila_balance,anil_balance=excluded.anil_balance,
                    esewa_balance=excluded.esewa_balance,note=excluded.note,personal_cash=excluded.personal_cash""",
                    (selected,opening_cash,json.dumps(denominations),*account_values,request.form.get("note","").strip()[:2000],personal_cash))
                c.commit(); flash("Cashbook daily details saved.","success")
            elif action=="delete_entry":
                c.execute("DELETE FROM cashbook_entries WHERE id=? AND day=? AND payment_mode='CASH'",(request.form.get("entry_id",type=int),selected))
                c.commit(); flash("Cashbook entry deleted.","success")
            else: raise ValueError
        except (ValueError,TypeError):
            c.rollback(); flash("Please enter valid transaction details and non-negative amounts.","error")
        c.close()
        return redirect(url_for("cashbook",day=selected))

    summary=cashbook_day_summary(c,selected)
    prior_day=c.execute("""SELECT day FROM (
        SELECT day FROM cashbook_days WHERE day<?
        UNION SELECT day FROM cashbook_entries WHERE day<?
    ) ORDER BY day DESC LIMIT 1""",(selected,selected)).fetchone()
    opening_auto=bool(prior_day)
    day_row=summary["day_row"]
    opening_amount=summary["opening_cash"]

    # Carry forward the latest saved account balances and denomination counts
    # into a new day. Today's saved values take priority when editing an
    # already-recorded day. Only cashbook_days rows contain these snapshots;
    # transaction-only days must not reset the carried-forward values to zero.
    previous_details=c.execute(
        "SELECT * FROM cashbook_days WHERE day<? ORDER BY day DESC LIMIT 1",
        (selected,)
    ).fetchone()
    source_details=day_row if day_row else previous_details
    denominations=json.loads(source_details["denominations_json"] or "{}") if source_details else {}
    account_values={"pramila_balance":float(source_details["pramila_balance"] or 0) if source_details else 0,
                    "anil_balance":float(source_details["anil_balance"] or 0) if source_details else 0,
                    "esewa_balance":float(source_details["esewa_balance"] or 0) if source_details else 0,
                    "personal_cash":float(source_details["personal_cash"] or 0) if source_details and "personal_cash" in source_details.keys() else 0,
                    "note":day_row["note"] if day_row else ""}
    denom_rows=[{"value":d,"count":int(denominations.get(str(d),0)),"total":d*int(denominations.get(str(d),0))} for d in CASH_DENOMINATIONS]
    cash_count_total=sum(x["total"] for x in denom_rows)
    cash_hand=summary["remaining_balance"]-account_values["pramila_balance"]-account_values["esewa_balance"]
    account_values["personal_cash"]=max(0.0,cash_count_total-cash_hand)
    recent_days=c.execute("SELECT day FROM cashbook_days UNION SELECT DISTINCT day FROM cashbook_entries ORDER BY day DESC LIMIT 20").fetchall()
    c.close()
    return render_template("cashbook.html",summary=summary,selected=selected,denom_rows=denom_rows,cash_count_total=cash_count_total,
                           account_values=account_values,recent_days=recent_days,opening_auto=opening_auto,opening_amount=opening_amount,
                           cash_hand=cash_hand)

# ---------------- Cashbook Monthly / Yearly Financial Reports ----------------
def cashbook_particulars_summary(c, start_day, end_day):
    """Group cashbook transactions by their recorded particulars for analysis."""
    return c.execute("""SELECT entry_type, TRIM(particulars) AS particulars,
        COUNT(*) AS transaction_count, COALESCE(SUM(amount),0) AS total_amount
        FROM cashbook_entries
        WHERE payment_mode='CASH' AND day BETWEEN ? AND ?
        GROUP BY entry_type, TRIM(particulars) COLLATE NOCASE
        ORDER BY entry_type, total_amount DESC, particulars COLLATE NOCASE""",
        (start_day, end_day)).fetchall()

def cashbook_period_summary(c, start_day, end_day):
    opening=cashbook_day_summary(c,start_day)["opening_cash"]
    rows=c.execute("""SELECT day,
        SUM(CASE WHEN entry_type='IN' THEN amount ELSE 0 END) cash_in,
        SUM(CASE WHEN entry_type='OUT' THEN amount ELSE 0 END) cash_out
        FROM cashbook_entries WHERE payment_mode='CASH' AND day BETWEEN ? AND ?
        GROUP BY day ORDER BY day""",(start_day,end_day)).fetchall()
    total_in=sum(float(r["cash_in"] or 0) for r in rows)
    total_out=sum(float(r["cash_out"] or 0) for r in rows)
    ending=opening+total_in-total_out
    return {"opening":opening,"cash_in":total_in,"cash_out":total_out,"remaining":ending,"days":rows}

@app.route("/admin/cashbook/reports")
@admin_required
def cashbook_reports():
    today=datetime.now(TZ).date()
    try: year=int(request.args.get("year",today.year)); month=int(request.args.get("month",today.month))
    except (TypeError,ValueError): year,month=today.year,today.month
    if year<2000 or year>2100: year=today.year
    if month<1 or month>12: month=today.month
    c=db()
    month_start=date(year,month,1)
    month_end=date(year,month,calendar.monthrange(year,month)[1])
    monthly=cashbook_period_summary(c,month_start.isoformat(),month_end.isoformat())
    daily=[]
    days=c.execute("""SELECT day FROM cashbook_days WHERE day BETWEEN ? AND ?
        UNION SELECT DISTINCT day FROM cashbook_entries WHERE day BETWEEN ? AND ? ORDER BY day""",
        (month_start.isoformat(),month_end.isoformat(),month_start.isoformat(),month_end.isoformat())).fetchall()
    for row in days:
        sm=cashbook_day_summary(c,row["day"])
        daily.append(sm)
    yearly=[]
    year_start=date(year,1,1); year_end=date(year,12,31)
    for m in range(1,13):
        ms=date(year,m,1); me=date(year,m,calendar.monthrange(year,m)[1])
        yearly.append({"month":calendar.month_name[m],"month_no":m,**cashbook_period_summary(c,ms.isoformat(),me.isoformat())})
    annual={"opening":yearly[0]["opening"],"cash_in":sum(x["cash_in"] for x in yearly),
            "cash_out":sum(x["cash_out"] for x in yearly)}
    annual["remaining"]=annual["opening"]+annual["cash_in"]-annual["cash_out"]
    monthly_particulars=cashbook_particulars_summary(c,month_start.isoformat(),month_end.isoformat())
    yearly_particulars=cashbook_particulars_summary(c,year_start.isoformat(),year_end.isoformat())
    c.close()
    return render_template("cashbook_reports.html",year=year,month=month,month_name=calendar.month_name[month],
        monthly=monthly,daily=daily,yearly=yearly,annual=annual,monthly_particulars=monthly_particulars,
        yearly_particulars=yearly_particulars,years=range(max(2000,year-5),min(2100,year+5)+1))

@app.route("/admin/cashbook/reports/export")
@admin_required
def export_cashbook_reports():
    today=datetime.now(TZ).date()
    try: year=int(request.args.get("year",today.year)); month=int(request.args.get("month",today.month))
    except (TypeError,ValueError): year,month=today.year,today.month
    if year<2000 or year>2100 or month<1 or month>12: abort(400)
    mode=request.args.get("period","month")
    c=db(); wb=Workbook(); ws=wb.active
    if mode=="year":
        ws.title="Yearly Cash Report"; ws.append(["Month","Opening Cash","Total Cash In","Total Cash Out","Remaining Balance"])
        annual_in=annual_out=0; opening=None
        for m in range(1,13):
            ms=date(year,m,1); me=date(year,m,calendar.monthrange(year,m)[1])
            x=cashbook_period_summary(c,ms.isoformat(),me.isoformat())
            if opening is None: opening=x["opening"]
            annual_in+=x["cash_in"]; annual_out+=x["cash_out"]
            ws.append([calendar.month_name[m],x["opening"],x["cash_in"],x["cash_out"],x["remaining"]])
        ws.append(["YEAR TOTAL",opening or 0,annual_in,annual_out,(opening or 0)+annual_in-annual_out])
        filename=f"NICA_Cashbook_Year_{year}.xlsx"
    else:
        ws.title="Monthly Cash Report"; ws.append(["Date","Opening Cash","Cash In","Cash Out","Remaining Balance"])
        ms=date(year,month,1); me=date(year,month,calendar.monthrange(year,month)[1])
        days=c.execute("""SELECT day FROM cashbook_days WHERE day BETWEEN ? AND ? UNION SELECT DISTINCT day FROM cashbook_entries WHERE day BETWEEN ? AND ? ORDER BY day""",
            (ms.isoformat(),me.isoformat(),ms.isoformat(),me.isoformat())).fetchall()
        for row in days:
            x=cashbook_day_summary(c,row["day"])
            ws.append([row["day"],x["opening_cash"],x["cash_in"],x["cash_out"],x["remaining_balance"]])
        total=cashbook_period_summary(c,ms.isoformat(),me.isoformat())
        ws.append(["MONTH TOTAL",total["opening"],total["cash_in"],total["cash_out"],total["remaining"]])
        filename=f"NICA_Cashbook_{year}_{month:02d}.xlsx"
    # Add an analysis sheet grouped by transaction particulars, without changing source records.
    if mode=="year":
        period_start=date(year,1,1).isoformat(); period_end=date(year,12,31).isoformat()
        summary_title="Yearly Particulars"
    else:
        period_start=date(year,month,1).isoformat()
        period_end=date(year,month,calendar.monthrange(year,month)[1]).isoformat()
        summary_title="Monthly Particulars"
    summary_ws=wb.create_sheet(summary_title)
    summary_ws.append(["Type","Particulars","Transactions","Total Amount (NPR)"])
    for item in cashbook_particulars_summary(c,period_start,period_end):
        summary_ws.append(["Cash In" if item["entry_type"]=="IN" else "Cash Out",
                           item["particulars"],item["transaction_count"],item["total_amount"]])
    c.close()
    for sheet in wb.worksheets:
        for cell in sheet[1]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="8062B3")
        sheet.freeze_panes="A2"; sheet.auto_filter.ref=sheet.dimensions
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                if cell.column in (2,4) and isinstance(cell.value,(int,float)) and sheet is summary_ws and cell.column==4:
                    cell.number_format='"Rs. "#,##0.00'
        for col in sheet.columns:
            letter=get_column_letter(col[0].column); sheet.column_dimensions[letter].width=min(34,max(15,max(len(str(x.value or "")) for x in col)+2))
    for cell in ws[1]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="8062B3")
    for row in ws.iter_rows(min_row=2,min_col=2):
        for cell in row: cell.number_format='"Rs. "#,##0.00'
    ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
    for col in ws.columns:
        letter=get_column_letter(col[0].column); ws.column_dimensions[letter].width=min(28,max(15,max(len(str(x.value or "")) for x in col)+2))
    output=BytesIO(); wb.save(output); output.seek(0)
    return send_file(output,as_attachment=True,download_name=filename,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---------------- Inventory / Stock In, Out and Balance ----------------
@app.route("/admin/inventory",methods=["GET","POST"])
@admin_required
def inventory():
    c=db()
    if request.method=="POST":
        action=request.form.get("action","")
        try:
            if action=="save_item":
                name=request.form.get("name","").strip(); unit=request.form.get("unit","piece").strip()
                opening=float(request.form.get("opening_stock","0") or 0)
                reorder=float(request.form.get("reorder_level","0") or 0); price=float(request.form.get("price","0") or 0)
                item_id=request.form.get("item_id",type=int)
                if (not name or len(name)>120 or not unit or len(unit)>30
                    or not all(math.isfinite(x) for x in (opening,reorder,price))
                    or min(opening,reorder,price)<0):
                    raise ValueError
                if item_id:
                    existing_item=c.execute("SELECT id FROM stock_items WHERE id=?",(item_id,)).fetchone()
                    if not existing_item: raise ValueError
                    movement_net=float(c.execute("SELECT COALESCE(SUM(CASE WHEN movement_type='IN' THEN quantity ELSE -quantity END),0) FROM stock_movements WHERE item_id=?",(item_id,)).fetchone()[0] or 0)
                    if opening + movement_net < -0.000001:
                        raise ValueError
                    c.execute("UPDATE stock_items SET name=?,unit=?,opening_stock=?,reorder_level=?,price=? WHERE id=?",(name,unit,opening,reorder,price,item_id))
                else:
                    named_item=c.execute("SELECT id FROM stock_items WHERE name=? COLLATE NOCASE",(name,)).fetchone()
                    if named_item:
                        named_net=float(c.execute("SELECT COALESCE(SUM(CASE WHEN movement_type='IN' THEN quantity ELSE -quantity END),0) FROM stock_movements WHERE item_id=?",(named_item["id"],)).fetchone()[0] or 0)
                        if opening + named_net < -0.000001:
                            raise ValueError
                        c.execute("UPDATE stock_items SET unit=?,opening_stock=?,reorder_level=?,price=? WHERE id=?",(unit,opening,reorder,price,named_item["id"]))
                    else:
                        c.execute("INSERT INTO stock_items(name,unit,opening_stock,reorder_level,price) VALUES (?,?,?,?,?)",(name,unit,opening,reorder,price))
                c.commit(); flash("Stock item saved.","success")
            elif action=="movement":
                item_id=request.form.get("item_id",type=int); day_value=request.form.get("day") or datetime.now(TZ).date().isoformat()
                date.fromisoformat(day_value); movement=request.form.get("movement_type","").upper()
                quantity=float(request.form.get("quantity","0")); price=float(request.form.get("movement_price","0") or 0)
                note=request.form.get("note","").strip()[:1000]
                item=c.execute("SELECT id,opening_stock FROM stock_items WHERE id=? AND active=1",(item_id,)).fetchone()
                if (not item or movement not in ("IN","OUT")
                    or not math.isfinite(quantity) or not math.isfinite(price)
                    or quantity<=0 or quantity>100000000 or price<0):
                    raise ValueError
                if movement=="OUT":
                    # Validate stock on the selected transaction date, not against
                    # today's total. This prevents backdated issues creating a
                    # negative historical balance.
                    current=float(item["opening_stock"] or 0)+float(c.execute("""
                        SELECT COALESCE(SUM(CASE WHEN movement_type='IN' THEN quantity ELSE -quantity END),0)
                        FROM stock_movements WHERE item_id=? AND day<=?
                    """,(item_id,day_value)).fetchone()[0] or 0)
                    if quantity>current + 0.000001: raise ValueError
                c.execute("INSERT INTO stock_movements(item_id,day,movement_type,quantity,price,note,created_at) VALUES (?,?,?,?,?,?,?)",
                          (item_id,day_value,movement,quantity,price,note,datetime.now(TZ).isoformat()))
                if movement=="IN" and price>0: c.execute("UPDATE stock_items SET price=? WHERE id=?",(price,item_id))
                c.commit(); flash("Stock movement recorded.","success")
            elif action=="delete_movement":
                movement_id=request.form.get("movement_id",type=int)
                movement_row=c.execute("SELECT item_id,movement_type,quantity FROM stock_movements WHERE id=?",(movement_id,)).fetchone()
                if not movement_row:
                    raise ValueError
                if movement_row["movement_type"]=="IN":
                    item_row=c.execute("SELECT opening_stock FROM stock_items WHERE id=?",(movement_row["item_id"],)).fetchone()
                    other_net=float(c.execute("""
                        SELECT COALESCE(SUM(CASE WHEN movement_type='IN' THEN quantity ELSE -quantity END),0)
                        FROM stock_movements WHERE item_id=? AND id<>?
                    """,(movement_row["item_id"],movement_id)).fetchone()[0] or 0)
                    if float(item_row["opening_stock"] or 0)+other_net < -0.000001:
                        raise ValueError
                c.execute("DELETE FROM stock_movements WHERE id=?",(movement_id,))
                c.commit(); flash("Stock movement deleted.","success")
            elif action=="deactivate_item":
                c.execute("UPDATE stock_items SET active=0 WHERE id=?",(request.form.get("item_id",type=int),))
                c.commit(); flash("Stock item archived; its movement history was kept.","success")
            else: raise ValueError
        except sqlite3.IntegrityError:
            c.rollback(); flash("That stock item name already exists.","error")
        except (ValueError,TypeError):
            c.rollback(); flash("Please check the item, date, quantity and price. Stock Out cannot exceed available stock.","error")
        c.close(); return redirect(url_for("inventory"))
    rows=c.execute("""SELECT i.*,
        i.opening_stock + COALESCE(SUM(CASE WHEN m.movement_type='IN' THEN m.quantity WHEN m.movement_type='OUT' THEN -m.quantity ELSE 0 END),0) balance,
        COALESCE(SUM(CASE WHEN m.movement_type='IN' THEN m.quantity ELSE 0 END),0) stock_in,
        COALESCE(SUM(CASE WHEN m.movement_type='OUT' THEN m.quantity ELSE 0 END),0) stock_out,
        COALESCE((SELECT m2.quantity FROM stock_movements m2 WHERE m2.item_id=i.id AND m2.movement_type='IN' ORDER BY m2.day DESC,m2.id DESC LIMIT 1),0) new_remaining_stock
        FROM stock_items i LEFT JOIN stock_movements m ON m.item_id=i.id WHERE i.active=1 GROUP BY i.id ORDER BY i.name""").fetchall()
    items=c.execute("SELECT id,name,unit,price FROM stock_items WHERE active=1 ORDER BY name").fetchall()
    stock_in=c.execute("SELECT m.*,i.name item_name,i.unit FROM stock_movements m JOIN stock_items i ON i.id=m.item_id WHERE m.movement_type='IN' ORDER BY m.day DESC,m.id DESC LIMIT 100").fetchall()
    stock_out=c.execute("SELECT m.*,i.name item_name,i.unit FROM stock_movements m JOIN stock_items i ON i.id=m.item_id WHERE m.movement_type='OUT' ORDER BY m.day DESC,m.id DESC LIMIT 100").fetchall()
    c.close()
    return render_template("inventory.html",rows=rows,items=items,stock_in=stock_in,stock_out=stock_out,today=datetime.now(TZ).date().isoformat())


@app.route("/admin/inventory/reorder")
@admin_required
def inventory_reorder():
    c=db()
    rows=c.execute("""SELECT i.id,i.name,i.unit,i.reorder_level,i.price,
        i.opening_stock + COALESCE(SUM(CASE WHEN m.movement_type='IN' THEN m.quantity WHEN m.movement_type='OUT' THEN -m.quantity ELSE 0 END),0) AS balance
        FROM stock_items i LEFT JOIN stock_movements m ON m.item_id=i.id
        WHERE i.active=1 GROUP BY i.id
        HAVING balance <= i.reorder_level
        ORDER BY (i.reorder_level-balance) DESC, i.name COLLATE NOCASE""").fetchall()
    c.close()
    if request.args.get('format')=='xlsx':
        wb=Workbook(); ws=wb.active; ws.title='Reorder List'
        ws.append(['No.','Item','Available Stock','Reorder Level','Suggested Purchase','Unit','Last Recorded Price (Rs.)','Estimated Cost (Rs.)'])
        for n,r in enumerate(rows,1):
            suggested=max(0,float(r['reorder_level'] or 0)-float(r['balance'] or 0))
            ws.append([n,r['name'],float(r['balance'] or 0),float(r['reorder_level'] or 0),suggested,r['unit'],float(r['price'] or 0),suggested*float(r['price'] or 0)])
        for cell in ws[1]:
            cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='8062B3'); cell.alignment=Alignment(horizontal='center')
        for col in ws.columns:
            letter=get_column_letter(col[0].column)
            ws.column_dimensions[letter].width=min(30,max(14,max(len(str(x.value or '')) for x in col)+2))
        ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
        out=BytesIO(); wb.save(out); out.seek(0)
        return send_file(out,as_attachment=True,download_name='NICA_Inventory_Reorder_List.xlsx',mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    return render_template('inventory_reorder.html',rows=rows)


@app.route("/admin/inventory/movements")
@admin_required
def inventory_movements_report():
    c=db()
    items=c.execute("SELECT id,name,unit FROM stock_items ORDER BY name COLLATE NOCASE").fetchall()
    start=request.args.get("start","").strip(); end=request.args.get("end","").strip()
    item_id=request.args.get("item_id",type=int); movement=request.args.get("movement","").upper()
    valid=True
    try:
        if start: date.fromisoformat(start)
        if end: date.fromisoformat(end)
        if start and end and start>end: valid=False
    except ValueError:
        valid=False
    if movement not in ("", "IN", "OUT"): movement=""
    if not valid:
        c.close(); flash("Please select a valid date range.","error")
        return redirect(url_for("inventory_movements_report"))
    where=[]; params=[]
    if start: where.append("m.day>=?"); params.append(start)
    if end: where.append("m.day<=?"); params.append(end)
    if item_id: where.append("m.item_id=?"); params.append(item_id)
    if movement: where.append("m.movement_type=?"); params.append(movement)
    sql="""SELECT m.id,m.day,m.movement_type,m.quantity,m.price,m.note,i.name item_name,i.unit
           FROM stock_movements m JOIN stock_items i ON i.id=m.item_id"""
    if where: sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY m.day DESC,m.id DESC"
    rows=c.execute(sql,params).fetchall(); c.close()
    total_in=sum(float(r['quantity'] or 0) for r in rows if r['movement_type']=='IN')
    total_out=sum(float(r['quantity'] or 0) for r in rows if r['movement_type']=='OUT')
    if request.args.get('format')=='xlsx':
        wb=Workbook(); ws=wb.active; ws.title='Stock Movements'
        ws.append(['Date','Movement','Item','Quantity','Unit','Unit Price (Rs.)','Note'])
        for r in rows: ws.append([r['day'],r['movement_type'],r['item_name'],float(r['quantity'] or 0),r['unit'],float(r['price'] or 0),r['note'] or ''])
        for cell in ws[1]:
            cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='8062B3'); cell.alignment=Alignment(horizontal='center')
        for col in ws.columns:
            letter=get_column_letter(col[0].column); ws.column_dimensions[letter].width=min(36,max(14,max(len(str(x.value or '')) for x in col)+2))
        ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
        out=BytesIO(); wb.save(out); out.seek(0)
        return send_file(out,as_attachment=True,download_name='NICA_Stock_Movement_Report.xlsx',mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    return render_template('inventory_movements.html',rows=rows,items=items,start=start,end=end,item_id=item_id,movement=movement,total_in=total_in,total_out=total_out)


# ---------------- Kitchen Equipment Register ----------------
EQUIPMENT_PHOTO_DIR=os.path.join(ROOT,"static","uploads","equipment")
os.makedirs(EQUIPMENT_PHOTO_DIR,exist_ok=True)
EQUIPMENT_IMAGE_EXTENSIONS={"jpg","jpeg","png","webp"}

def equipment_photo_name(file):
    if not file or not file.filename:
        return ""
    original=secure_filename(file.filename)
    ext=original.rsplit(".",1)[-1].lower() if "." in original else ""
    if ext not in EQUIPMENT_IMAGE_EXTENSIONS:
        raise ValueError("Please upload a JPG, PNG or WEBP photo.")
    return secrets.token_hex(16)+"."+ext

@app.route("/admin/equipment",methods=["GET","POST"])
@admin_required
def equipment_inventory():
    c=db()
    if request.method=="POST":
        action=request.form.get("action","")
        try:
            if action in ("save","update"):
                item_id=request.form.get("item_id",type=int)
                item_name=request.form.get("item_name","").strip()[:150]
                category=request.form.get("category","Other").strip()[:80] or "Other"
                brand_model=request.form.get("brand_model","").strip()[:150]
                serial_no=request.form.get("serial_no","").strip()[:120]
                quantity=int(request.form.get("quantity","1") or 1)
                item_condition=request.form.get("item_condition","Good").strip()[:40]
                location=request.form.get("location","").strip()[:120]
                purchase_date=request.form.get("purchase_date","").strip()
                purchase_cost=float(request.form.get("purchase_cost","0") or 0)
                assigned_to=request.form.get("assigned_to","").strip()[:120]
                notes=request.form.get("notes","").strip()[:2000]
                photo_file=request.files.get("photo")
                if not item_name or quantity<1 or quantity>100000 or purchase_cost<0 or purchase_cost>1000000000:
                    raise ValueError("Please check the equipment name, quantity and purchase cost.")
                if purchase_date:
                    date.fromisoformat(purchase_date)
                new_photo=equipment_photo_name(photo_file) if photo_file and photo_file.filename else ""
                if item_id:
                    old=c.execute("SELECT photo FROM equipment_items WHERE id=? AND active=1",(item_id,)).fetchone()
                    if not old: raise ValueError("Equipment record not found.")
                    photo=new_photo or old["photo"] or ""
                    if new_photo:
                        photo_file.save(os.path.join(EQUIPMENT_PHOTO_DIR,new_photo))
                    c.execute("""UPDATE equipment_items SET item_name=?,category=?,brand_model=?,serial_no=?,quantity=?,item_condition=?,location=?,purchase_date=?,purchase_cost=?,assigned_to=?,notes=?,photo=?,updated_at=? WHERE id=?""",
                        (item_name,category,brand_model,serial_no,quantity,item_condition,location,purchase_date or None,purchase_cost,assigned_to,notes,photo,datetime.now(TZ).isoformat(),item_id))
                    flash("Kitchen equipment updated.","success")
                else:
                    photo=new_photo
                    if new_photo:
                        photo_file.save(os.path.join(EQUIPMENT_PHOTO_DIR,new_photo))
                    code="NICA-EQ-"+datetime.now(TZ).strftime("%y%m%d")+"-"+secrets.token_hex(2).upper()
                    c.execute("""INSERT INTO equipment_items(asset_code,item_name,category,brand_model,serial_no,quantity,item_condition,location,purchase_date,purchase_cost,assigned_to,notes,photo,created_at,updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                        (code,item_name,category,brand_model,serial_no,quantity,item_condition,location,purchase_date or None,purchase_cost,assigned_to,notes,photo,datetime.now(TZ).isoformat(),datetime.now(TZ).isoformat()))
                    flash("Kitchen equipment added to the register.","success")
                c.commit()
            elif action=="archive":
                item_id=request.form.get("item_id",type=int)
                c.execute("UPDATE equipment_items SET active=0,updated_at=? WHERE id=?",(datetime.now(TZ).isoformat(),item_id))
                c.commit(); flash("Equipment archived. Its record and photo are retained.","success")
            else:
                raise ValueError("Invalid action.")
        except (ValueError,TypeError) as exc:
            c.rollback(); flash(str(exc) or "Please check the equipment details.","error")
        except sqlite3.IntegrityError:
            c.rollback(); flash("Could not save this equipment record. Please check its details.","error")
        c.close()
        return redirect(url_for("equipment_inventory"))
    rows=c.execute("SELECT * FROM equipment_items WHERE active=1 ORDER BY category,item_name,id DESC").fetchall()
    total_items=sum(int(r["quantity"] or 0) for r in rows)
    categories=c.execute("SELECT category,COUNT(*) records,SUM(quantity) quantity FROM equipment_items WHERE active=1 GROUP BY category ORDER BY category").fetchall()
    c.close()
    return render_template("equipment_inventory.html",rows=rows,total_items=total_items,categories=categories,today=datetime.now(TZ).date().isoformat())


@app.after_request
def record_admin_activity(response):
    try:
        if request.method == "POST" and session.get("admin") and request.endpoint not in ("admin_login",):
            c=db()
            c.execute("INSERT INTO admin_activity(actor,action,endpoint,details,created_at) VALUES (?,?,?,?,?)",
                      ("NICA", request.form.get("action", "Update / Submit")[:80], request.endpoint or request.path,
                       (request.path + " · " + request.method)[:250], datetime.now(TZ).isoformat()))
            c.commit(); c.close()
    except Exception:
        pass
    return response


# ---------------- Assignment tracker (Certificate III only) ----------------
def is_cert3_course(course_name):
    value=(course_name or "").lower()
    return "certificate iii" in value and "commercial cookery" in value

@app.route("/admin/assignments", methods=["GET", "POST"])
@admin_required
def assignment_tracker():
    c=db()
    if request.method=="POST":
        sid=request.form.get("student_id",type=int); uid=request.form.get("unit_id",type=int)
        reattempt=1 if request.form.get("reattempt")=="1" else 0
        student=c.execute("SELECT s.id,co.name course FROM students s LEFT JOIN courses co ON co.id=s.course_id WHERE s.id=?",(sid,)).fetchone() if sid else None
        unit=c.execute("SELECT id FROM assignment_units WHERE id=?",(uid,)).fetchone() if uid else None
        if not student or not is_cert3_course(student["course"]) or not unit:
            flash("Choose a valid Certificate III in Commercial Cookery student and unit.","error")
        else:
            c.execute("INSERT INTO student_assignment_status(student_id,unit_id,reattempt,updated_at) VALUES (?,?,?,?) ON CONFLICT(student_id,unit_id) DO UPDATE SET reattempt=excluded.reattempt,updated_at=excluded.updated_at",(sid,uid,reattempt,datetime.now(TZ).isoformat()))
            c.commit(); flash("Re-Attempt status updated.","success")
        c.close(); return redirect(url_for("assignment_tracker"))
    units=c.execute("SELECT * FROM assignment_units ORDER BY unit_order").fetchall()
    students=c.execute("SELECT s.id,s.student_code,s.name,co.name course FROM students s JOIN courses co ON co.id=s.course_id WHERE s.active=1 ORDER BY s.name").fetchall()
    students=[r for r in students if is_cert3_course(r["course"])]
    rows=[]
    for st in students:
        status={r["unit_id"]:r for r in c.execute("SELECT unit_id,completed,reattempt,completed_at FROM student_assignment_status WHERE student_id=?",(st["id"],)).fetchall()}
        rows.append({"student":st,"status":status})
    c.close()
    return render_template("assignment_tracker.html",units=units,rows=rows,students=students)

@app.route("/student/assignments/<int:unit_id>", methods=["POST"])
def student_assignment_update(unit_id):
    sid=session.get("student_id")
    if not sid: return redirect(url_for("student_login"))
    c=db()
    student=c.execute("SELECT s.id,co.name course FROM students s LEFT JOIN courses co ON co.id=s.course_id WHERE s.id=? AND s.active=1",(sid,)).fetchone()
    unit=c.execute("SELECT id FROM assignment_units WHERE id=?",(unit_id,)).fetchone()
    if not student or not is_cert3_course(student["course"]) or not unit:
        c.close(); abort(403)
    completed=1 if request.form.get("completed")=="1" else 0
    existing=c.execute("SELECT reattempt FROM student_assignment_status WHERE student_id=? AND unit_id=?",(sid,unit_id)).fetchone()
    reattempt=existing["reattempt"] if existing else 0
    c.execute("INSERT INTO student_assignment_status(student_id,unit_id,completed,reattempt,completed_at,updated_at) VALUES (?,?,?,?,?,?) ON CONFLICT(student_id,unit_id) DO UPDATE SET completed=excluded.completed,completed_at=excluded.completed_at,updated_at=excluded.updated_at",(sid,unit_id,completed,reattempt,datetime.now(TZ).isoformat() if completed else None,datetime.now(TZ).isoformat()))
    c.commit(); c.close(); flash("Assignment status updated.","success")
    return redirect(url_for("student_portal")+"#assignment-tracker")

# ---------------- Admin-only Recipe Library ----------------
RECIPE_ALLOWED={"jpg","jpeg","png","webp","pdf","doc","docx"}
RECIPE_IMAGE_ALLOWED={"jpg","jpeg","png","webp"}
RECIPE_DOCUMENT_ALLOWED={"pdf","doc","docx"}
RECIPE_MAX_FILE_BYTES=25*1024*1024

def save_recipe_uploads(c, recipe_id, files):
    """Save supported recipe images/documents without losing existing recipe records."""
    saved=0
    skipped=[]
    os.makedirs(RECIPE_DIR,exist_ok=True)
    for f in files:
        if not f or not f.filename:
            continue
        original_name=secure_filename(f.filename)
        ext=original_name.rsplit(".",1)[-1].lower() if "." in original_name else ""
        if not original_name or ext not in RECIPE_ALLOWED:
            skipped.append(f.filename or "Unnamed file")
            continue
        try:
            f.stream.seek(0, os.SEEK_END)
            file_size=f.stream.tell()
            f.stream.seek(0)
        except Exception:
            file_size=0
        if file_size > RECIPE_MAX_FILE_BYTES:
            skipped.append(f"{original_name} (over 25 MB)")
            continue
        stored=secrets.token_hex(16)+"."+ext
        target=os.path.join(RECIPE_DIR,stored)
        try:
            f.save(target)
            c.execute("INSERT INTO recipe_files(recipe_id,filename,stored_name,file_type,uploaded_at) VALUES (?,?,?,?,?)",(recipe_id,original_name,stored,ext,datetime.now(TZ).isoformat()))
            saved+=1
        except Exception:
            try:
                if os.path.exists(target): os.remove(target)
            except OSError:
                pass
            skipped.append(original_name)
    return saved, skipped

@app.route("/admin/recipes", methods=["GET","POST"])
@admin_required
def recipe_library():
    c=db()
    if request.method=="POST":
        title=request.form.get("title","").strip(); category=request.form.get("category","General").strip() or "General"; description=request.form.get("description","").strip()
        if not title:
            flash("Recipe title is required.","error"); c.close(); return redirect(url_for("recipe_library"))
        cur=c.execute("INSERT INTO recipes(title,category,description,created_at,updated_at) VALUES (?,?,?,?,?)",(title,category,description,datetime.now(TZ).isoformat(),datetime.now(TZ).isoformat()))
        rid=cur.lastrowid
        saved, skipped=save_recipe_uploads(c,rid,request.files.getlist("files")+request.files.getlist("photos"))
        c.commit(); c.close()
        if saved:
            flash(f"Recipe saved. {saved} file(s) uploaded successfully.","success")
        else:
            flash("Recipe saved, but no supported files were uploaded. Choose JPG, PNG, WEBP, PDF, DOC or DOCX files (maximum 25 MB each).","error")
        if skipped: flash("Some files were skipped: "+", ".join(skipped[:5]),"error")
        return redirect(url_for("recipe_library"))
    q=request.args.get("q","").strip(); category=request.args.get("category","").strip()
    sql="SELECT * FROM recipes WHERE 1=1"; args=[]
    if q: sql+=" AND (title LIKE ? OR description LIKE ?)"; args.extend([f"%{q}%",f"%{q}%"])
    if category: sql+=" AND category=?"; args.append(category)
    sql+=" ORDER BY category,title"
    recipes=c.execute(sql,args).fetchall(); files_by_recipe={r["id"]:c.execute("SELECT * FROM recipe_files WHERE recipe_id=? ORDER BY id",(r["id"],)).fetchall() for r in recipes}
    categories=[r[0] for r in c.execute("SELECT DISTINCT category FROM recipes ORDER BY category").fetchall()]
    c.close(); return render_template("recipe_library.html",recipes=recipes,files_by_recipe=files_by_recipe,categories=categories,q=q,selected_category=category)

@app.route("/admin/recipes/<int:recipe_id>/edit",methods=["POST"])
@admin_required
def edit_recipe(recipe_id):
    title=request.form.get("title","").strip(); category=request.form.get("category","General").strip() or "General"; description=request.form.get("description","").strip()
    c=db(); row=c.execute("SELECT id FROM recipes WHERE id=?",(recipe_id,)).fetchone()
    if not row: c.close(); abort(404)
    if not title: flash("Recipe title is required.","error")
    else:
        c.execute("UPDATE recipes SET title=?,category=?,description=?,updated_at=? WHERE id=?",(title,category,description,datetime.now(TZ).isoformat(),recipe_id)); c.commit(); flash("Recipe details updated.","success")
    c.close(); return redirect(url_for("recipe_library"))

@app.route("/admin/recipes/<int:recipe_id>/files",methods=["POST"])
@admin_required
def add_recipe_files(recipe_id):
    c=db(); row=c.execute("SELECT id FROM recipes WHERE id=?",(recipe_id,)).fetchone()
    if not row: c.close(); abort(404)
    saved, skipped=save_recipe_uploads(c,recipe_id,request.files.getlist("files")+request.files.getlist("photos")); c.commit(); c.close()
    flash(f"{saved} recipe file(s) added." if saved else "No supported files were uploaded. Choose JPG, PNG, WEBP, PDF, DOC or DOCX files (maximum 25 MB each).","success" if saved else "error")
    if skipped: flash("Some files were skipped: "+", ".join(skipped[:5]),"error")
    return redirect(url_for("recipe_library"))

@app.route("/admin/recipes/<int:recipe_id>/delete",methods=["POST"])
@admin_required
def delete_recipe(recipe_id):
    c=db(); files=c.execute("SELECT stored_name FROM recipe_files WHERE recipe_id=?",(recipe_id,)).fetchall()
    for f in files:
        try: os.remove(os.path.join(RECIPE_DIR,f["stored_name"]))
        except OSError: pass
    c.execute("DELETE FROM recipe_files WHERE recipe_id=?",(recipe_id,)); c.execute("DELETE FROM recipes WHERE id=?",(recipe_id,)); c.commit(); c.close(); flash("Recipe deleted.","success"); return redirect(url_for("recipe_library"))

@app.route("/admin/recipes/files/<int:file_id>")
@admin_required
def recipe_file(file_id):
    c=db(); row=c.execute("SELECT * FROM recipe_files WHERE id=?",(file_id,)).fetchone(); c.close()
    if not row: abort(404)
    path=os.path.join(RECIPE_DIR,row["stored_name"])
    if not os.path.isfile(path): abort(404)
    return send_file(path,as_attachment=row["file_type"] not in ("jpg","jpeg","png","webp"),download_name=row["filename"])

@app.route("/admin/recipes/files/<int:file_id>/delete",methods=["POST"])
@admin_required
def delete_recipe_file(file_id):
    c=db(); row=c.execute("SELECT * FROM recipe_files WHERE id=?",(file_id,)).fetchone()
    if row:
        try: os.remove(os.path.join(RECIPE_DIR,row["stored_name"]))
        except OSError: pass
        c.execute("DELETE FROM recipe_files WHERE id=?",(file_id,)); c.commit()
    c.close(); flash("Recipe file deleted.","success"); return redirect(url_for("recipe_library"))

# ---------------- Downloadable Student Personal Information PDF ----------------
@app.route("/admin/students/<int:i>/information-pdf")
@admin_required
def student_information_pdf(i):
    c=db(); st=c.execute("SELECT s.*,co.name course,ba.name batch FROM students s LEFT JOIN courses co ON co.id=s.course_id LEFT JOIN batches ba ON ba.id=s.batch_id WHERE s.id=?",(i,)).fetchone(); c.close()
    if not st: abort(404)
    full=(st["name"] or "").strip().split()
    first=st["first_name"] or (full[0] if full else "")
    last=st["last_name"] or (full[-1] if len(full)>1 else "")
    middle=st["middle_name"] or (" ".join(full[1:-1]) if len(full)>2 else "")
    dob=st["dob"] or ""
    try: dob=date.fromisoformat(dob).strftime("%d-%m-%Y")
    except ValueError: pass
    fields=[
        ("First name",first.upper()),("Middle Name",middle.upper()),("Last Name (surname)",last.upper()),
        ("Date of Birth",dob),("Gender",st["gender"] or ""),("Country of Birth",st["country_of_birth"] or ""),
        ("Home Number",st["home_number"] or ""),("Mobile Number",st["mobile_number"] or st["phone"] or ""),
        ("Work Number",st["work_number"] or ""),("Email Address",st["email"] or ""),
        ("Home Address",st["address"] or ""),("Training Institute / College","Nepal Institute of Culinary Arts")]
    bio=BytesIO(); doc=SimpleDocTemplate(bio,pagesize=A4,rightMargin=48,leftMargin=48,topMargin=48,bottomMargin=48)
    styles=getSampleStyleSheet(); title=ParagraphStyle("NicaTitle",parent=styles["Title"],fontSize=16,textColor=colors.HexColor("#253b59"),alignment=TA_CENTER,spaceAfter=8)
    story=[Paragraph("STUDENT PERSONAL INFORMATION",title),Paragraph("NEPAL INSTITUTE OF CULINARY ARTS",ParagraphStyle("Sub",parent=styles["Normal"],alignment=TA_CENTER,fontSize=10,textColor=colors.HexColor("#667085"))),Spacer(1,22)]
    data=[["Field","Value"]]+[[k,v if v else " "] for k,v in fields]
    table=Table(data,colWidths=[190,300],rowHeights=None,repeatRows=1)
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#e9e4f5")),("TEXTCOLOR",(0,0),(-1,0),colors.HexColor("#30264b")),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("GRID",(0,0),(-1,-1),0.5,colors.HexColor("#cfd5df")),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("LEFTPADDING",(0,0),(-1,-1),10),("RIGHTPADDING",(0,0),(-1,-1),10),("TOPPADDING",(0,0),(-1,-1),9),("BOTTOMPADDING",(0,0),(-1,-1),9),("BACKGROUND",(0,1),(0,-1),colors.HexColor("#f7f6fa"))]))
    story.append(table); doc.build(story); bio.seek(0)
    filename="NICA_Student_Information_"+secure_filename(st["student_code"])+".pdf"
    return send_file(bio,as_attachment=True,download_name=filename,mimetype="application/pdf")

# ---------------- Automatic Daily Absent Marking ----------------
# At/after 08:00 Nepal time, mark active students with no attendance record
# as Absent (A). Existing attendance is never overwritten. Saturdays and
# registered institute holidays are skipped. The worker runs inside the
# same server process, so no extra package or Windows scheduled task is needed.
DEFAULT_AUTO_ABSENT_TIME = time(8, 0)
_AUTO_ABSENT_LOCK = threading.Lock()

def mark_remaining_students_absent(day_value=None):
    """Insert A only for active students who have no record on a class day."""
    target_day = day_value or datetime.now(TZ).date()
    if isinstance(target_day, str):
        target_day = date.fromisoformat(target_day)
    if target_day.weekday() == calendar.SATURDAY:
        return 0, "Saturday - skipped"

    day_key = target_day.isoformat()
    marked_at = datetime.now(TZ).isoformat()
    c = db()
    try:
        holiday = c.execute("SELECT title FROM holidays WHERE day=?", (day_key,)).fetchone()
        if holiday:
            return 0, "Institute holiday - skipped"

        before = c.total_changes
        c.execute("""
            INSERT OR IGNORE INTO attendance(student_id, day, status, marked_at)
            SELECT id, ?, 'A', ?
            FROM students
            WHERE active=1
              AND NOT EXISTS (
                  SELECT 1 FROM attendance
                  WHERE attendance.student_id=students.id
                    AND attendance.day=?
              )
        """, (day_key, marked_at, day_key))
        added = c.total_changes - before
        c.commit()
        return added, "Completed"
    finally:
        c.close()

def automatic_absent_worker():
    """Run once daily at 08:00 Asia/Kathmandu, including after late restarts."""
    while True:
        try:
            now = datetime.now(TZ)
            today_key = now.date().isoformat()
            closing_value = setting("attendance_close") or "08:00"
            auto_absent_time = time.fromisoformat(closing_value)
            if now.time() >= auto_absent_time and setting("last_auto_absent_day") != today_key:
                with _AUTO_ABSENT_LOCK:
                    # Re-check after acquiring the lock to prevent duplicate runs.
                    if setting("last_auto_absent_day") != today_key:
                        count, result = mark_remaining_students_absent(now.date())
                        # Record the day after a successful run or an intentional
                        # Saturday/holiday skip; SQL errors leave it eligible to retry.
                        set_setting("last_auto_absent_day", today_key)
                        print(f"NICA automatic absent marking: {today_key} | {result} | {count} student(s) marked A")
        except Exception as absent_error:
            print("NICA automatic absent marking warning:", absent_error)
        threading.Event().wait(20)

# Start one background worker when this app process loads (Waitress or Flask).
_auto_absent_thread = threading.Thread(
    target=automatic_absent_worker,
    name="NICA-Automatic-Absent",
    daemon=True
)
_auto_absent_thread.start()

if __name__=="__main__":
    app.run(host=os.environ.get("HOST","0.0.0.0"),port=int(os.environ.get("PORT","5000")),debug=False)
