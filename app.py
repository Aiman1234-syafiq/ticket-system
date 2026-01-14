from flask import Flask, request, render_template, redirect, url_for, session, send_file, jsonify
import sqlite3
import os
from datetime import datetime, date, timedelta
from functools import wraps
from werkzeug.security import generate_password_hash, check_password_hash
import io
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

from openpyxl import Workbook

# =====================================================
# 📅 DATE & YEAR CALCULATION (WAJIB DI ATAS)
# =====================================================

def parse_date(d: str) -> date:
    return datetime.strptime(d, "%Y-%m-%d").date()

def years_between(start: date, end: date) -> int:
    if end < start:
        return 0

    years = end.year - start.year

    if (end.month, end.day) < (start.month, start.day):
        return years
    else:
        return years + 1

def sqlite_years_between(entry_date_str, today_str):
    entry = parse_date(entry_date_str)
    today = parse_date(today_str)
    return years_between(entry, today)

# =====================================================
# 🔐 DEFAULT ADMIN
# =====================================================
ADMIN_USERNAME = os.environ.get("ADMIN_USERNAME", "admin")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "admin123")

# =====================================================

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-only-change-me")
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(BASE_DIR, "ticket.db")


# ---------- REASON CODES ----------
ENTRY_REASONS = ["New Hire", "Re-entry", "Transfer", "Replacement"]
EXIT_REASONS = ["Home Leave", "Contract End", "Termination", "Medical", "Other"]

# ---------- USER ROLES WITH PERMISSIONS ----------
USER_ROLES = {
    "SUPER_ADMIN": {
        "level": 100,
        "name": "Super Admin",
        "description": "Full system access including system configuration"
    },
    "ADMIN": {
        "level": 90,
        "name": "Administrator",
        "description": "Full access to all functions except system settings"
    },
    "HR_MANAGER": {
        "level": 80,
        "name": "HR Manager",
        "description": "Can manage all workers and view all reports"
    },
    "HR_STAFF": {
        "level": 70,
        "name": "HR Staff",
        "description": "Can create/edit own workers, view all workers"
    },
    "DEPARTMENT_HEAD": {
        "level": 60,
        "name": "Department Head",
        "description": "Can view department workers only, no editing"
    },
    "VIEWER": {
        "level": 50,
        "name": "Viewer",
        "description": "Read-only access to assigned workers"
    },
    "GUEST": {
        "level": 10,
        "name": "Guest",
        "description": "Limited view only, no data entry"
    }
}

# ---------- DATABASE ----------






def db_conn():
    conn = sqlite3.connect(DB, timeout=30, check_same_thread=False)
    conn.row_factory = sqlite3.Row

    # ✅ REGISTER CUSTOM SQLITE FUNCTION
    conn.create_function("years_between", 2, sqlite_years_between)

    return conn

def init_db():
    conn = db_conn()
    cur = conn.cursor()

    # Users table with permissions
    cur.execute("""
    CREATE TABLE IF NOT EXISTS users (
        user_id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL,
        full_name TEXT,
        email TEXT,
        department TEXT,
        employee_id TEXT,
        phone TEXT,
        permissions TEXT DEFAULT '{}',
        is_active INTEGER DEFAULT 1,
        created_at TEXT NOT NULL,
        created_by INTEGER,
        last_login TEXT,
        login_count INTEGER DEFAULT 0,
        FOREIGN KEY(created_by) REFERENCES users(user_id)
    )
    """)

    # Departments table
    cur.execute("""
    CREATE TABLE IF NOT EXISTS departments (
        dept_id INTEGER PRIMARY KEY AUTOINCREMENT,
        dept_name TEXT UNIQUE NOT NULL,
        dept_code TEXT UNIQUE,
        manager_id INTEGER,
        created_at TEXT NOT NULL,
        FOREIGN KEY(manager_id) REFERENCES users(user_id)
    )
    """)

    # User departments (many-to-many)
    cur.execute("""
    CREATE TABLE IF NOT EXISTS user_departments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        dept_id INTEGER NOT NULL,
        is_primary INTEGER DEFAULT 0,
        FOREIGN KEY(user_id) REFERENCES users(user_id),
        FOREIGN KEY(dept_id) REFERENCES departments(dept_id),
        UNIQUE(user_id, dept_id)
    )
    """)

    # Workers table
    cur.execute("""
    CREATE TABLE IF NOT EXISTS workers (
        worker_id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        passport_no TEXT UNIQUE NOT NULL,
        nationality TEXT DEFAULT '',
        department TEXT DEFAULT '',
        position TEXT DEFAULT '',
        salary_grade TEXT DEFAULT '',
        status TEXT DEFAULT 'ACTIVE',
        created_at TEXT NOT NULL,
        created_by INTEGER,
        assigned_to INTEGER,
        FOREIGN KEY(created_by) REFERENCES users(user_id),
        FOREIGN KEY(assigned_to) REFERENCES users(user_id)
    )
    """)

    # Service periods table
    cur.execute("""
    CREATE TABLE IF NOT EXISTS service_periods (
        period_id INTEGER PRIMARY KEY AUTOINCREMENT,
        worker_id INTEGER NOT NULL,
        entry_date TEXT NOT NULL,
        exit_date TEXT,
        permit_duration TEXT NOT NULL,
        entry_reason TEXT NOT NULL DEFAULT 'New Hire',
        exit_reason TEXT DEFAULT '',
        remarks TEXT DEFAULT '',
        created_at TEXT NOT NULL,
        created_by INTEGER,
        FOREIGN KEY(worker_id) REFERENCES workers(worker_id) ON DELETE CASCADE,
        FOREIGN KEY(created_by) REFERENCES users(user_id)
    )
    """)

    # Audit logs table
    cur.execute("""
    CREATE TABLE IF NOT EXISTS audit_logs (
        audit_id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER,
        username TEXT NOT NULL,
        role TEXT NOT NULL,
        action TEXT NOT NULL,
        target TEXT NOT NULL,
        detail TEXT NOT NULL,
        ip_address TEXT,
        user_agent TEXT,
        created_at TEXT NOT NULL,
        FOREIGN KEY(user_id) REFERENCES users(user_id)
    )
    """)

    # User activity logs
    cur.execute("""
    CREATE TABLE IF NOT EXISTS user_activities (
        activity_id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        activity_type TEXT NOT NULL,
        module TEXT NOT NULL,
        description TEXT NOT NULL,
        ip_address TEXT,
        created_at TEXT NOT NULL,
        FOREIGN KEY(user_id) REFERENCES users(user_id)
    )
    """)

    # Create indexes
    cur.execute("CREATE INDEX IF NOT EXISTS idx_workers_assigned ON workers(assigned_to)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_workers_created ON workers(created_by)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_users_role ON users(role)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_users_dept ON users(department)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_audit_user ON audit_logs(user_id)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_audit_action ON audit_logs(action)")
    
    conn.commit()

    # Create default admin user if not exists
    cur.execute("SELECT COUNT(*) AS c FROM users WHERE username=?", (ADMIN_USERNAME,))
    if cur.fetchone()["c"] == 0:
        now = datetime.now().isoformat(timespec="seconds")
        cur.execute("""
        INSERT INTO users (username, password_hash, role, full_name, created_at)
        VALUES (?, ?, 'SUPER_ADMIN', 'System Administrator', ?)
        """, (
            ADMIN_USERNAME,
            generate_password_hash(ADMIN_PASSWORD),
            now
        ))
        conn.commit()
        print(f"✅ Created super admin user: {ADMIN_USERNAME} / {ADMIN_PASSWORD}")

    # Create default departments
    cur.execute("SELECT COUNT(*) AS c FROM departments")
    if cur.fetchone()["c"] == 0:
        now = datetime.now().isoformat(timespec="seconds")
        default_depts = [
            ("Human Resources", "HR", None),
            ("Finance", "FIN", None),
            ("Operations", "OPS", None),
            ("IT Department", "IT", None),
            ("Administration", "ADMIN", None)
        ]
        for dept_name, dept_code, manager in default_depts:
            cur.execute("INSERT INTO departments (dept_name, dept_code, created_at) VALUES (?, ?, ?)",
                       (dept_name, dept_code, now))
        conn.commit()

    conn.close()

# ---------- PERMISSION CHECK FUNCTIONS ----------
def has_permission(required_role=None, permission_type=None, target_user_id=None):
    """Check if user has permission"""
    if not session.get("user_id"):
        return False
    
    user_role = session.get("role", "GUEST")
    user_id = session.get("user_id")
    
    # SUPER_ADMIN has all permissions
    if user_role == "SUPER_ADMIN":
        return True
    
    # Check role level
    if required_role:
        user_level = USER_ROLES.get(user_role, {}).get("level", 0)
        required_level = USER_ROLES.get(required_role, {}).get("level", 0)
        if user_level < required_level:
            return False
    
    # Check specific permissions
    if permission_type == "view_all_workers":
        return user_role in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER", "HR_STAFF", "DEPARTMENT_HEAD"]
    
    elif permission_type == "edit_all_workers":
        return user_role in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER"]
    
    elif permission_type == "create_worker":
        return user_role in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER", "HR_STAFF"]
    
    elif permission_type == "manage_users":
        return user_role in ["SUPER_ADMIN", "ADMIN"]
    
    elif permission_type == "view_audit_log":
        return user_role in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER"]
    
    elif permission_type == "export_reports":
        return user_role in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER", "HR_STAFF", "DEPARTMENT_HEAD"]
    
    elif permission_type == "view_assigned_only":
        return user_role in ["VIEWER"]
    
    elif permission_type == "edit_own_worker":
        # Can edit if created by user or assigned to user
        if target_user_id:
            return user_id == target_user_id
        return user_role in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER", "HR_STAFF"]
    
    return False

def can_view_worker(worker_id):
    """Check if user can view specific worker"""
    if not session.get("user_id"):
        return False
    
    user_role = session.get("role", "GUEST")
    user_id = session.get("user_id")
    
    if has_permission("view_all_workers"):
        return True
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Check if worker is assigned to user or created by user
    cur.execute("""
        SELECT created_by, assigned_to FROM workers 
        WHERE worker_id=?
    """, (worker_id,))
    worker = cur.fetchone()
    
    conn.close()
    
    if not worker:
        return False
    
    if worker["assigned_to"] == user_id or worker["created_by"] == user_id:
        return True
    
    # Check if user is in same department
    if user_role == "DEPARTMENT_HEAD":
        cur.execute("""
            SELECT department FROM workers WHERE worker_id=?
        """, (worker_id,))
        worker_dept = cur.fetchone()
        if worker_dept and worker_dept["department"] == session.get("department"):
            return True
    
    return False

def can_edit_worker(worker_id):
    """Check if user can edit specific worker"""
    if not session.get("user_id"):
        return False
    
    user_role = session.get("role", "GUEST")
    user_id = session.get("user_id")
    
    if has_permission("edit_all_workers"):
        return True
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Check if worker is created by user or assigned to user
    cur.execute("""
        SELECT created_by, assigned_to FROM workers 
        WHERE worker_id=?
    """, (worker_id,))
    worker = cur.fetchone()
    
    conn.close()
    
    if not worker:
        return False
    
    # HR_STAFF can edit only if they created it
    if user_role == "HR_STAFF" and worker["created_by"] == user_id:
        return True
    
    # Others can edit if assigned to them
    if worker["assigned_to"] == user_id:
        return True
    
    return False

# ---------- DECORATORS ----------
def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapper

def role_required(*roles):
    def decorator(fn):
        @wraps(fn)
        def wrapper(*args, **kwargs):
            if not session.get("user_id"):
                return redirect(url_for("login"))
            if session.get("role") not in roles:
                return render_template("error.html",
                                     error_code="403",
                                     error_title="Access Denied",
                                     error_message="You do not have permission to access this page.")
            return fn(*args, **kwargs)
        return wrapper
    return decorator

def permission_required(permission_type):
    def decorator(fn):
        @wraps(fn)
        def wrapper(*args, **kwargs):
            if not session.get("user_id"):
                return redirect(url_for("login"))
            if not has_permission(permission_type=permission_type):
                return render_template("error.html",
                                     error_code="403",
                                     error_title="Access Denied",
                                     error_message=f"You don't have permission to {permission_type.replace('_', ' ')}.")
            return fn(*args, **kwargs)
        return wrapper
    return decorator


def migrate_db():
    conn = db_conn()
    cur = conn.cursor()

    # ---- workers soft delete ----
    cur.execute("PRAGMA table_info(workers)")
    cols = [r[1] for r in cur.fetchall()]

    if "is_deleted" not in cols:
        cur.execute("ALTER TABLE workers ADD COLUMN is_deleted INTEGER DEFAULT 0")
    if "deleted_at" not in cols:
        cur.execute("ALTER TABLE workers ADD COLUMN deleted_at TEXT")
    if "deleted_by" not in cols:
        cur.execute("ALTER TABLE workers ADD COLUMN deleted_by INTEGER")

    # ---- service_periods void support ----
    cur.execute("PRAGMA table_info(service_periods)")
    cols = [r[1] for r in cur.fetchall()]

    if "is_void" not in cols:
        cur.execute("ALTER TABLE service_periods ADD COLUMN is_void INTEGER DEFAULT 0")
    if "void_reason" not in cols:
        cur.execute("ALTER TABLE service_periods ADD COLUMN void_reason TEXT")

    # ---- system_settings ----
    cur.execute("""
        CREATE TABLE IF NOT EXISTS system_settings (
            setting_key TEXT PRIMARY KEY,
            setting_value TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
    """)

    conn.commit()
    conn.close()

# =====================================================
# 🚀 AUTO INIT (RENDER / GUNICORN SAFE)
# =====================================================
init_db()
migrate_db()


# ---------- AUDIT & ACTIVITY LOGGING ----------
def log_activity(activity_type, module, description):
    """Log user activity"""
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO user_activities (user_id, activity_type, module, description, ip_address, created_at)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (
        session.get("user_id"),
        activity_type,
        module,
        description,
        request.remote_addr,
        datetime.now().isoformat(timespec="seconds")
    ))
    conn.commit()
    conn.close()

def audit(action: str, target: str, detail: str):
    """Log all important actions"""
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO audit_logs (user_id, username, role, action, target, detail, ip_address, user_agent, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        session.get("user_id"),
        session.get("username", "unknown"),
        session.get("role", "unknown"),
        action,
        target,
        detail,
        request.remote_addr,
        request.user_agent.string,
        datetime.now().isoformat(timespec="seconds")
    ))
    conn.commit()
    conn.close()

# ---------- BUSINESS LOGIC FUNCTIONS ----------


def completed_years(start: date, end: date) -> int:
    years = end.year - start.year
    if (end.month, end.day) < (start.month, start.day):
        years -= 1
    return max(0, years)
def exact_duration(start: date, end: date):
    if end < start:
        return 0, 0, 0

    years = completed_years(start, end)

    anchor_year = start.year + years
    anchor = date(anchor_year, start.month, start.day)

    if end < anchor:
        anchor = date(anchor_year - 1, start.month, start.day)

    delta_days = (end - anchor).days

    months = delta_days // 30
    days = delta_days % 30

    return years, months, days


def ticket_status(years: int) -> str:
    """Determine ticket eligibility based on years of service"""
    if years >= 5:
        return "Two-way Free Ticket"
    elif years >= 3:
        return "One-way Free Ticket"
    return "No Free Ticket"

def get_active_period(conn, worker_id: int):
    """Get current active service period for a worker"""
    cur = conn.cursor()
    cur.execute("""
        SELECT * FROM service_periods
        WHERE worker_id=? AND exit_date IS NULL
        ORDER BY period_id DESC
        LIMIT 1
    """, (worker_id,))
    return cur.fetchone()

def countdown_text(entry_date_str: str, target_years: int) -> str:
    """Calculate countdown to ticket eligibility"""
    entry_date = parse_date(entry_date_str)
    today = date.today()
    
    # Already eligible
    if years_between(entry_date, today) >= target_years:
        return "Eligible ✅"
    
    # Calculate next anniversary
    target_date = date(entry_date.year + target_years, entry_date.month, entry_date.day)
    delta_days = (target_date - today).days
    
    if delta_days <= 0:
        return "Eligible ✅"
    
    # Return countdown in months and days
    months = delta_days // 30
    days = delta_days % 30
    return f"{months} month(s) {days} day(s)"

def get_user_stats(user_id=None):
    """Get user statistics"""
    conn = db_conn()
    cur = conn.cursor()
    
    if user_id:
        # Stats for specific user
        cur.execute("SELECT COUNT(*) FROM workers WHERE created_by=?", (user_id,))
        workers_created = cur.fetchone()[0]
        
        cur.execute("SELECT COUNT(*) FROM workers WHERE assigned_to=?", (user_id,))
        workers_assigned = cur.fetchone()[0]
        
        cur.execute("""
            SELECT COUNT(DISTINCT w.worker_id) 
            FROM workers w 
            JOIN service_periods p ON p.worker_id = w.worker_id 
            WHERE (w.created_by=? OR w.assigned_to=?) AND p.exit_date IS NULL
        """, (user_id, user_id))
        active_workers = cur.fetchone()[0]
        
        conn.close()
        
        return {
            "workers_created": workers_created,
            "workers_assigned": workers_assigned,
            "active_workers": active_workers
        }
    else:
        # Overall stats
        cur.execute("SELECT COUNT(*) FROM workers")
        total_workers = cur.fetchone()[0]
        
        cur.execute("SELECT COUNT(*) FROM users WHERE is_active=1")
        total_users = cur.fetchone()[0]
        
        cur.execute("""
            SELECT COUNT(DISTINCT w.worker_id) 
            FROM workers w 
            JOIN service_periods p ON p.worker_id = w.worker_id 
            WHERE p.exit_date IS NULL
        """)
        active_workers = cur.fetchone()[0]
        
        cur.execute("SELECT COUNT(*) FROM service_periods WHERE exit_date IS NOT NULL")
        completed_periods = cur.fetchone()[0]
        
        conn.close()
        
        return {
            "total_workers": total_workers,
            "total_users": total_users,
            "active_workers": active_workers,
            "completed_periods": completed_periods
        }

# ---------- CONTEXT PROCESSOR ----------
@app.context_processor
def inject_globals():
    """Inject global variables into all templates"""
    return {
        'date': date,
        'datetime': datetime,
        'current_date': date.today(),
        'today_iso': date.today().isoformat(),
        'user_roles': USER_ROLES,
        'has_permission': has_permission,
        'can_edit_worker': can_edit_worker,
        'can_view_worker': can_view_worker
    }

# ---------- ROUTES: AUTHENTICATION ----------
@app.route("/login", methods=["GET", "POST"])
def login():
    """Login page"""
    if request.method == "GET":
        if session.get("user_id"):
            return redirect(url_for("dashboard"))
        return render_template("login.html")
    
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "").strip()
    remember = request.form.get("remember", False)
    
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("SELECT * FROM users WHERE username=? AND is_active=1", (username,))
    user = cur.fetchone()
    
    if not user or not check_password_hash(user["password_hash"], password):
        conn.close()
        log_activity("LOGIN_FAILED", "AUTH", f"Failed login attempt for {username}")
        return render_template("login.html", 
                             error="Invalid username or password")
    
    # Update user stats
    login_count = user["login_count"] or 0
    cur.execute("""
        UPDATE users SET last_login=?, login_count=?
        WHERE user_id=?
    """, (datetime.now().isoformat(timespec="seconds"), login_count + 1, user["user_id"]))
    conn.commit()
    conn.close()
    
    # Set session
    session["user_id"] = user["user_id"]
    session["username"] = user["username"]
    session["role"] = user["role"]
    session["full_name"] = user["full_name"] or user["username"]
    session["department"] = user["department"]
    session["employee_id"] = user["employee_id"]
    
    if remember:
        session.permanent = True
    
    log_activity("LOGIN", "AUTH", f"User logged in successfully")
    audit("LOGIN", "SYSTEM", f"User logged in from {request.remote_addr}")
    return redirect(url_for("dashboard"))

@app.route("/logout")
@login_required
def logout():
    """Logout user"""
    log_activity("LOGOUT", "AUTH", "User logged out")
    audit("LOGOUT", "SYSTEM", "User logged out")
    session.clear()
    return redirect(url_for("login"))

# ---------- ROUTES: DASHBOARD ----------
@app.route("/")
def home():
    """Redirect to dashboard"""
    return redirect(url_for("dashboard"))

@app.route("/dashboard")
@login_required
def dashboard():
    """Dashboard with role-based statistics"""
    user_role = session.get("role", "GUEST")
    user_id = session.get("user_id")
    
    stats = get_user_stats(user_id if user_role != "SUPER_ADMIN" else None)
    
    # Get recent activities
    conn = db_conn()
    cur = conn.cursor()
    
    if has_permission("view_all_workers"):
        cur.execute("""
            SELECT w.worker_id, w.name, w.passport_no, p.entry_date
            FROM workers w
            JOIN service_periods p ON p.worker_id = w.worker_id
            WHERE p.exit_date IS NULL
            ORDER BY w.created_at DESC
            LIMIT 10
        """)
    else:
        cur.execute("""
            SELECT w.worker_id, w.name, w.passport_no, p.entry_date
            FROM workers w
            JOIN service_periods p ON p.worker_id = w.worker_id
            WHERE p.exit_date IS NULL 
            AND (w.created_by=? OR w.assigned_to=?)
            ORDER BY w.created_at DESC
            LIMIT 10
        """, (user_id, user_id))
    
    recent_workers = cur.fetchall()
    
    # Format workers with ticket info
    formatted_workers = []
    for worker in recent_workers:
        years = years_between(parse_date(worker["entry_date"]), date.today())
        formatted_workers.append({
            "worker_id": worker["worker_id"],
            "name": worker["name"],
            "passport_no": worker["passport_no"],
            "years": years,
            "ticket": ticket_status(years)
        })
    
    # Get user activities
    cur.execute("""
        SELECT * FROM user_activities 
        WHERE user_id=?
        ORDER BY created_at DESC 
        LIMIT 10
    """, (user_id,))
    user_activities = cur.fetchall()
    
    conn.close()
    
    return render_template("dashboard.html",
                         stats=stats,
                         recent_workers=formatted_workers,
                         user_activities=user_activities,
                         user_role=user_role)
# ---------- ROUTES: USER MANAGEMENT ----------
@app.route("/users")
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def users_list():
    """List all users"""
    search_query = request.args.get("q", "").strip()
    role_filter = request.args.get("role", "").strip()
    dept_filter = request.args.get("department", "").strip()
    status_filter = request.args.get("status", "active")
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Build query
    conditions = []
    params = []
    
    if search_query:
        conditions.append("(u.username LIKE ? OR u.full_name LIKE ? OR u.email LIKE ? OR u.employee_id LIKE ?)")
        params.extend([f"%{search_query}%", f"%{search_query}%", f"%{search_query}%", f"%{search_query}%"])
    
    if role_filter:
        conditions.append("u.role = ?")
        params.append(role_filter)
    
    if dept_filter:
        conditions.append("u.department = ?")
        params.append(dept_filter)
    
    if status_filter == "active":
        conditions.append("u.is_active = 1")
    elif status_filter == "inactive":
        conditions.append("u.is_active = 0")
    
    where_clause = "WHERE " + " AND ".join(conditions) if conditions else ""
    
    cur.execute(f"""
        SELECT u.*, creator.username as created_by_name,
               (SELECT COUNT(*) FROM workers WHERE created_by=u.user_id) as workers_created,
               (SELECT COUNT(*) FROM workers WHERE assigned_to=u.user_id) as workers_assigned,
               (SELECT COUNT(*) FROM audit_logs WHERE user_id=u.user_id) as audit_count,
               (SELECT COUNT(*) FROM user_activities WHERE user_id=u.user_id) as activity_count
        FROM users u
        LEFT JOIN users creator ON u.created_by = creator.user_id
        {where_clause}
        ORDER BY u.created_at DESC
    """, params)
    
    users = cur.fetchall()
    
    # Get departments for filter
    cur.execute("SELECT DISTINCT department FROM users WHERE department IS NOT NULL AND department != '' ORDER BY department")
    departments = [row["department"] for row in cur.fetchall()]
    
    # Get role statistics
    cur.execute("""
        SELECT role, COUNT(*) as count,
               SUM(CASE WHEN is_active=1 THEN 1 ELSE 0 END) as active_count
        FROM users
        GROUP BY role
        ORDER BY role
    """)
    role_stats = cur.fetchall()
    
    conn.close()
    
    log_activity("VIEW", "USERS", "Viewed users list")
    return render_template("users_list.html", 
                         users=users, 
                         departments=departments,
                         role_stats=role_stats,
                         search_query=search_query,
                         role_filter=role_filter,
                         dept_filter=dept_filter,
                         status_filter=status_filter)

@app.route("/users/new")
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def user_new():
    """Create new user form"""
    conn = db_conn()
    cur = conn.cursor()
    
    # Get departments for suggestions
    cur.execute("SELECT DISTINCT department FROM workers WHERE department IS NOT NULL AND department != '' ORDER BY department")
    departments = [row["department"] for row in cur.fetchall()]
    
    conn.close()
    
    return render_template("user_new.html", departments=departments)

@app.route("/users/create", methods=["POST"])
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def user_create():
    """Create new user"""
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "").strip()
    confirm_password = request.form.get("confirm_password", "").strip()
    role = request.form.get("role", "").strip()
    full_name = request.form.get("full_name", "").strip()
    email = request.form.get("email", "").strip()
    department = request.form.get("department", "").strip()
    employee_id = request.form.get("employee_id", "").strip()
    phone = request.form.get("phone", "").strip()
    
    # Validation
    if not all([username, password, confirm_password, role]):
        return render_template("message.html",
                             heading="Incomplete Form",
                             message="Username, password, and role are required",
                             back_url=url_for("user_new"))
    
    if password != confirm_password:
        return render_template("message.html",
                             heading="Password Mismatch",
                             message="Passwords do not match",
                             back_url=url_for("user_new"))
    
    if role not in USER_ROLES:
        return render_template("message.html",
                             heading="Invalid Role",
                             message=f"Invalid role selected",
                             back_url=url_for("user_new"))
    
    if len(password) < 6:
        return render_template("message.html",
                             heading="Weak Password",
                             message="Password must be at least 6 characters",
                             back_url=url_for("user_new"))
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Check if username exists
    cur.execute("SELECT user_id FROM users WHERE username=?", (username,))
    if cur.fetchone():
        conn.close()
        return render_template("message.html",
                             heading="Username Exists",
                             message="Username already exists. Please choose another.",
                             back_url=url_for("user_new"))
    
    # Check if email exists
    if email:
        cur.execute("SELECT user_id FROM users WHERE email=?", (email,))
        if cur.fetchone():
            conn.close()
            return render_template("message.html",
                                 heading="Email Exists",
                                 message="Email already exists. Please use another email.",
                                 back_url=url_for("user_new"))
    
    # Create user
    now = datetime.now().isoformat(timespec="seconds")
    cur.execute("""
        INSERT INTO users (username, password_hash, role, full_name, email, 
                          department, employee_id, phone, created_at, created_by)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        username,
        generate_password_hash(password),
        role,
        full_name,
        email,
        department,
        employee_id,
        phone,
        now,
        session["user_id"]
    ))
    
    user_id = cur.lastrowid
    
    conn.commit()
    conn.close()
    
    log_activity("CREATE", "USERS", f"Created user: {username} ({role})")
    audit("CREATE_USER", f"User:{username}", f"Role:{role}, Name:{full_name}, Email:{email}")
    
    return render_template("message.html",
                         heading="User Created Successfully",
                         message=f"User '{username}' has been created successfully with role '{role}'.",
                         back_url=url_for("users_list"))

@app.route("/users/<int:user_id>")
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def user_view(user_id):
    """View user details"""
    conn = db_conn()
    cur = conn.cursor()
    
    cur.execute("""
        SELECT u.*, creator.username as created_by_name,
               creator.full_name as created_by_fullname
        FROM users u
        LEFT JOIN users creator ON u.created_by = creator.user_id
        WHERE u.user_id=?
    """, (user_id,))
    
    user = cur.fetchone()
    
    if not user:
        conn.close()
        return render_template("error.html",
                             error_code="404",
                             error_title="User Not Found",
                             error_message="The requested user does not exist.")
    
    # Get user's workers
    cur.execute("""
        SELECT w.* FROM workers w
        WHERE w.created_by=? OR w.assigned_to=?
        ORDER BY w.created_at DESC
        LIMIT 50
    """, (user_id, user_id))
    
    workers = cur.fetchall()
    
    # Get user activities
    cur.execute("""
        SELECT * FROM user_activities
        WHERE user_id=?
        ORDER BY created_at DESC
        LIMIT 50
    """, (user_id,))
    
    activities = cur.fetchall()
    
    # Get audit logs
    cur.execute("""
        SELECT * FROM audit_logs
        WHERE user_id=?
        ORDER BY created_at DESC
        LIMIT 50
    """, (user_id,))
    
    audit_logs = cur.fetchall()
    
    # Get statistics
    cur.execute("SELECT COUNT(*) FROM workers WHERE created_by=?", (user_id,))
    workers_created = cur.fetchone()[0]
    
    cur.execute("SELECT COUNT(*) FROM workers WHERE assigned_to=?", (user_id,))
    workers_assigned = cur.fetchone()[0]
    
    cur.execute("SELECT COUNT(*) FROM service_periods WHERE created_by=?", (user_id,))
    periods_created = cur.fetchone()[0]
    
    conn.close()
    
    log_activity("VIEW", "USERS", f"Viewed user profile: {user['username']}")
    return render_template("user_view.html", 
                         user=user, 
                         workers=workers, 
                         activities=activities,
                         audit_logs=audit_logs,
                         workers_created=workers_created,
                         workers_assigned=workers_assigned,
                         periods_created=periods_created)

@app.route("/users/<int:user_id>/edit")
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def user_edit(user_id):
    """Edit user form"""
    conn = db_conn()
    cur = conn.cursor()
    
    cur.execute("SELECT * FROM users WHERE user_id=?", (user_id,))
    user = cur.fetchone()
    
    if not user:
        conn.close()
        return render_template("error.html",
                             error_code="404",
                             error_title="User Not Found",
                             error_message="The requested user does not exist.")
    
    # Get departments for suggestions
    cur.execute("SELECT DISTINCT department FROM workers WHERE department IS NOT NULL AND department != '' ORDER BY department")
    departments = [row["department"] for row in cur.fetchall()]
    
    conn.close()
    
    return render_template("user_edit.html", user=user, departments=departments)

@app.route("/users/<int:user_id>/update", methods=["POST"])
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def user_update(user_id):
    """Update user"""
    # Check if user is trying to edit themselves (except SUPER_ADMIN)
    if user_id == session["user_id"] and session["role"] != "SUPER_ADMIN":
        return render_template("message.html",
                             heading="Cannot Edit Self",
                             message="You cannot edit your own account here. Use profile page.",
                             back_url=url_for("users_list"))
    
    role = request.form.get("role", "").strip()
    full_name = request.form.get("full_name", "").strip()
    email = request.form.get("email", "").strip()
    department = request.form.get("department", "").strip()
    employee_id = request.form.get("employee_id", "").strip()
    phone = request.form.get("phone", "").strip()
    is_active = request.form.get("is_active", "0") == "1"
    
    # Validation
    if role not in USER_ROLES:
        return render_template("message.html",
                             heading="Invalid Role",
                             message="Invalid role selected",
                             back_url=url_for("user_edit", user_id=user_id))
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Check if email exists (excluding current user)
    if email:
        cur.execute("SELECT user_id FROM users WHERE email=? AND user_id!=?", (email, user_id))
        if cur.fetchone():
            conn.close()
            return render_template("message.html",
                                 heading="Email Exists",
                                 message="Email already exists. Please use another email.",
                                 back_url=url_for("user_edit", user_id=user_id))
    
    # Update user
    cur.execute("""
        UPDATE users 
        SET role=?, full_name=?, email=?, department=?, 
            employee_id=?, phone=?, is_active=?
        WHERE user_id=?
    """, (role, full_name, email, department, employee_id, phone, 
          1 if is_active else 0, user_id))
    
    conn.commit()
    conn.close()
    
    log_activity("UPDATE", "USERS", f"Updated user ID: {user_id}")
    audit("UPDATE_USER", f"UserID:{user_id}", f"Updated profile details")
    
    return redirect(url_for("user_view", user_id=user_id))

@app.route("/users/<int:user_id>/delete", methods=["POST"])
@login_required
@role_required("SUPER_ADMIN")
def user_delete(user_id):
    """Delete user (SUPER_ADMIN only)"""
    if user_id == session["user_id"]:
        return jsonify({"success": False, "message": "You cannot delete your own account"})
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Get user info before deletion
    cur.execute("SELECT username, role FROM users WHERE user_id=?", (user_id,))
    user = cur.fetchone()
    
    if not user:
        conn.close()
        return jsonify({"success": False, "message": "User not found"})
    
    # Check if user has created workers
    cur.execute("SELECT COUNT(*) FROM workers WHERE created_by=?", (user_id,))
    worker_count = cur.fetchone()[0]
    
    if worker_count > 0:
        conn.close()
        return jsonify({"success": False, "message": f"Cannot delete user. They have created {worker_count} workers. Deactivate instead."})
    
    # Delete user activities
    cur.execute("DELETE FROM user_activities WHERE user_id=?", (user_id,))
    
    # Delete user
    cur.execute("DELETE FROM users WHERE user_id=?", (user_id,))
    
    conn.commit()
    conn.close()
    
    log_activity("DELETE", "USERS", f"Deleted user: {user['username']}")
    audit("DELETE_USER", f"User:{user['username']}", f"User deleted permanently")
    
    return jsonify({"success": True, "message": "User deleted successfully"})

@app.route("/users/<int:user_id>/toggle")
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def user_toggle(user_id):
    """Activate/Deactivate user"""
    if user_id == session["user_id"]:
        return render_template("message.html",
                             heading="Cannot Deactivate Self",
                             message="You cannot deactivate your own account",
                             back_url=url_for("users_list"))
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Get current status
    cur.execute("SELECT username, is_active FROM users WHERE user_id=?", (user_id,))
    user = cur.fetchone()
    
    if not user:
        conn.close()
        return render_template("message.html",
                             heading="User Not Found",
                             message="User does not exist",
                             back_url=url_for("users_list"))
    
    # Toggle status
    new_status = 0 if user["is_active"] else 1
    cur.execute("UPDATE users SET is_active=? WHERE user_id=?", (new_status, user_id))
    conn.commit()
    conn.close()
    
    status_text = "activated" if new_status else "deactivated"
    log_activity("UPDATE", "USERS", f"{status_text} user: {user['username']}")
    audit("TOGGLE_USER", f"User:{user['username']}", f"Status:{status_text}")
    
    return redirect(url_for("users_list"))

@app.route("/users/<int:user_id>/reset-password", methods=["POST"])
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def user_reset_password(user_id):
    """Reset user password"""
    new_password = request.form.get("new_password", "").strip()
    confirm_password = request.form.get("confirm_password", "").strip()
    generate_random = request.form.get("generate_random", "false") == "true"
    
    if generate_random:
        import random
        import string
        new_password = ''.join(random.choices(string.ascii_letters + string.digits, k=12))
        confirm_password = new_password
    else:
        if not new_password or not confirm_password:
            return jsonify({"success": False, "message": "Both password fields are required"})
        
        if new_password != confirm_password:
            return jsonify({"success": False, "message": "Passwords do not match"})
        
        if len(new_password) < 6:
            return jsonify({"success": False, "message": "Password must be at least 6 characters"})
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Get username for logging
    cur.execute("SELECT username FROM users WHERE user_id=?", (user_id,))
    user = cur.fetchone()
    
    if not user:
        conn.close()
        return jsonify({"success": False, "message": "User not found"})
    
    # Update password
    cur.execute("UPDATE users SET password_hash=? WHERE user_id=?",
                (generate_password_hash(new_password), user_id))
    
    conn.commit()
    conn.close()
    
    log_activity("UPDATE", "USERS", f"Reset password for user: {user['username']}")
    audit("RESET_PASSWORD", f"User:{user['username']}", "Password reset by admin")
    
    if generate_random:
        return jsonify({"success": True, "message": f"Password reset successfully. New password: {new_password}", "password": new_password})
    else:
        return jsonify({"success": True, "message": "Password reset successfully"})

@app.route("/users/<int:user_id>/impersonate")
@login_required
@role_required("SUPER_ADMIN")
def user_impersonate(user_id):
    """Impersonate user (SUPER_ADMIN only)"""
    if user_id == session["user_id"]:
        return redirect(url_for("dashboard"))
    
    conn = db_conn()
    cur = conn.cursor()
    
    cur.execute("SELECT * FROM users WHERE user_id=? AND is_active=1", (user_id,))
    user = cur.fetchone()
    
    if not user:
        conn.close()
        return render_template("message.html",
                             heading="User Not Found",
                             message="User does not exist or is inactive",
                             back_url=url_for("users_list"))
    
    # Store original user info in session
    if "original_user" not in session:
        session["original_user"] = {
            "user_id": session["user_id"],
            "username": session["username"],
            "role": session["role"],
            "full_name": session.get("full_name"),
            "department": session.get("department")
        }
    
    # Set impersonated session
    session["user_id"] = user["user_id"]
    session["username"] = user["username"]
    session["role"] = user["role"]
    session["full_name"] = user["full_name"] or user["username"]
    session["department"] = user["department"]
    session["employee_id"] = user["employee_id"]
    session["is_impersonating"] = True
    
    conn.close()
    
    log_activity("IMPERSONATE", "USERS", f"Impersonating user: {user['username']}")
    audit("IMPERSONATE", f"User:{user['username']}", f"Impersonated by {session['original_user']['username']}")
    
    return redirect(url_for("dashboard"))

@app.route("/users/stop-impersonate")
@login_required
def stop_impersonate():
    """Stop impersonating user"""
    if not session.get("is_impersonating"):
        return redirect(url_for("dashboard"))
    
    original_user = session.get("original_user", {})
    
    if original_user:
        session["user_id"] = original_user["user_id"]
        session["username"] = original_user["username"]
        session["role"] = original_user["role"]
        session["full_name"] = original_user.get("full_name", original_user["username"])
        session["department"] = original_user.get("department")
        
        # Clear impersonation data
        session.pop("original_user", None)
        session.pop("is_impersonating", None)
        
        log_activity("IMPERSONATE", "USERS", f"Stopped impersonation")
        audit("STOP_IMPERSONATE", "SYSTEM", "Returned to original user")
    
    return redirect(url_for("dashboard"))

@app.route("/users/export")
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def users_export():
    """Export users to Excel"""
    conn = db_conn()
    cur = conn.cursor()
    
    cur.execute("""
        SELECT user_id, username, role, full_name, email, department, 
               employee_id, phone, is_active, created_at, last_login, login_count
        FROM users
        ORDER BY user_id DESC
    """)
    
    users = cur.fetchall()
    
    # Create Excel file
    wb = Workbook()
    ws = wb.active
    ws.title = "Users"
    
    # Add headers
    headers = ["User ID", "Username", "Role", "Full Name", "Email", "Department", 
               "Employee ID", "Phone", "Status", "Created At", "Last Login", "Login Count"]
    ws.append(headers)
    
    # Add data
    for user in users:
        ws.append([
            user["user_id"],
            user["username"],
            user["role"],
            user["full_name"] or "",
            user["email"] or "",
            user["department"] or "",
            user["employee_id"] or "",
            user["phone"] or "",
            "Active" if user["is_active"] else "Inactive",
            user["created_at"],
            user["last_login"] or "Never",
            user["login_count"] or 0
        ])
    
    # Save to buffer
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    
    conn.close()
    
    log_activity("EXPORT", "USERS", "Exported users list to Excel")
    audit("EXPORT_USERS", "SYSTEM", f"Exported {len(users)} users")
    
    filename = f"users_export_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/users/bulk-action", methods=["POST"])
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def users_bulk_action():
    """Perform bulk actions on users"""
    action = request.form.get("action", "").strip()
    user_ids = request.form.getlist("user_ids")
    
    if not user_ids:
        return jsonify({"success": False, "message": "No users selected"})
    
    if not action:
        return jsonify({"success": False, "message": "No action specified"})
    
    conn = db_conn()
    cur = conn.cursor()
    
    try:
        user_ids = [int(uid) for uid in user_ids if uid.isdigit()]
        
        # Check if trying to perform action on self
        if session["user_id"] in user_ids and action in ["deactivate", "delete"]:
            return jsonify({"success": False, "message": "You cannot perform this action on your own account"})
        
        placeholders = ','.join(['?'] * len(user_ids))
        
        if action == "activate":
            cur.execute(f"UPDATE users SET is_active=1 WHERE user_id IN ({placeholders})", user_ids)
            message = f"Activated {len(user_ids)} user(s)"
            
        elif action == "deactivate":
            # Don't deactivate self
            filtered_ids = [uid for uid in user_ids if uid != session["user_id"]]
            if not filtered_ids:
                return jsonify({"success": False, "message": "No valid users to deactivate"})
            
            placeholders = ','.join(['?'] * len(filtered_ids))
            cur.execute(f"UPDATE users SET is_active=0 WHERE user_id IN ({placeholders})", filtered_ids)
            message = f"Deactivated {len(filtered_ids)} user(s)"
            
        elif action == "delete":
            # Only SUPER_ADMIN can delete
            if session["role"] != "SUPER_ADMIN":
                return jsonify({"success": False, "message": "Only SUPER_ADMIN can delete users"})
            
            # Check if any user has created workers
            placeholders_str = ','.join(['?'] * len(user_ids))
            cur.execute(f"SELECT COUNT(*) FROM workers WHERE created_by IN ({placeholders_str})", user_ids)
            worker_count = cur.fetchone()[0]
            
            if worker_count > 0:
                return jsonify({"success": False, "message": f"Cannot delete users. They have created {worker_count} workers total."})
            
            # Delete user activities
            cur.execute(f"DELETE FROM user_activities WHERE user_id IN ({placeholders_str})", user_ids)
            
            # Delete users
            cur.execute(f"DELETE FROM users WHERE user_id IN ({placeholders_str})", user_ids)
            message = f"Deleted {len(user_ids)} user(s)"
            
        else:
            return jsonify({"success": False, "message": "Invalid action"})
        
        conn.commit()
        conn.close()
        
        log_activity("BULK", "USERS", f"Bulk action '{action}' on {len(user_ids)} users")
        audit("BULK_USER_ACTION", f"Action:{action}", f"Affected {len(user_ids)} users")
        
        return jsonify({"success": True, "message": message})
        
    except Exception as e:
        conn.rollback()
        conn.close()
        return jsonify({"success": False, "message": f"Error: {str(e)}"})

# ---------- ROUTES: WORKER MANAGEMENT ----------
@app.route("/workers")
@login_required
def workers_list():
    """List workers with role-based filtering"""
    search_query = request.args.get("q", "").strip()
    status_filter = request.args.get("status", "all")
    department_filter = request.args.get("department", "")
    assigned_filter = request.args.get("assigned", "")
    
    user_role = session.get("role", "GUEST")
    user_id = session.get("user_id")
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Build query based on permissions
    conditions = []
    params = []
    conditions.append("w.is_deleted = 0")

    
    if user_role == "SUPER_ADMIN" or user_role == "ADMIN" or user_role == "HR_MANAGER":
        # Can see all workers
        pass
    elif user_role == "HR_STAFF":
        # Can see workers they created or are assigned to them
        conditions.append("(w.created_by=? OR w.assigned_to=?)")
        params.extend([user_id, user_id])
    elif user_role == "DEPARTMENT_HEAD":
        # Can see workers in their department
        conditions.append("w.department=?")
        params.append(session.get("department", ""))
    elif user_role == "VIEWER":
        # Can see workers assigned to them
        conditions.append("w.assigned_to=?")
        params.append(user_id)
    else:  # GUEST
        conditions.append("1=0")  # See nothing
    
    # Apply filters
    if search_query:
        conditions.append("(w.name LIKE ? OR w.passport_no LIKE ? OR w.position LIKE ?)")
        params.extend([f"%{search_query}%", f"%{search_query}%", f"%{search_query}%"])
    
    if status_filter == "active":
        conditions.append("w.status='ACTIVE'")
    elif status_filter == "inactive":
        conditions.append("w.status='INACTIVE'")
    
    if department_filter:
        conditions.append("w.department=?")
        params.append(department_filter)
    
    if assigned_filter == "me":
        conditions.append("w.assigned_to=?")
        params.append(user_id)
    elif assigned_filter == "unassigned":
        conditions.append("w.assigned_to IS NULL")
    
    where_clause = "WHERE " + " AND ".join(conditions) if conditions else ""
    
    # Get workers
    cur.execute(f"""
        SELECT w.*, 
               u.username as assigned_to_name,
               creator.username as creator_name,
               (SELECT entry_date FROM service_periods WHERE worker_id=w.worker_id AND exit_date IS NULL) as entry_date
        FROM workers w
        LEFT JOIN users u ON w.assigned_to = u.user_id
        LEFT JOIN users creator ON w.created_by = creator.user_id
        {where_clause}
        ORDER BY w.created_at DESC
    """, params)
    
    workers = cur.fetchall()
    
    # Format workers with additional info
    rows = []
    for worker in workers:
        active_period = get_active_period(conn, worker["worker_id"])
        
        if active_period:
            years = years_between(parse_date(active_period["entry_date"]), date.today())
            ticket = ticket_status(years)
        else:
            years = None
            ticket = None
        
        rows.append({
            "worker_id": worker["worker_id"],
            "name": worker["name"],
            "passport_no": worker["passport_no"],
            "department": worker["department"],
            "position": worker["position"],
            "status": worker["status"],
            "assigned_to": worker["assigned_to_name"],
            "creator": worker["creator_name"],
            "active_years": years,
            "active_ticket": ticket,
            "can_edit": can_edit_worker(worker["worker_id"])
        })
    
    # Get departments for filter
    cur.execute("SELECT DISTINCT department FROM workers WHERE department IS NOT NULL ORDER BY department")
    departments = [row["department"] for row in cur.fetchall()]
    
    # Get users for assignment filter
    cur.execute("SELECT user_id, username, full_name FROM users WHERE is_active=1 ORDER BY username")
    users = cur.fetchall()
    
    conn.close()
    
    log_activity("VIEW", "WORKERS", "Viewed workers list")
    return render_template("workers_list.html", 
                         rows=rows, 
                         q=search_query,
                         status_filter=status_filter,
                         department_filter=department_filter,
                         assigned_filter=assigned_filter,
                         departments=departments,
                         users=users,
                         can_create=has_permission("create_worker"))

@app.route("/workers/new")
@login_required
@permission_required("create_worker")
def worker_new():
    """Add new worker form"""
    conn = db_conn()
    cur = conn.cursor()
    
    # Get departments
    cur.execute("SELECT DISTINCT department FROM workers WHERE department IS NOT NULL ORDER BY department")
    departments = [row["department"] for row in cur.fetchall()]
    
    # Get users for assignment
    cur.execute("""
        SELECT user_id, username, full_name, role 
        FROM users 
        WHERE is_active=1 AND role IN ('HR_STAFF', 'HR_MANAGER', 'ADMIN', 'SUPER_ADMIN')
        ORDER BY username
    """)
    users = cur.fetchall()
    
    conn.close()
    
    return render_template("worker_new.html", 
                         departments=departments,
                         users=users,
                         today_iso=date.today().isoformat())

@app.route("/workers/create", methods=["POST"])
@login_required
@permission_required("create_worker")
def worker_create():
    """Create new worker"""
    # Get form data
    name = request.form.get("name", "").strip()
    passport_no = request.form.get("passport_no", "").strip()
    nationality = request.form.get("nationality", "").strip()
    department = request.form.get("department", "").strip()
    position = request.form.get("position", "").strip()
    salary_grade = request.form.get("salary_grade", "").strip()
    status = request.form.get("status", "ACTIVE")
    assigned_to = request.form.get("assigned_to", "").strip()
    
    entry_date = request.form.get("entry_date", "").strip()
    permit_duration = request.form.get("permit_duration", "").strip()
    entry_reason = request.form.get("entry_reason", "New Hire")
    
    # Validate required fields
    if not all([name, passport_no, entry_date, permit_duration]):
        return render_template("message.html",
                             heading="Incomplete Form",
                             message="Name, passport, entry date and permit duration are required",
                             back_url=url_for("worker_new"))
    
    try:
        parse_date(entry_date)
    except ValueError:
        return render_template("message.html",
                             heading="Invalid Date",
                             message="Please enter a valid date (YYYY-MM-DD)",
                             back_url=url_for("worker_new"))
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Check for duplicate passport
    cur.execute("SELECT worker_id FROM workers WHERE passport_no=?", (passport_no,))
    existing = cur.fetchone()
    if existing:
        conn.close()
        return render_template("message.html",
                             heading="Duplicate Passport",
                             message=f"Passport {passport_no} already exists.",
                             back_url=url_for("worker_detail", worker_id=existing['worker_id']))
    
    # Create worker
    now = datetime.now().isoformat(timespec="seconds")
    assigned_to_id = int(assigned_to) if assigned_to and assigned_to.isdigit() else None
    
    cur.execute("""
        INSERT INTO workers (name, passport_no, nationality, department, position, 
                           salary_grade, status, created_at, created_by, assigned_to)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (name, passport_no, nationality, department, position, 
          salary_grade, status, now, session["user_id"], assigned_to_id))
    
    worker_id = cur.lastrowid
    
    # Create initial service period
    cur.execute("""
        INSERT INTO service_periods 
        (worker_id, entry_date, permit_duration, entry_reason, created_at, created_by)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (worker_id, entry_date, permit_duration, entry_reason, now, session["user_id"]))
    
    conn.commit()
    conn.close()
    
    log_activity("CREATE", "WORKERS", f"Created worker: {name} ({passport_no})")
    audit("CREATE_WORKER", f"Passport:{passport_no}", 
          f"Name:{name}, Entry:{entry_date}, Dept:{department}")
    
    return redirect(url_for("worker_detail", worker_id=worker_id))

@app.route("/worker/<int:worker_id>")
@login_required
def worker_detail(worker_id):
    """View worker details"""
    if not can_view_worker(worker_id):
        return render_template("error.html",
                             error_code="403",
                             error_title="Access Denied",
                             error_message="You do not have permission to view this worker.")
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Get worker info
    cur.execute("""
        SELECT w.*, 
               u.username as assigned_to_name,
               u.full_name as assigned_to_fullname,
               creator.username as creator_name
        FROM workers w
        LEFT JOIN users u ON w.assigned_to = u.user_id
        LEFT JOIN users creator ON w.created_by = creator.user_id
        WHERE w.worker_id=?
    """, (worker_id,))
    
    worker = cur.fetchone()
    
    if not worker:
        conn.close()
        return render_template("error.html",
                             error_code="404",
                             error_title="Worker Not Found",
                             error_message="The requested worker does not exist.")
    
    # Get active period
    active_period = get_active_period(conn, worker_id)
    
    # Get all service periods
    cur.execute("""
        SELECT p.*, u.username as creator_name
        FROM service_periods p
        LEFT JOIN users u ON p.created_by = u.user_id
        WHERE p.worker_id=?
        ORDER BY p.period_id DESC
    """, (worker_id,))
    
    periods = cur.fetchall()
    
    # Get audit logs for this worker
    cur.execute("""
        SELECT * FROM audit_logs
        WHERE target LIKE ?
        ORDER BY created_at DESC
        LIMIT 20
    """, (f"%{worker['passport_no']}%",))
    
    audit_logs = cur.fetchall()
    
    conn.close()
    
    # Calculate statistics
        
    active_years = None
    active_ticket = None
    duration_text = "-"
    countdown_1way = "-"
    countdown_2way = "-"

    if active_period:
        entry = parse_date(active_period["entry_date"])
        today = date.today()

        # Service Year (permit year)
        active_years = years_between(entry, today)

        # Exact duration (years, months, days)
        y, m, d = exact_duration(entry, today)
        duration_text = f"{y} years {m} months {d} days"

        # Ticket ikut service year
        active_ticket = ticket_status(active_years)

        countdown_1way = countdown_text(active_period["entry_date"], 3)
        countdown_2way = countdown_text(active_period["entry_date"], 5)


    
    # Format periods for display
    formatted_periods = []
    for period in periods:
        entry = parse_date(period["entry_date"])
        exit_date = parse_date(period["exit_date"]) if period["exit_date"] else date.today()
        years = years_between(entry, exit_date)
        
        formatted_periods.append({
            "period_id": period["period_id"],
            "entry_date": period["entry_date"],
            "exit_date": period["exit_date"],
            "permit_duration": period["permit_duration"],
            "years_calc": years,
            "ticket_calc": ticket_status(years),
            "entry_reason": period["entry_reason"],
            "exit_reason": period["exit_reason"] or "-",
            "creator": period["creator_name"],
            "remarks": period["remarks"]
        })
    
    log_activity("VIEW", "WORKERS", f"Viewed worker: {worker['name']}")
    return render_template(
    "worker_detail.html",
    worker=worker,
    active_period=active_period,
    active_years=active_years,
    duration_text=duration_text,   # 👈 WAJIB TAMBAH
    active_ticket=active_ticket,
    countdown_one_way=countdown_1way,
    countdown_two_way=countdown_2way,
    periods=formatted_periods,
    audit_logs=audit_logs,
    entry_reasons=ENTRY_REASONS,
    exit_reasons=EXIT_REASONS,
    can_edit=can_edit_worker(worker_id),
    can_assign=has_permission("edit_all_workers")
)


@app.route("/worker/<int:worker_id>/edit")
@login_required
def worker_edit(worker_id):
    """Edit worker form"""
    if not can_edit_worker(worker_id):
        return render_template("error.html",
                             error_code="403",
                             error_title="Access Denied",
                             error_message="You do not have permission to edit this worker.")
    
    conn = db_conn()
    cur = conn.cursor()
    
    cur.execute("SELECT * FROM workers WHERE worker_id=?", (worker_id,))
    worker = cur.fetchone()
    
    if not worker:
        conn.close()
        return render_template("error.html",
                             error_code="404",
                             error_title="Worker Not Found",
                             error_message="The requested worker does not exist.")
    
    # Get departments
    cur.execute("SELECT DISTINCT department FROM workers WHERE department IS NOT NULL ORDER BY department")
    departments = [row["department"] for row in cur.fetchall()]
    
    # Get users for assignment
    cur.execute("""
        SELECT user_id, username, full_name, role 
        FROM users 
        WHERE is_active=1 AND role IN ('HR_STAFF', 'HR_MANAGER', 'ADMIN', 'SUPER_ADMIN')
        ORDER BY username
    """)
    users = cur.fetchall()
    
    conn.close()
    
    return render_template("worker_edit.html",
                         worker=worker,
                         departments=departments,
                         users=users)

@app.route("/worker/<int:worker_id>/update", methods=["POST"])
@login_required
def worker_update(worker_id):
    """Update worker"""
    if not can_edit_worker(worker_id):
        return render_template("error.html",
                             error_code="403",
                             error_title="Access Denied",
                             error_message="You do not have permission to edit this worker.")
    
    # Get form data
    name = request.form.get("name", "").strip()
    passport_no = request.form.get("passport_no", "").strip()
    nationality = request.form.get("nationality", "").strip()
    department = request.form.get("department", "").strip()
    position = request.form.get("position", "").strip()
    salary_grade = request.form.get("salary_grade", "").strip()
    status = request.form.get("status", "ACTIVE")
    assigned_to = request.form.get("assigned_to", "").strip()
    
    # Validate
    if not name or not passport_no:
        return render_template("message.html",
                             heading="Incomplete Form",
                             message="Name and passport are required",
                             back_url=url_for("worker_edit", worker_id=worker_id))
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Check for duplicate passport (excluding current worker)
    cur.execute("SELECT worker_id FROM workers WHERE passport_no=? AND worker_id!=?", 
                (passport_no, worker_id))
    if cur.fetchone():
        conn.close()
        return render_template("message.html",
                             heading="Duplicate Passport",
                             message=f"Passport {passport_no} already exists for another worker.",
                             back_url=url_for("worker_edit", worker_id=worker_id))
    
    # Update worker
    assigned_to_id = int(assigned_to) if assigned_to and assigned_to.isdigit() else None
    
    cur.execute("""
        UPDATE workers 
        SET name=?, passport_no=?, nationality=?, department=?, 
            position=?, salary_grade=?, status=?, assigned_to=?
        WHERE worker_id=?
    """, (name, passport_no, nationality, department, 
          position, salary_grade, status, assigned_to_id, worker_id))
    
    conn.commit()
    
    # Get worker info for audit
    cur.execute("SELECT name, passport_no FROM workers WHERE worker_id=?", (worker_id,))
    worker = cur.fetchone()
    
    conn.close()
    
    log_activity("UPDATE", "WORKERS", f"Updated worker: {name} ({passport_no})")
    audit("UPDATE_WORKER", f"Passport:{passport_no}", 
          f"Updated details for {name}")
    
    return redirect(url_for("worker_detail", worker_id=worker_id))

@app.route("/worker/<int:worker_id>/delete", methods=["POST"])
@login_required
def worker_delete(worker_id):
    if not can_edit_worker(worker_id):
        return render_template(
            "error.html",
            error_code="403",
            error_title="Access Denied",
            error_message="You do not have permission to delete this worker."
        )

    conn = db_conn()
    cur = conn.cursor()

    # Ambil info worker DULU
    cur.execute("SELECT name, passport_no FROM workers WHERE worker_id=?", (worker_id,))
    worker = cur.fetchone()

    if not worker:
        conn.close()
        return render_template(
            "error.html",
            error_code="404",
            error_title="Worker Not Found",
            error_message="The worker does not exist."
        )

    # ✅ SOFT DELETE
    cur.execute("""
        UPDATE workers
        SET is_deleted = 1,
            status = 'INACTIVE',
            deleted_at = ?,
            deleted_by = ?
        WHERE worker_id = ?
    """, (
        datetime.now().isoformat(timespec="seconds"),
        session["user_id"],
        worker_id
    ))

    conn.commit()
    conn.close()

    log_activity("DELETE", "WORKERS", f"Deleted worker {worker['name']}")
    audit(
        "DELETE_WORKER",
        f"Passport:{worker['passport_no']}",
        f"Worker soft-deleted by {session.get('username')}"
    )

    return redirect(url_for("workers_list"))



@app.route("/worker/<int:worker_id>/leave", methods=["POST"])
@login_required
def leave_country(worker_id):
    """Mark worker as leaving the country"""
    if not can_edit_worker(worker_id):
        return render_template("error.html",
                             error_code="403",
                             error_title="Access Denied",
                             error_message="You do not have permission to edit this worker.")
    
    exit_date = request.form.get("exit_date", "").strip()
    exit_reason = request.form.get("exit_reason", "").strip()
    remarks = request.form.get("remarks", "").strip()
    
    if not exit_date or not exit_reason:
        return render_template("message.html",
                             heading="Incomplete Form",
                             message="Exit date and reason are required",
                             back_url=url_for("worker_detail", worker_id=worker_id))
    
    try:
        exit_d = parse_date(exit_date)
    except ValueError:
        return render_template("message.html",
                             heading="Invalid Date",
                             message="Please enter a valid date (YYYY-MM-DD)",
                             back_url=url_for("worker_detail", worker_id=worker_id))
    
    conn = db_conn()
    
    # Get active period
    active_period = get_active_period(conn, worker_id)
    if not active_period:
        conn.close()
        return render_template("message.html",
                             heading="No Active Period",
                             message="Worker is not currently active",
                             back_url=url_for("worker_detail", worker_id=worker_id))
    
    # Validate exit date is after entry date
    entry_d = parse_date(active_period["entry_date"])
    if exit_d < entry_d:
        conn.close()
        return render_template("message.html",
                             heading="Invalid Date",
                             message="Exit date cannot be before entry date",
                             back_url=url_for("worker_detail", worker_id=worker_id))
    
    # Update service period
    cur = conn.cursor()
    cur.execute("""
        UPDATE service_periods
        SET exit_date=?, exit_reason=?, remarks=?
        WHERE period_id=?
    """, (exit_date, exit_reason, remarks, active_period["period_id"]))
    
    conn.commit()
    
    # Get passport for audit
    cur.execute("SELECT passport_no, name FROM workers WHERE worker_id=?", (worker_id,))
    worker = cur.fetchone()
    
    conn.close()
    
    log_activity("UPDATE", "WORKERS", f"Marked worker {worker['name']} as left country")
    audit("LEAVE_COUNTRY", f"Passport:{worker['passport_no']}",
          f"Exit:{exit_date}, Reason:{exit_reason}")
    
    return redirect(url_for("worker_detail", worker_id=worker_id))

@app.route("/worker/<int:worker_id>/reentry", methods=["POST"])
@login_required
def reentry(worker_id):
    """Create new service period for re-entry"""
    if not can_edit_worker(worker_id):
        return render_template("error.html",
                             error_code="403",
                             error_title="Access Denied",
                             error_message="You do not have permission to edit this worker.")
    
    entry_date = request.form.get("entry_date", "").strip()
    permit_duration = request.form.get("permit_duration", "").strip()
    entry_reason = request.form.get("entry_reason", "").strip()
    remarks = request.form.get("remarks", "").strip()
    
    if not all([entry_date, permit_duration, entry_reason]):
        return render_template("message.html",
                             heading="Incomplete Form",
                             message="All fields are required",
                             back_url=url_for("worker_detail", worker_id=worker_id))
    
    try:
        parse_date(entry_date)
    except ValueError:
        return render_template("message.html",
                             heading="Invalid Date",
                             message="Please enter a valid date (YYYY-MM-DD)",
                             back_url=url_for("worker_detail", worker_id=worker_id))
    
    conn = db_conn()
    
    # Check if worker already has active period
    active_period = get_active_period(conn, worker_id)
    if active_period:
        conn.close()
        return render_template("message.html",
                             heading="Already Active",
                             message="Worker already has an active period. Mark as leave first.",
                             back_url=url_for("worker_detail", worker_id=worker_id))
    
    # Create new service period
    now = datetime.now().isoformat(timespec="seconds")
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO service_periods
        (worker_id, entry_date, permit_duration, entry_reason, remarks, created_at, created_by)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (worker_id, entry_date, permit_duration, entry_reason, remarks, now, session["user_id"]))
    
    conn.commit()
    
    # Get passport for audit
    cur.execute("SELECT passport_no, name FROM workers WHERE worker_id=?", (worker_id,))
    worker = cur.fetchone()
    
    conn.close()
    
    log_activity("CREATE", "WORKERS", f"Created re-entry for worker {worker['name']}")
    audit("REENTRY", f"Passport:{worker['passport_no']}",
          f"Entry:{entry_date}, Reason:{entry_reason}")
    
    return redirect(url_for("worker_detail", worker_id=worker_id))

# ---------- ROUTES: REPORTS ----------
@app.route("/reports")
@login_required
def reports():
    """Generate various reports"""
    report_type = request.args.get("type", "active")
    date_from = request.args.get("from", "").strip()
    date_to = request.args.get("to", "").strip()
    department = request.args.get("department", "").strip()
    
    user_role = session.get("role", "GUEST")
    user_id = session.get("user_id")
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Build base query based on permissions
    base_conditions = []
    params = []
    
    if user_role not in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER"]:
        base_conditions.append("(w.created_by=? OR w.assigned_to=?)")
        params.extend([user_id, user_id])
    
    if department:
        base_conditions.append("w.department=?")
        params.append(department)
    
    if report_type == "active":
        headers = ["Worker ID", "Name", "Passport", "Department", "Entry Date", "Years", "Ticket Status", "Assigned To"]
        
        where_clause = "WHERE " + " AND ".join(base_conditions + ["p.exit_date IS NULL"]) if base_conditions else "WHERE p.exit_date IS NULL"
        
        cur.execute(f"""
            SELECT w.worker_id, w.name, w.passport_no, w.department, p.entry_date, u.username as assigned_to
            FROM workers w
            JOIN service_periods p ON p.worker_id = w.worker_id
            LEFT JOIN users u ON w.assigned_to = u.user_id
            {where_clause}
            ORDER BY w.worker_id DESC
        """, params)
        
        rows = []
        for row in cur.fetchall():
            years = years_between(parse_date(row["entry_date"]), date.today())
            rows.append([
                row["worker_id"],
                row["name"],
                row["passport_no"],
                row["department"],
                row["entry_date"],
                years,
                ticket_status(years),
                row["assigned_to"] or "Unassigned"
            ])
    
    elif report_type == "overseas":
        headers = ["Worker ID", "Name", "Passport", "Department", "Last Exit", "Exit Reason", "Days Overseas"]
        
        # Subquery to get latest exit
        where_clause = "WHERE " + " AND ".join(base_conditions + ["latest_exit.exit_date IS NOT NULL"]) if base_conditions else "WHERE latest_exit.exit_date IS NOT NULL"
        
        cur.execute(f"""
            SELECT w.worker_id, w.name, w.passport_no, w.department,
                   latest_exit.exit_date, latest_exit.exit_reason
            FROM workers w
            LEFT JOIN (
                SELECT worker_id, exit_date, exit_reason,
                       ROW_NUMBER() OVER (PARTITION BY worker_id ORDER BY period_id DESC) as rn
                FROM service_periods
                WHERE exit_date IS NOT NULL
            ) latest_exit ON w.worker_id = latest_exit.worker_id AND latest_exit.rn = 1
            {where_clause}
            ORDER BY w.worker_id DESC
        """, params)
        
        rows = []
        for row in cur.fetchall():
            if row["exit_date"]:
                exit_d = parse_date(row["exit_date"])
                days_overseas = (date.today() - exit_d).days
            else:
                days_overseas = 0
            
            rows.append([
                row["worker_id"],
                row["name"],
                row["passport_no"],
                row["department"],
                row["exit_date"] or "-",
                row["exit_reason"] or "-",
                days_overseas
            ])
    
    elif report_type == "tickets":
        headers = ["Passport", "Name", "Department", "Entry Date", "Years", "Ticket", 
                   "1-Way Countdown", "2-Way Countdown", "Status"]
        
        where_clause = "WHERE " + " AND ".join(base_conditions + ["p.exit_date IS NULL"]) if base_conditions else "WHERE p.exit_date IS NULL"
        
        cur.execute(f"""
            SELECT w.passport_no, w.name, w.department, p.entry_date, w.status
            FROM workers w
            JOIN service_periods p ON p.worker_id = w.worker_id
            {where_clause}
            ORDER BY w.worker_id DESC
        """, params)
        
        rows = []
        for row in cur.fetchall():
            years = years_between(parse_date(row["entry_date"]), date.today())
            rows.append([
                row["passport_no"],
                row["name"],
                row["department"],
                row["entry_date"],
                years,
                ticket_status(years),
                countdown_text(row["entry_date"], 3),
                countdown_text(row["entry_date"], 5),
                row["status"]
            ])
    
    else:  # periods report
        headers = ["Period ID", "Worker ID", "Passport", "Name", "Entry", "Exit", 
                   "Entry Reason", "Exit Reason", "Years", "Ticket", "Created By"]
        
        date_conditions = []
        if date_from:
            date_conditions.append("p.entry_date >= ?")
            params.append(date_from)
        if date_to:
            date_conditions.append("p.entry_date <= ?")
            params.append(date_to)
        
        all_conditions = base_conditions + date_conditions
        where_clause = "WHERE " + " AND ".join(all_conditions) if all_conditions else ""
        
        sql = f"""
            SELECT p.period_id, p.worker_id, w.passport_no, w.name, p.entry_date, 
                   p.exit_date, p.entry_reason, p.exit_reason, u.username as creator
            FROM service_periods p
            JOIN workers w ON w.worker_id = p.worker_id
            LEFT JOIN users u ON p.created_by = u.user_id
            {where_clause}
            ORDER BY p.period_id DESC
        """
        
        cur.execute(sql, params)
        
        rows = []
        for row in cur.fetchall():
            entry = parse_date(row["entry_date"])
            exit_date = parse_date(row["exit_date"]) if row["exit_date"] else date.today()
            years = years_between(entry, exit_date)
            
            rows.append([
                row["period_id"],
                row["worker_id"],
                row["passport_no"],
                row["name"],
                row["entry_date"],
                row["exit_date"] or "ACTIVE",
                row["entry_reason"],
                row["exit_reason"] or "-",
                years,
                ticket_status(years),
                row["creator"]
            ])
    
    # Get departments for filter
    cur.execute("SELECT DISTINCT department FROM workers WHERE department IS NOT NULL ORDER BY department")
    departments = [row["department"] for row in cur.fetchall()]
    
    conn.close()
    
    log_activity("VIEW", "REPORTS", f"Generated {report_type} report")
    return render_template("reports.html",
                         headers=headers,
                         rows=rows,
                         report_type=report_type,
                         date_from=date_from,
                         date_to=date_to,
                         department=department,
                         departments=departments,
                         can_export=has_permission("export_reports"))

@app.route("/reports/export")
@login_required
@permission_required("export_reports")
def report_export_excel():
    """Export report to Excel"""
    report_type = request.args.get("type", "active")
    date_from = request.args.get("from", "").strip()
    date_to = request.args.get("to", "").strip()
    department = request.args.get("department", "").strip()
    
    # Get data (reuse reports logic)
    # This is simplified - in practice you would reuse the query logic
    
    # Create Excel file
    wb = Workbook()
    ws = wb.active
    ws.title = f"Report_{report_type}"
    
    # Add headers (simplified)
    headers = ["Worker ID", "Name", "Passport", "Entry Date", "Years", "Ticket Status"]
    ws.append(headers)
    
    # Add sample data (in real app, fetch from database)
    ws.append([1, "John Doe", "A1234567", "2023-01-15", 1, "No Free Ticket"])
    
    # Save to buffer
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    
    # Log export
    log_activity("EXPORT", "REPORTS", f"Exported {report_type} report")
    audit("EXPORT_REPORT", report_type.upper(), 
          f"Exported report with filters: from={date_from}, to={date_to}")
    
    filename = f"airticket_report_{report_type}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---------- ROUTES: AUDIT LOG ----------
@app.route("/audit")
@login_required
@role_required("SUPER_ADMIN", "ADMIN", "HR_MANAGER")
def audit_log():
    """View audit trail"""
    search_query = request.args.get("q", "").strip()
    action_filter = request.args.get("action", "").strip()
    date_from = request.args.get("from", "").strip()
    date_to = request.args.get("to", "").strip()
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Build query
    conditions = []
    params = []
    
    if search_query:
        conditions.append("(username LIKE ? OR target LIKE ? OR detail LIKE ?)")
        params.extend([f"%{search_query}%", f"%{search_query}%", f"%{search_query}%"])
    
    if action_filter:
        conditions.append("action = ?")
        params.append(action_filter)
    
    if date_from:
        conditions.append("created_at >= ?")
        params.append(date_from + " 00:00:00")
    
    if date_to:
        conditions.append("created_at <= ?")
        params.append(date_to + " 23:59:59")
    
    where_clause = "WHERE " + " AND ".join(conditions) if conditions else ""
    
    cur.execute(f"""
        SELECT * FROM audit_logs
        {where_clause}
        ORDER BY audit_id DESC
        LIMIT 1000
    """, params)
    
    logs = cur.fetchall()
    
    # Get distinct actions for filter
    cur.execute("SELECT DISTINCT action FROM audit_logs ORDER BY action")
    actions = [row["action"] for row in cur.fetchall()]
    
    conn.close()
    
    log_activity("VIEW", "AUDIT", "Viewed audit logs")
    return render_template("audit.html", 
                         logs=logs, 
                         q=search_query,
                         action_filter=action_filter,
                         date_from=date_from,
                         date_to=date_to,
                         actions=actions)

# ---------- ROUTES: SYSTEM & ADMIN ----------
@app.route("/system/stats")
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def system_stats():
    """System statistics"""
    conn = db_conn()
    cur = conn.cursor()
    
    # Overall stats
    stats = get_user_stats()
    
    # User stats by role
    cur.execute("""
        SELECT role, COUNT(*) as count, 
               SUM(CASE WHEN is_active=1 THEN 1 ELSE 0 END) as active
        FROM users
        GROUP BY role
        ORDER BY role
    """)
    role_stats = cur.fetchall()
    
    # Worker stats by department
    cur.execute("""
        SELECT department, COUNT(*) as count,
               SUM(CASE WHEN status='ACTIVE' THEN 1 ELSE 0 END) as active
        FROM workers
        WHERE department IS NOT NULL AND department != ''
        GROUP BY department
        ORDER BY department
    """)
    dept_stats = cur.fetchall()
    
    # Recent activities
    cur.execute("""
        SELECT * FROM audit_logs
        ORDER BY created_at DESC
        LIMIT 50
    """)
    recent_activities = cur.fetchall()
    
    # Login statistics
    cur.execute("""
        SELECT DATE(created_at) as date, COUNT(*) as count
        FROM audit_logs
        WHERE action = 'LOGIN'
        GROUP BY DATE(created_at)
        ORDER BY date DESC
        LIMIT 30
    """)
    login_stats = cur.fetchall()
    
    conn.close()
    
    log_activity("VIEW", "SYSTEM", "Viewed system statistics")
    return render_template("system_stats.html",
                         stats=stats,
                         role_stats=role_stats,
                         dept_stats=dept_stats,
                         recent_activities=recent_activities,
                         login_stats=login_stats)

@app.route("/system/backup")
@login_required
@role_required("SUPER_ADMIN")
def system_backup():
    """Backup database"""
    import shutil
    import os
    
    backup_dir = "backups"
    if not os.path.exists(backup_dir):
        os.makedirs(backup_dir)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_file = f"{backup_dir}/ticket_backup_{timestamp}.db"
    
    # Copy database file
    shutil.copy2(DB, backup_file)
    
    log_activity("BACKUP", "SYSTEM", "Created database backup")
    audit("BACKUP_DATABASE", "SYSTEM", f"Backup created: {backup_file}")
    
    return send_file(backup_file, as_attachment=True)


@app.route("/system/backups/list")
@login_required
@role_required("SUPER_ADMIN")
def list_backups():
    import os

    backup_dir = "backups"
    if not os.path.exists(backup_dir):
        return jsonify([])

    backups = []
    for f in sorted(os.listdir(backup_dir), reverse=True):
        if f.endswith(".db"):
            path = os.path.join(backup_dir, f)
            backups.append({
                "name": f,
                "size": os.path.getsize(path),
                "created": datetime.fromtimestamp(
                    os.path.getctime(path)
                ).strftime("%Y-%m-%d %H:%M:%S")
            })

    return jsonify(backups)

# ---------- ROUTES: PROFILE ----------
@app.route("/profile")
@login_required
def user_profile():
    """View and edit user profile"""
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("SELECT * FROM users WHERE user_id=?", (session["user_id"],))
    user = cur.fetchone()
    
    # Get user activities
    cur.execute("""
        SELECT * FROM user_activities
        WHERE user_id=?
        ORDER BY created_at DESC
        LIMIT 50
    """, (session["user_id"],))
    
    activities = cur.fetchall()
    
    # Get user stats
    stats = get_user_stats(session["user_id"])
    
    conn.close()
    
    return render_template("user_profile.html", 
                         user=user, 
                         activities=activities,
                         stats=stats)

@app.route("/profile/update", methods=["POST"])
@login_required
def profile_update():
    """Update user profile"""
    full_name = request.form.get("full_name", "").strip()
    email = request.form.get("email", "").strip()
    phone = request.form.get("phone", "").strip()
    
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("""
        UPDATE users 
        SET full_name=?, email=?, phone=?
        WHERE user_id=?
    """, (full_name, email, phone, session["user_id"]))
    
    conn.commit()
    
    # Update session
    session["full_name"] = full_name or session["username"]
    
    conn.close()
    
    log_activity("UPDATE", "PROFILE", "Updated profile information")
    audit("UPDATE_PROFILE", "USER", f"Updated profile: {full_name}")
    return redirect(url_for("user_profile"))

@app.route("/profile/password", methods=["POST"])
@login_required
def profile_password():
    """Change password"""
    current_password = request.form.get("current_password", "").strip()
    new_password = request.form.get("new_password", "").strip()
    confirm_password = request.form.get("confirm_password", "").strip()
    
    if not all([current_password, new_password, confirm_password]):
        return render_template("message.html",
                             heading="Incomplete Form",
                             message="All password fields are required",
                             back_url=url_for("user_profile"))
    
    if new_password != confirm_password:
        return render_template("message.html",
                             heading="Password Mismatch",
                             message="New passwords do not match",
                             back_url=url_for("user_profile"))
    
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("SELECT password_hash FROM users WHERE user_id=?", (session["user_id"],))
    user = cur.fetchone()
    
    if not check_password_hash(user["password_hash"], current_password):
        conn.close()
        return render_template("message.html",
                             heading="Invalid Password",
                             message="Current password is incorrect",
                             back_url=url_for("user_profile"))
    
    # Update password
    cur.execute("UPDATE users SET password_hash=? WHERE user_id=?",
                (generate_password_hash(new_password), session["user_id"]))
    conn.commit()
    conn.close()
    
    log_activity("UPDATE", "PROFILE", "Changed password")
    audit("CHANGE_PASSWORD", "USER", "Password changed successfully")
    return redirect(url_for("user_profile"))

# ---------- ERROR HANDLERS ----------
@app.errorhandler(404)
def not_found_error(error):
    return render_template('error.html',
                         error_code="404",
                         error_title="Page Not Found",
                         error_message="The page you are looking for does not exist."), 404

@app.errorhandler(403)
def forbidden_error(error):
    return render_template('error.html',
                         error_code="403",
                         error_title="Access Denied",
                         error_message="You do not have permission to access this page."), 403

@app.errorhandler(500)
def internal_error(error):
    return render_template('error.html',
                         error_code="500",
                         error_title="Server Error",
                         error_message="An internal server error occurred. Please try again later."), 500

@app.route("/workers/deleted")
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def deleted_workers():
    conn = db_conn()
    cur = conn.cursor()

    cur.execute("""
        SELECT w.*, 
               u.username AS deleted_by_name
        FROM workers w
        LEFT JOIN users u ON w.deleted_by = u.user_id
        WHERE w.is_deleted = 1
        ORDER BY w.deleted_at DESC
    """)

    workers = cur.fetchall()
    conn.close()

    return render_template(
        "workers_deleted.html",
        workers=workers
    )


@app.route("/worker/<int:worker_id>/restore", methods=["POST"])
@login_required
@role_required("SUPER_ADMIN", "ADMIN")
def restore_worker(worker_id):
    conn = db_conn()
    cur = conn.cursor()

    cur.execute("""
        UPDATE workers
        SET is_deleted = 0,
            status = 'ACTIVE'
        WHERE worker_id = ?
    """, (worker_id,))

    conn.commit()
    conn.close()

    log_activity("RESTORE", "WORKERS", f"Restored worker ID {worker_id}")
    audit("RESTORE_WORKER", f"WorkerID:{worker_id}", "Worker restored")

    return redirect(url_for("deleted_workers"))

@app.route("/admin")
@login_required
@role_required("SUPER_ADMIN")
def admin_panel():
    """
    Super Admin Control Panel
    """
    conn = db_conn()
    cur = conn.cursor()

    # Ringkas tapi berguna
    cur.execute("SELECT COUNT(*) FROM users")
    total_users = cur.fetchone()[0]

    cur.execute("SELECT COUNT(*) FROM workers")
    total_workers = cur.fetchone()[0]

    cur.execute("SELECT COUNT(*) FROM audit_logs")
    total_audits = cur.fetchone()[0]

    conn.close()

    return render_template(
        "admin_panel.html",
        total_users=total_users,
        total_workers=total_workers,
        total_audits=total_audits
    )
@app.route("/admin/backups/list")
@login_required
@role_required("SUPER_ADMIN")
def admin_backup_list():
    import os

    backup_dir = "backups"
    if not os.path.exists(backup_dir):
        return jsonify({"backups": []})

    backups = []
    for f in sorted(os.listdir(backup_dir), reverse=True):
        if f.endswith(".db"):
            path = os.path.join(backup_dir, f)
            backups.append({
                "name": f,
                "size": os.path.getsize(path),
                "created": datetime.fromtimestamp(
                    os.path.getctime(path)
                ).strftime("%Y-%m-%d %H:%M:%S")
            })

    return jsonify({"backups": backups})
@app.route("/admin/backups/delete/<path:filename>", methods=["DELETE"])
@login_required
@role_required("SUPER_ADMIN")
def admin_backup_delete(filename):
    import os

    backup_dir = "backups"
    path = os.path.join(backup_dir, filename)

    if not os.path.exists(path):
        return jsonify({"success": False, "message": "File not found"})

    os.remove(path)

    log_activity("DELETE", "SYSTEM", f"Deleted backup {filename}")
    audit("DELETE_BACKUP", "SYSTEM", f"Deleted backup {filename}")

    return jsonify({"success": True})


@app.route("/admin/backups/download/<path:filename>")
@login_required
@role_required("SUPER_ADMIN")
def admin_backup_download(filename):
    import os

    backup_dir = "backups"
    path = os.path.join(backup_dir, filename)

    if not os.path.exists(path):
        return render_template(
            "error.html",
            error_code="404",
            error_title="Backup Not Found",
            error_message="Backup file does not exist."
        ), 404

    return send_file(path, as_attachment=True)

@app.route("/workers/import", methods=["GET", "POST"])
@login_required
@role_required("SUPER_ADMIN", "ADMIN", "HR_MANAGER")
def workers_import():
    """Bulk import workers from Excel/CSV"""
    if request.method == "GET":
        return render_template("workers_import.html")
    
    # Check if file was uploaded
    if 'file' not in request.files:
        return jsonify({"success": False, "message": "No file uploaded"})
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({"success": False, "message": "No file selected"})
    
    # Validate file type
    allowed_extensions = {'xlsx', 'xls', 'csv'}
    if not ('.' in file.filename and file.filename.rsplit('.', 1)[1].lower() in allowed_extensions):
        return jsonify({"success": False, "message": "Invalid file type. Use Excel or CSV."})
    
    try:
        if file.filename.endswith('.csv'):
            import csv
            import io
            
            stream = io.StringIO(file.stream.read().decode("UTF8"), newline=None)
            csv_input = csv.DictReader(stream)
            rows = list(csv_input)
            
        else:  # Excel file
            from openpyxl import load_workbook
            
            wb = load_workbook(file, read_only=True)
            ws = wb.active
            
            # Get headers
            headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
            rows = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                rows.append(dict(zip(headers, row)))
        
        conn = db_conn()
        cur = conn.cursor()
        success_count = 0
        error_count = 0
        errors = []
        
        for i, row in enumerate(rows, start=2):  # Start from row 2 for Excel
            try:
                # Validate required fields
                required_fields = ['name', 'passport_no', 'entry_date', 'department']
                for field in required_fields:
                    if field not in row or not row[field]:
                        raise ValueError(f"Missing required field: {field}")
                
                # Check for duplicate passport
                cur.execute("SELECT worker_id FROM workers WHERE passport_no=?", (row['passport_no'],))
                if cur.fetchone():
                    raise ValueError(f"Duplicate passport: {row['passport_no']}")
                
                # Create worker
                now = datetime.now().isoformat(timespec="seconds")
                cur.execute("""
                    INSERT INTO workers (name, passport_no, nationality, department, 
                                       position, salary_grade, status, created_at, created_by)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    row['name'],
                    row['passport_no'],
                    row.get('nationality', ''),
                    row['department'],
                    row.get('position', ''),
                    row.get('salary_grade', ''),
                    row.get('status', 'ACTIVE'),
                    now,
                    session["user_id"]
                ))
                
                worker_id = cur.lastrowid
                
                # Create service period
                cur.execute("""
                    INSERT INTO service_periods 
                    (worker_id, entry_date, permit_duration, entry_reason, created_at, created_by)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (
                    worker_id,
                    row['entry_date'],
                    row.get('permit_duration', '2 Years'),
                    row.get('entry_reason', 'New Hire'),
                    now,
                    session["user_id"]
                ))
                
                success_count += 1
                
            except Exception as e:
                error_count += 1
                errors.append(f"Row {i}: {str(e)}")
        
        conn.commit()
        conn.close()
        
        log_activity("IMPORT", "WORKERS", f"Imported {success_count} workers, {error_count} errors")
        audit("BULK_IMPORT", "WORKERS", f"Success: {success_count}, Errors: {error_count}")
        
        return jsonify({
            "success": True,
            "message": f"Import completed: {success_count} successful, {error_count} errors",
            "success_count": success_count,
            "error_count": error_count,
            "errors": errors[:10]  # Return first 10 errors only
        })
        
    except Exception as e:
        return jsonify({"success": False, "message": f"Import failed: {str(e)}"})

def send_email_notification(subject, recipient, template_name, context):
    """Send email notification"""
    # Check if email is enabled in settings
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("SELECT setting_value FROM system_settings WHERE setting_key='email_enabled'")
    email_enabled = cur.fetchone()
    
    if not email_enabled or email_enabled[0] != '1':
        conn.close()
        return False
    
    # Get email configuration
    cur.execute("SELECT setting_key, setting_value FROM system_settings WHERE setting_key LIKE 'email_%'")
    email_config = {row[0]: row[1] for row in cur.fetchall()}
    conn.close()
    
    if not all(k in email_config for k in ['email_smtp_server', 'email_smtp_port', 
                                           'email_username', 'email_password', 'email_from']):
        return False
    
    try:
        # Create message
        msg = MIMEMultipart('alternative')
        msg['Subject'] = f"[AirTicket System] {subject}"
        msg['From'] = email_config['email_from']
        msg['To'] = recipient
        
        # Create HTML content
        html = f"""
        <html>
        <body style="font-family: Arial, sans-serif; line-height: 1.6;">
            <div style="max-width: 600px; margin: 0 auto; padding: 20px; border: 1px solid #ddd; border-radius: 10px;">
                <div style="background: linear-gradient(135deg, #3498db, #2c3e50); color: white; padding: 20px; border-radius: 10px 10px 0 0; text-align: center;">
                    <h1>AirTicket Tracking System</h1>
                </div>
                <div style="padding: 20px;">
                    {context.get('content', '')}
                </div>
                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid #eee; color: #7f8c8d; font-size: 12px;">
                    <p>This is an automated message from AirTicket System.</p>
                    <p>© {datetime.now().year} AirTicket System. All rights reserved.</p>
                </div>
            </div>
        </body>
        </html>
        """
        
        msg.attach(MIMEText(html, 'html'))
        
        # Send email
        with smtplib.SMTP(email_config['email_smtp_server'], int(email_config['email_smtp_port'])) as server:
            server.starttls()
            server.login(email_config['email_username'], email_config['email_password'])
            server.send_message(msg)
        
        # Log email sent
        log_activity("EMAIL", "NOTIFICATION", f"Sent email to {recipient}: {subject}")
        return True
        
    except Exception as e:
        log_activity("ERROR", "EMAIL", f"Failed to send email: {str(e)}")
        return False

@app.route("/notifications/ticket-reminder")
@login_required
@role_required("SUPER_ADMIN", "ADMIN", "HR_MANAGER")
def send_ticket_reminders():
    """Send email notifications for upcoming ticket eligibility"""
    conn = db_conn()
    cur = conn.cursor()
    
    # Find workers approaching ticket eligibility (within 30 days)
    cur.execute("""
        SELECT w.name, w.passport_no, p.entry_date, u.email, u.full_name
        FROM workers w
        JOIN service_periods p ON p.worker_id = w.worker_id
        JOIN users u ON w.assigned_to = u.user_id
        WHERE p.exit_date IS NULL 
        AND u.email IS NOT NULL
        AND u.email != ''
        AND date(p.entry_date, '+3 years') BETWEEN date('now') AND date('now', '+30 days')
    """)
    
    upcoming = cur.fetchall()
    
    sent_count = 0
    for worker in upcoming:
        entry_date = parse_date(worker["entry_date"])
        eligibility_date = date(entry_date.year + 3, entry_date.month, entry_date.day)
        days_remaining = (eligibility_date - date.today()).days
        
        context = {
            "content": f"""
                <h2>Upcoming Ticket Eligibility</h2>
                <p>Dear {worker['full_name']},</p>
                <p>Worker <strong>{worker['name']}</strong> (Passport: {worker['passport_no']}) 
                will be eligible for a one-way free ticket in <strong>{days_remaining} days</strong>.</p>
                <p>Eligibility Date: {eligibility_date.strftime('%d %B %Y')}</p>
                <p>Please prepare the necessary documentation for ticket processing.</p>
            """
        }
        
        if send_email_notification(
            f"Ticket Eligibility Reminder: {worker['name']}",
            worker["email"],
            "ticket_reminder",
            context
        ):
            sent_count += 1
    
    conn.close()
    return jsonify({"success": True, "message": f"Sent {sent_count} reminders"})

@app.route("/api/dashboard/widgets")
@login_required
def dashboard_widgets():
    """API endpoint for dashboard widgets data"""
    user_id = session["user_id"]
    user_role = session["role"]
    
    conn = db_conn()
    cur = conn.cursor()
    
    widgets = {}
    
    # Widget 1: Ticket Status Summary
    if user_role in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER"]:
        cur.execute("""
            SELECT 
                COUNT(CASE WHEN years_between(p.entry_date, date('now')) < 3 THEN 1 END) as no_ticket,
                COUNT(CASE WHEN years_between(p.entry_date, date('now')) BETWEEN 3 AND 4 THEN 1 END) as one_way,
                COUNT(CASE WHEN years_between(p.entry_date, date('now')) >= 5 THEN 1 END) as two_way
            FROM workers w
            JOIN service_periods p ON p.worker_id = w.worker_id
            WHERE p.exit_date IS NULL
        """)
    else:
        cur.execute("""
            SELECT 
                COUNT(CASE WHEN years_between(p.entry_date, date('now')) < 3 THEN 1 END) as no_ticket,
                COUNT(CASE WHEN years_between(p.entry_date, date('now')) BETWEEN 3 AND 4 THEN 1 END) as one_way,
                COUNT(CASE WHEN years_between(p.entry_date, date('now')) >= 5 THEN 1 END) as two_way
            FROM workers w
            JOIN service_periods p ON p.worker_id = w.worker_id
            WHERE p.exit_date IS NULL 
            AND (w.created_by=? OR w.assigned_to=?)
        """, (user_id, user_id))
    
    ticket_stats = cur.fetchone()
    widgets["ticket_summary"] = {
        "no_ticket": ticket_stats["no_ticket"],
        "one_way": ticket_stats["one_way"],
        "two_way": ticket_stats["two_way"]
    }
    
    # Widget 2: Department Distribution
    cur.execute("""
        SELECT department, COUNT(*) as count
        FROM workers 
        WHERE status='ACTIVE'
        GROUP BY department
        ORDER BY count DESC
        LIMIT 10
    """)
    
    dept_data = cur.fetchall()
    widgets["department_distribution"] = [
        {"department": row["department"] or "Unassigned", "count": row["count"]}
        for row in dept_data
    ]
    
    # Widget 3: Recent Activities
    cur.execute("""
        SELECT action, target, created_at
        FROM audit_logs
        ORDER BY created_at DESC
        LIMIT 10
    """)
    
    activities = cur.fetchall()
    widgets["recent_activities"] = [
        {
            "action": row["action"],
            "target": row["target"][:50] + "..." if len(row["target"]) > 50 else row["target"],
            "time": row["created_at"]
        }
        for row in activities
    ]
    
    # Widget 4: Upcoming Eligibility
    cur.execute("""
        SELECT w.name, w.passport_no, p.entry_date,
               julianday(date(p.entry_date, '+3 years')) - julianday('now') as days_left
        FROM workers w
        JOIN service_periods p ON p.worker_id = w.worker_id
        WHERE p.exit_date IS NULL
        AND julianday(date(p.entry_date, '+3 years')) - julianday('now') BETWEEN 0 AND 90
        ORDER BY days_left ASC
        LIMIT 5
    """)
    
    upcoming = cur.fetchall()
    widgets["upcoming_eligibility"] = [
        {
            "name": row["name"],
            "passport": row["passport_no"],
            "days_left": int(row["days_left"]),
            "eligibility_date": (parse_date(row["entry_date"]) + timedelta(days=365*3)).strftime("%Y-%m-%d")
        }
        for row in upcoming
    ]
    
    conn.close()
    
    return jsonify(widgets)

@app.route("/api/search/advanced", methods=["POST"])
@login_required
def advanced_search():
    """Advanced search with multiple criteria"""
    data = request.get_json()
    
    search_criteria = data.get("criteria", {})
    page = data.get("page", 1)
    per_page = data.get("per_page", 50)
    offset = (page - 1) * per_page
    
    conn = db_conn()
    cur = conn.cursor()
    
    # Build query dynamically based on criteria
    conditions = []
    params = []
    
    # Worker criteria
    if search_criteria.get("name"):
        conditions.append("w.name LIKE ?")
        params.append(f"%{search_criteria['name']}%")
    
    if search_criteria.get("passport"):
        conditions.append("w.passport_no LIKE ?")
        params.append(f"%{search_criteria['passport']}%")
    
    if search_criteria.get("department"):
        conditions.append("w.department = ?")
        params.append(search_criteria["department"])
    
    if search_criteria.get("status"):
        conditions.append("w.status = ?")
        params.append(search_criteria["status"])
    
    # Service period criteria
    if search_criteria.get("entry_date_from"):
        conditions.append("p.entry_date >= ?")
        params.append(search_criteria["entry_date_from"])
    
    if search_criteria.get("entry_date_to"):
        conditions.append("p.entry_date <= ?")
        params.append(search_criteria["entry_date_to"])
    
    if search_criteria.get("entry_reason"):
        conditions.append("p.entry_reason = ?")
        params.append(search_criteria["entry_reason"])
    
    # Ticket eligibility criteria
    if search_criteria.get("ticket_status"):
        years_condition = {
            "no_ticket": "years_between(p.entry_date, date('now')) < 3",
            "one_way": "years_between(p.entry_date, date('now')) BETWEEN 3 AND 4",
            "two_way": "years_between(p.entry_date, date('now')) >= 5"
        }
        if search_criteria["ticket_status"] in years_condition:
            conditions.append(years_condition[search_criteria["ticket_status"]])
    
    # Permission-based conditions
    user_role = session["role"]
    user_id = session["user_id"]
    
    if user_role not in ["SUPER_ADMIN", "ADMIN", "HR_MANAGER"]:
        conditions.append("(w.created_by=? OR w.assigned_to=?)")
        params.extend([user_id, user_id])
    
    # Build final query
    where_clause = " AND ".join(conditions) if conditions else "1=1"
    
    # Count total results
    count_query = f"""
        SELECT COUNT(*) as total
        FROM workers w
        JOIN service_periods p ON p.worker_id = w.worker_id AND p.exit_date IS NULL
        WHERE {where_clause}
    """
    
    cur.execute(count_query, params)
    total_count = cur.fetchone()["total"]
    
    # Get paginated results
    results_query = f"""
        SELECT w.*, p.entry_date, 
               years_between(p.entry_date, date('now')) as service_years,
               CASE 
                   WHEN years_between(p.entry_date, date('now')) < 3 THEN 'No Ticket'
                   WHEN years_between(p.entry_date, date('now')) BETWEEN 3 AND 4 THEN 'One-way'
                   ELSE 'Two-way'
               END as ticket_status
        FROM workers w
        JOIN service_periods p ON p.worker_id = w.worker_id AND p.exit_date IS NULL
        WHERE {where_clause}
        ORDER BY w.created_at DESC
        LIMIT ? OFFSET ?
    """
    
    params.extend([per_page, offset])
    cur.execute(results_query, params)
    results = cur.fetchall()
    
    conn.close()
    
    # Format results
    formatted_results = []
    for row in results:
        formatted_results.append({
            "worker_id": row["worker_id"],
            "name": row["name"],
            "passport_no": row["passport_no"],
            "department": row["department"],
            "status": row["status"],
            "entry_date": row["entry_date"],
            "service_years": row["service_years"],
            "ticket_status": row["ticket_status"],
            "position": row["position"]
        })
    
    return jsonify({
        "success": True,
        "results": formatted_results,
        "pagination": {
            "page": page,
            "per_page": per_page,
            "total": total_count,
            "total_pages": (total_count + per_page - 1) // per_page
        }
    })



@app.route("/system/settings", methods=["GET", "POST"])
@login_required
@role_required("SUPER_ADMIN")
def system_settings():
    """Manage system settings"""
    conn = db_conn()
    cur = conn.cursor()
    
    if request.method == "POST":
        settings = request.get_json()
        
        for key, value in settings.items():
            now = datetime.now().isoformat(timespec="seconds")
            cur.execute("""
                INSERT OR REPLACE INTO system_settings (setting_key, setting_value, updated_at)
                VALUES (?, ?, ?)
            """, (key, str(value), now))
        
        conn.commit()
        conn.close()
        
        log_activity("UPDATE", "SETTINGS", "Updated system settings")
        audit("UPDATE_SETTINGS", "SYSTEM", "Modified system configuration")
        
        return jsonify({"success": True, "message": "Settings updated successfully"})
    
    # GET: Return all settings
    cur.execute("SELECT setting_key, setting_value FROM system_settings")
    settings = {row[0]: row[1] for row in cur.fetchall()}
    
    # Default settings if not exist
    default_settings = {
        "email_enabled": "0",
        "email_smtp_server": "",
        "email_smtp_port": "587",
        "email_username": "",
        "email_password": "",
        "email_from": "",
        "backup_auto": "0",
        "backup_retention_days": "30",
        "session_timeout": "30",
        "items_per_page": "50",
        "report_auto_generate": "0",
        "notification_enabled": "1"
    }
    
    # Merge with existing settings
    for key, value in default_settings.items():
        if key not in settings:
            settings[key] = value
    
    conn.close()
    
    return render_template("system_settings.html", settings=settings)

@app.route("/system/settings/test-email", methods=["POST"])
@login_required
@role_required("SUPER_ADMIN")
def test_email_settings():
    """Test email configuration"""
    recipient = request.json.get("recipient", session.get("email"))
    
    if not recipient:
        return jsonify({"success": False, "message": "No recipient email provided"})
    
    context = {
        "content": """
            <h2>Email Test Successful</h2>
            <p>This is a test email from AirTicket Tracking System.</p>
            <p>If you're receiving this email, your SMTP configuration is working correctly.</p>
            <p>Timestamp: """ + datetime.now().strftime("%Y-%m-%d %H:%M:%S") + """</p>
        """
    }
    
    success = send_email_notification(
        "Email Configuration Test",
        recipient,
        "test_email",
        context
    )
    
    if success:
        return jsonify({"success": True, "message": "Test email sent successfully"})
    else:
        return jsonify({"success": False, "message": "Failed to send test email. Check configuration."})

# ---------- RUN APPLICATION ----------
if __name__ == "__main__":
    init_db()
    migrate_db()   # ✅ TAMBAH BARIS INI SAHAJA

    print("=" * 70)
    print("🚀 AIRTICKET TRACKING SYSTEM - ENTERPRISE VERSION")
    print("=" * 70)
    print(f"📁 Database: {DB}")
    print(f"👤 Default Admin: {ADMIN_USERNAME} / {ADMIN_PASSWORD}")
    print("👥 Available User Roles:")
    for role, info in USER_ROLES.items():
        print(f"   • {role}: {info['description']}")
    print("🔐 Role-Based Permissions: Enabled")
    print("📊 Activity Logging: Enabled")
    print("🌐 Access: http://localhost:5000")
    print("=" * 70)

    app.run(host="0.0.0.0", port=5000, debug=False)

