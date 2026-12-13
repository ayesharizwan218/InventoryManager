import os
import sys
import csv
import shutil
import hashlib
import sqlite3
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


def get_app_data_dir():
    """Store database outside the extracted application folder so updates/re-extractions never overwrite data."""
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    else:
        base = os.path.expanduser("~")
    data_dir = os.path.join(base, "BusinessRecordManagerData")
    os.makedirs(data_dir, exist_ok=True)
    return data_dir


DB_PATH = os.path.join(get_app_data_dir(), "business_records.db")
BACKUP_DEFAULT_DIR = os.path.join(get_app_data_dir(), "backups")
os.makedirs(BACKUP_DEFAULT_DIR, exist_ok=True)


def hash_password(password: str, salt: str = None) -> str:
    """Secure salted PBKDF2-HMAC-SHA256 password hashing."""
    if salt is None:
        salt = os.urandom(16).hex()
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 100_000)
    return f"{salt}${dk.hex()}"


def verify_password(password: str, stored_hash: str) -> bool:
    """Verify password against stored salted hash."""
    try:
        salt, _ = stored_hash.split("$", 1)
        return hash_password(password, salt) == stored_hash
    except Exception:
        return False


class DatabaseManager:
    """Handles SQLite persistence, WAL mode for multi-instance visibility, RBAC users, inventory CRUD, and audit logs."""

    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path
        self.init_db()

    def get_connection(self):
        conn = sqlite3.connect(self.db_path, timeout=10.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=NORMAL;")
        conn.execute("PRAGMA foreign_keys=ON;")
        return conn

    def init_db(self):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT UNIQUE NOT NULL,
                    password_hash TEXT NOT NULL,
                    role TEXT NOT NULL CHECK(role IN ('Admin', 'Editor', 'Viewer')),
                    created_at TEXT NOT NULL
                )
            """)

            cur.execute("""
                CREATE TABLE IF NOT EXISTS inventory (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    item_name TEXT NOT NULL,
                    category TEXT NOT NULL,
                    quantity INTEGER NOT NULL DEFAULT 0,
                    unit_price REAL NOT NULL DEFAULT 0.0,
                    total_value REAL NOT NULL DEFAULT 0.0,
                    notes TEXT DEFAULT '',
                    last_updated TEXT NOT NULL
                )
            """)

            cur.execute("""
                CREATE TABLE IF NOT EXISTS activity_log (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    timestamp TEXT NOT NULL,
                    username TEXT NOT NULL,
                    role TEXT NOT NULL,
                    action TEXT NOT NULL,
                    details TEXT NOT NULL
                )
            """)

            cur.execute("SELECT COUNT(*) FROM users")
            if cur.fetchone()[0] == 0:
                now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                default_users = [
                    ("admin", hash_password("admin123"), "Admin", now),
                    ("editor", hash_password("editor123"), "Editor", now),
                    ("viewer", hash_password("viewer123"), "Viewer", now),
                ]
                cur.executemany(
                    "INSERT INTO users (username, password_hash, role, created_at) VALUES (?, ?, ?, ?)",
                    default_users,
                )

            conn.commit()
        finally:
            conn.close()

    def get_data_version(self) -> int:
        """Returns SQLite data_version to detect changes made by another running instance on the same PC."""
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("PRAGMA data_version;")
            row = cur.fetchone()
            return row[0] if row else 0
        finally:
            conn.close()

    def authenticate(self, username: str, password: str):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT id, username, password_hash, role FROM users WHERE LOWER(username) = LOWER(?)", (username.strip(),))
            row = cur.fetchone()
            if row and verify_password(password, row["password_hash"]):
                return {"id": row["id"], "username": row["username"], "role": row["role"]}
            return None
        finally:
            conn.close()

    def log_activity(self, username: str, role: str, action: str, details: str):
        conn = self.get_connection()
        try:
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            conn.execute(
                "INSERT INTO activity_log (timestamp, username, role, action, details) VALUES (?, ?, ?, ?, ?)",
                (now, username, role, action, details),
            )
            conn.commit()
        finally:
            conn.close()

    def get_logs(self, limit=200):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT id, timestamp, username, role, action, details FROM activity_log ORDER BY id DESC LIMIT ?", (limit,))
            return [dict(r) for r in cur.fetchall()]
        finally:
            conn.close()

    # --- INVENTORY CRUD ---
    def add_record(self, item_name: str, category: str, quantity: int, unit_price: float, notes: str, user: dict) -> int:
        if user["role"] not in ("Admin", "Editor"):
            raise PermissionError("Access Denied: Your role does not allow adding records.")
        total_value = round(quantity * unit_price, 2)
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO inventory (item_name, category, quantity, unit_price, total_value, notes, last_updated)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (item_name.strip(), category.strip(), int(quantity), float(unit_price), total_value, notes.strip(), now),
            )
            record_id = cur.lastrowid
            conn.commit()
        finally:
            conn.close()
        self.log_activity(user["username"], user["role"], "CREATE", f"Added ID #{record_id}: {item_name} (Qty: {quantity}, Unit: {unit_price:.2f})")
        return record_id

    def get_records(self, search_query: str = "", category_filter: str = "All"):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            sql = "SELECT id, item_name, category, quantity, unit_price, total_value, notes, last_updated FROM inventory WHERE 1=1"
            params = []
            if search_query and search_query.strip():
                q = f"%{search_query.strip()}%"
                sql += " AND (LOWER(item_name) LIKE LOWER(?) OR LOWER(category) LIKE LOWER(?) OR LOWER(notes) LIKE LOWER(?) OR CAST(id AS TEXT) LIKE ?)"
                params.extend([q, q, q, q])
            if category_filter and category_filter != "All":
                sql += " AND LOWER(category) = LOWER(?)"
                params.append(category_filter.strip())
            sql += " ORDER BY id DESC"
            cur.execute(sql, params)
            return [dict(r) for r in cur.fetchall()]
        finally:
            conn.close()

    def get_categories(self):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT DISTINCT category FROM inventory WHERE TRIM(category) != '' ORDER BY category ASC")
            return [r[0] for r in cur.fetchall()]
        finally:
            conn.close()

    def update_record(self, record_id: int, item_name: str, category: str, quantity: int, unit_price: float, notes: str, user: dict):
        if user["role"] not in ("Admin", "Editor"):
            raise PermissionError("Access Denied: Your role does not allow updating records.")
        total_value = round(quantity * unit_price, 2)
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute(
                """
                UPDATE inventory
                SET item_name = ?, category = ?, quantity = ?, unit_price = ?, total_value = ?, notes = ?, last_updated = ?
                WHERE id = ?
                """,
                (item_name.strip(), category.strip(), int(quantity), float(unit_price), total_value, notes.strip(), now, int(record_id)),
            )
            if cur.rowcount == 0:
                raise ValueError(f"Record ID #{record_id} not found.")
            conn.commit()
        finally:
            conn.close()
        self.log_activity(user["username"], user["role"], "UPDATE", f"Updated ID #{record_id}: {item_name} (Qty: {quantity}, Unit: {unit_price:.2f})")

    def delete_record(self, record_id: int, user: dict):
        if user["role"] not in ("Admin", "Editor"):
            raise PermissionError("Access Denied: Your role does not allow deleting records.")
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT item_name FROM inventory WHERE id = ?", (int(record_id),))
            row = cur.fetchone()
            if not row:
                raise ValueError(f"Record ID #{record_id} not found.")
            item_name = row["item_name"]
            cur.execute("DELETE FROM inventory WHERE id = ?", (int(record_id),))
            conn.commit()
        finally:
            conn.close()
        self.log_activity(user["username"], user["role"], "DELETE", f"Deleted ID #{record_id}: {item_name}")

    def get_dashboard_stats(self):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) as total_records, COALESCE(SUM(quantity), 0) as total_qty, COALESCE(SUM(total_value), 0.0) as total_val FROM inventory")
            row = cur.fetchone()
            return {
                "total_records": int(row["total_records"]),
                "total_quantity": int(row["total_qty"]),
                "total_value": float(row["total_val"]),
            }
        finally:
            conn.close()

    # --- USER MANAGEMENT (ADMIN ONLY) ---
    def get_all_users(self):
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT id, username, role, created_at FROM users ORDER BY id ASC")
            return [dict(r) for r in cur.fetchall()]
        finally:
            conn.close()

    def create_user(self, username: str, password: str, role: str, admin_user: dict):
        if admin_user["role"] != "Admin":
            raise PermissionError("Only Administrators can create new users.")
        username = username.strip()
        if len(username) < 3:
            raise ValueError("Username must be at least 3 characters.")
        if len(password) < 4:
            raise ValueError("Password must be at least 4 characters.")
        if role not in ("Admin", "Editor", "Viewer"):
            raise ValueError("Invalid role selected.")
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO users (username, password_hash, role, created_at) VALUES (?, ?, ?, ?)",
                (username, hash_password(password), role, now),
            )
            conn.commit()
        except sqlite3.IntegrityError:
            raise ValueError(f"Username '{username}' already exists.")
        finally:
            conn.close()
        self.log_activity(admin_user["username"], admin_user["role"], "USER_CREATE", f"Created user '{username}' with role '{role}'")

    def delete_user(self, target_user_id: int, admin_user: dict):
        if admin_user["role"] != "Admin":
            raise PermissionError("Only Administrators can delete users.")
        if int(target_user_id) == int(admin_user["id"]):
            raise ValueError("You cannot delete your own active administrator account.")
        conn = self.get_connection()
        try:
            cur = conn.cursor()
            cur.execute("SELECT username, role FROM users WHERE id = ?", (int(target_user_id),))
            row = cur.fetchone()
            if not row:
                raise ValueError("User not found.")
            if row["role"] == "Admin":
                cur.execute("SELECT COUNT(*) FROM users WHERE role = 'Admin'")
                if cur.fetchone()[0] <= 1:
                    raise ValueError("Cannot delete the last remaining Administrator.")
            target_name = row["username"]
            cur.execute("DELETE FROM users WHERE id = ?", (int(target_user_id),))
            conn.commit()
        finally:
            conn.close()
        self.log_activity(admin_user["username"], admin_user["role"], "USER_DELETE", f"Deleted user '{target_name}'")

    def backup_database(self, destination_path: str):
        """Creates a consistent SQLite backup using sqlite3 backup API."""
        src = self.get_connection()
        dst = sqlite3.connect(destination_path)
        try:
            with dst:
                src.backup(dst)
        finally:
            dst.close()
            src.close()


COLORS = {
    "navy_dark": "#0F1E36",
    "navy_mid": "#1B365D",
    "navy_accent": "#2563EB",
    "bg_main": "#F4F6F9",
    "bg_card": "#FFFFFF",
    "border": "#D1D9E6",
    "text_dark": "#1E293B",
    "text_muted": "#64748B",
    "success": "#15803D",
    "warning": "#B45309",
    "danger": "#B91C1C",
    "row_alt": "#F8FAFC",
}


class LoginWindow(tk.Tk):
    """Enterprise login screen with role-aware authentication."""

    def __init__(self, db: DatabaseManager):
        super().__init__()
        self.db = db
        self.authenticated_user = None
        self.title("Business Record Manager — Sign In")
        self.configure(bg=COLORS["bg_main"])
        self.resizable(False, False)

        width, height = 460, 500
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self.geometry(f"{width}x{height}+{(sw - width)//2}+{(sh - height)//2}")

        self._build_ui()

    def _build_ui(self):
        header = tk.Frame(self, bg=COLORS["navy_dark"], height=110)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(
            header,
            text="BUSINESS RECORD MANAGER",
            font=("Segoe UI", 15, "bold"),
            fg="#FFFFFF",
            bg=COLORS["navy_dark"],
        ).pack(pady=(26, 4))

        tk.Label(
            header,
            text="Enterprise Inventory & Operations Control System",
            font=("Segoe UI", 9),
            fg="#CBD5E1",
            bg=COLORS["navy_dark"],
        ).pack()

        card = tk.Frame(self, bg=COLORS["bg_card"], bd=1, relief="solid", highlightbackground=COLORS["border"])
        card.pack(padx=32, pady=24, fill="both", expand=True)

        tk.Label(
            card,
            text="Authorized Sign In",
            font=("Segoe UI", 13, "bold"),
            fg=COLORS["text_dark"],
            bg=COLORS["bg_card"],
        ).pack(anchor="w", padx=24, pady=(20, 14))

        tk.Label(card, text="Username", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w", padx=24)
        self.username_var = tk.StringVar()
        self.username_entry = tk.Entry(
            card,
            textvariable=self.username_var,
            font=("Segoe UI", 11),
            bg="#FFFFFF",
            fg=COLORS["text_dark"],
            relief="solid",
            bd=1,
        )
        self.username_entry.pack(fill="x", padx=24, pady=(4, 14), ipady=6)

        tk.Label(card, text="Password", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w", padx=24)
        self.password_var = tk.StringVar()
        self.password_entry = tk.Entry(
            card,
            textvariable=self.password_var,
            font=("Segoe UI", 11),
            show="•",
            bg="#FFFFFF",
            fg=COLORS["text_dark"],
            relief="solid",
            bd=1,
        )
        self.password_entry.pack(fill="x", padx=24, pady=(4, 18), ipady=6)

        login_btn = tk.Button(
            card,
            text="SIGN IN",
            font=("Segoe UI", 10, "bold"),
            bg=COLORS["navy_mid"],
            fg="#FFFFFF",
            activebackground=COLORS["navy_dark"],
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            command=self._handle_login,
        )
        login_btn.pack(fill="x", padx=24, ipady=8)

        info_frame = tk.Frame(card, bg="#F1F5F9", bd=1, relief="flat")
        info_frame.pack(fill="x", padx=24, pady=(18, 16))
        tk.Label(
            info_frame,
            text="Default Accounts:  admin / admin123  |  editor / editor123  |  viewer / viewer123",
            font=("Segoe UI", 8),
            fg=COLORS["text_muted"],
            bg="#F1F5F9",
        ).pack(pady=6)

        self.username_entry.focus_set()
        self.bind("<Return>", lambda e: self._handle_login())

    def _handle_login(self):
        username = self.username_var.get().strip()
        password = self.password_var.get()
        if not username or not password:
            messagebox.showwarning("Validation Required", "Please enter both username and password.", parent=self)
            return

        user = self.db.authenticate(username, password)
        if user:
            self.authenticated_user = user
            self.db.log_activity(user["username"], user["role"], "LOGIN", "User signed into the application.")
            self.destroy()
        else:
            messagebox.showerror("Authentication Failed", "Invalid username or password. Please try again.", parent=self)
            self.password_var.set("")
            self.password_entry.focus_set()


class BusinessRecordManagerApp(tk.Tk):
    """Main maximized business desktop interface with real-time CRUD, RBAC, exports, backups, and audit logs."""

    def __init__(self, db: DatabaseManager, current_user: dict):
        super().__init__()
        self.db = db
        self.current_user = current_user
        self.is_fullscreen = False
        self.selected_record_id = None
        self.last_data_version = self.db.get_data_version()
        self.switch_account_requested = False

        self.title(f"Business Record Manager — {self.current_user['username']} ({self.current_user['role']})")
        self.configure(bg=COLORS["bg_main"])
        self.minsize(1100, 680)

        self._maximize_window()

        self.bind("<F11>", self.toggle_fullscreen)
        self.bind("<Escape>", self.exit_fullscreen)

        self._configure_ttk_styles()
        self._build_layout()
        self.refresh_all_views()

        self.after(2000, self._poll_external_db_changes)

    def _maximize_window(self):
        try:
            self.state("zoomed")
        except tk.TclError:
            sw = self.winfo_screenwidth()
            sh = self.winfo_screenheight()
            self.geometry(f"{sw}x{sh}+0+0")

    def toggle_fullscreen(self, event=None):
        self.is_fullscreen = not self.is_fullscreen
        self.attributes("-fullscreen", self.is_fullscreen)
        self.fs_btn.config(text="Exit Full Screen (Esc)" if self.is_fullscreen else "Full Screen (F11)")

    def exit_fullscreen(self, event=None):
        if self.is_fullscreen:
            self.is_fullscreen = False
            self.attributes("-fullscreen", False)
            self.fs_btn.config(text="Full Screen (F11)")

    def _configure_ttk_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(
            "Business.Treeview",
            background="#FFFFFF",
            foreground=COLORS["text_dark"],
            fieldbackground="#FFFFFF",
            rowheight=30,
            font=("Segoe UI", 10),
            borderwidth=0,
        )
        style.configure(
            "Business.Treeview.Heading",
            background=COLORS["navy_mid"],
            foreground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padding=(8, 6),
        )
        style.map(
            "Business.Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", COLORS["navy_dark"])],
        )

    def _build_layout(self):
        topbar = tk.Frame(self, bg=COLORS["navy_dark"], height=60)
        topbar.pack(fill="x")
        topbar.pack_propagate(False)

        tk.Label(
            topbar,
            text="  BUSINESS RECORD MANAGER",
            font=("Segoe UI", 14, "bold"),
            fg="#FFFFFF",
            bg=COLORS["navy_dark"],
        ).pack(side="left", padx=(14, 24))

        self.nav_buttons = {}
        nav_items = [("inventory", "Inventory & Records"), ("activity", "Activity Log")]
        if self.current_user["role"] == "Admin":
            nav_items.append(("users", "User Management"))

        for key, label in nav_items:
            btn = tk.Button(
                topbar,
                text=label,
                font=("Segoe UI", 10, "bold"),
                bg=COLORS["navy_dark"],
                fg="#E2E8F0",
                activebackground=COLORS["navy_mid"],
                activeforeground="#FFFFFF",
                relief="flat",
                bd=0,
                padx=16,
                pady=8,
                cursor="hand2",
                command=lambda k=key: self.switch_view(k),
            )
            btn.pack(side="left", padx=4)
            self.nav_buttons[key] = btn

        logout_btn = tk.Button(
            topbar,
            text="Switch User / Logout",
            font=("Segoe UI", 9, "bold"),
            bg="#334155",
            fg="#FFFFFF",
            activebackground="#475569",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2",
            command=self._logout,
        )
        logout_btn.pack(side="right", padx=(8, 16))

        self.fs_btn = tk.Button(
            topbar,
            text="Full Screen (F11)",
            font=("Segoe UI", 9),
            bg=COLORS["navy_mid"],
            fg="#FFFFFF",
            activebackground=COLORS["navy_accent"],
            activeforeground="#FFFFFF",
            relief="flat",
            padx=10,
            pady=5,
            cursor="hand2",
            command=self.toggle_fullscreen,
        )
        self.fs_btn.pack(side="right", padx=6)

        role_badge_color = {
            "Admin": "#1D4ED8",
            "Editor": "#15803D",
            "Viewer": "#B45309",
        }.get(self.current_user["role"], "#334155")

        user_info = tk.Label(
            topbar,
            text=f"  {self.current_user['username']}  |  Role: {self.current_user['role']}  ",
            font=("Segoe UI", 9, "bold"),
            bg=role_badge_color,
            fg="#FFFFFF",
            pady=4,
        )
        user_info.pack(side="right", padx=12)

        self.main_container = tk.Frame(self, bg=COLORS["bg_main"])
        self.main_container.pack(fill="both", expand=True, padx=18, pady=14)

        self.views = {}
        self.views["inventory"] = self._build_inventory_view(self.main_container)
        self.views["activity"] = self._build_activity_view(self.main_container)
        if self.current_user["role"] == "Admin":
            self.views["users"] = self._build_users_view(self.main_container)

        statusbar = tk.Frame(self, bg="#E2E8F0", height=28)
        statusbar.pack(fill="x", side="bottom")
        statusbar.pack_propagate(False)

        self.status_var = tk.StringVar(value=f"Connected to SQLite Database: {DB_PATH}")
        tk.Label(
            statusbar,
            textvariable=self.status_var,
            font=("Segoe UI", 8),
            fg=COLORS["text_dark"],
            bg="#E2E8F0",
        ).pack(side="left", padx=14)

        self.switch_view("inventory")

    def switch_view(self, view_key: str):
        for k, frame in self.views.items():
            frame.pack_forget()
        for k, btn in self.nav_buttons.items():
            if k == view_key:
                btn.config(bg=COLORS["navy_accent"], fg="#FFFFFF")
            else:
                btn.config(bg=COLORS["navy_dark"], fg="#CBD5E1")

        self.views[view_key].pack(fill="both", expand=True)
        if view_key == "inventory":
            self.refresh_inventory()
        elif view_key == "activity":
            self.refresh_activity_log()
        elif view_key == "users":
            self.refresh_users_table()

    def _build_inventory_view(self, parent):
        container = tk.Frame(parent, bg=COLORS["bg_main"])

        kpi_row = tk.Frame(container, bg=COLORS["bg_main"])
        kpi_row.pack(fill="x", pady=(0, 14))

        self.kpi_records_var = tk.StringVar(value="0")
        self.kpi_qty_var = tk.StringVar(value="0")
        self.kpi_val_var = tk.StringVar(value="$0.00")

        self._create_kpi_card(kpi_row, "TOTAL INVENTORY RECORDS", self.kpi_records_var, COLORS["navy_mid"]).pack(side="left", fill="x", expand=True, padx=(0, 10))
        self._create_kpi_card(kpi_row, "TOTAL UNITS IN STOCK", self.kpi_qty_var, "#0F766E").pack(side="left", fill="x", expand=True, padx=10)
        self._create_kpi_card(kpi_row, "TOTAL INVENTORY VALUE", self.kpi_val_var, "#1D4ED8").pack(side="left", fill="x", expand=True, padx=(10, 0))

        body = tk.Frame(container, bg=COLORS["bg_main"])
        body.pack(fill="both", expand=True)

        form_card = tk.Frame(body, bg=COLORS["bg_card"], bd=1, relief="solid", width=360)
        form_card.pack(side="left", fill="y", padx=(0, 14))
        form_card.pack_propagate(False)

        form_header = tk.Frame(form_card, bg=COLORS["navy_mid"], height=40)
        form_header.pack(fill="x")
        form_header.pack_propagate(False)
        tk.Label(
            form_header,
            text="  RECORD DETAILS & EDITOR",
            font=("Segoe UI", 10, "bold"),
            fg="#FFFFFF",
            bg=COLORS["navy_mid"],
        ).pack(side="left", padx=10, pady=8)

        form_inner = tk.Frame(form_card, bg=COLORS["bg_card"])
        form_inner.pack(fill="both", expand=True, padx=16, pady=12)

        self.form_id_var = tk.StringVar(value="New Record (Auto ID)")
        tk.Label(form_inner, text="Record Status / ID:", font=("Segoe UI", 9, "bold"), fg=COLORS["text_muted"], bg=COLORS["bg_card"]).pack(anchor="w")
        tk.Label(form_inner, textvariable=self.form_id_var, font=("Segoe UI", 10, "bold"), fg=COLORS["navy_accent"], bg=COLORS["bg_card"]).pack(anchor="w", pady=(0, 8))

        tk.Label(form_inner, text="Item Name *", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w")
        self.item_name_var = tk.StringVar()
        self.item_name_entry = tk.Entry(form_inner, textvariable=self.item_name_var, font=("Segoe UI", 10), relief="solid", bd=1)
        self.item_name_entry.pack(fill="x", pady=(2, 8), ipady=4)

        tk.Label(form_inner, text="Category *", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w")
        self.category_var = tk.StringVar()
        self.category_combo = ttk.Combobox(
            form_inner,
            textvariable=self.category_var,
            font=("Segoe UI", 10),
            values=["Electronics", "Office Supplies", "Furniture", "Hardware", "Packaging", "Raw Materials", "Software", "General"],
        )
        self.category_combo.pack(fill="x", pady=(2, 8), ipady=3)

        num_row = tk.Frame(form_inner, bg=COLORS["bg_card"])
        num_row.pack(fill="x", pady=(0, 8))

        qty_col = tk.Frame(num_row, bg=COLORS["bg_card"])
        qty_col.pack(side="left", fill="x", expand=True, padx=(0, 6))
        tk.Label(qty_col, text="Quantity *", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w")
        self.quantity_var = tk.StringVar(value="1")
        self.quantity_entry = tk.Entry(qty_col, textvariable=self.quantity_var, font=("Segoe UI", 10), relief="solid", bd=1)
        self.quantity_entry.pack(fill="x", pady=(2, 0), ipady=4)

        price_col = tk.Frame(num_row, bg=COLORS["bg_card"])
        price_col.pack(side="left", fill="x", expand=True, padx=(6, 0))
        tk.Label(price_col, text="Unit Price ($) *", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w")
        self.unit_price_var = tk.StringVar(value="0.00")
        self.unit_price_entry = tk.Entry(price_col, textvariable=self.unit_price_var, font=("Segoe UI", 10), relief="solid", bd=1)
        self.unit_price_entry.pack(fill="x", pady=(2, 0), ipady=4)

        total_box = tk.Frame(form_inner, bg="#F1F5F9", bd=1, relief="solid")
        total_box.pack(fill="x", pady=(2, 10))
        tk.Label(total_box, text="Calculated Total Value:", font=("Segoe UI", 9, "bold"), fg=COLORS["text_muted"], bg="#F1F5F9").pack(side="left", padx=10, pady=6)
        self.calc_total_var = tk.StringVar(value="$0.00")
        tk.Label(total_box, textvariable=self.calc_total_var, font=("Segoe UI", 11, "bold"), fg=COLORS["success"], bg="#F1F5F9").pack(side="right", padx=10, pady=6)

        self.quantity_var.trace_add("write", self._recalculate_form_total)
        self.unit_price_var.trace_add("write", self._recalculate_form_total)

        tk.Label(form_inner, text="Notes / Description", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w")
        self.notes_text = tk.Text(form_inner, height=4, font=("Segoe UI", 10), relief="solid", bd=1, wrap="word")
        self.notes_text.pack(fill="x", pady=(2, 12))

        can_edit = self.current_user["role"] in ("Admin", "Editor")

        btn_grid = tk.Frame(form_inner, bg=COLORS["bg_card"])
        btn_grid.pack(fill="x", pady=(2, 0))

        self.add_btn = tk.Button(
            btn_grid,
            text="+ Add New Record",
            font=("Segoe UI", 10, "bold"),
            bg=COLORS["success"] if can_edit else "#94A3B8",
            fg="#FFFFFF",
            relief="flat",
            cursor="hand2" if can_edit else "arrow",
            state="normal" if can_edit else "disabled",
            command=self.handle_add_record,
        )
        self.add_btn.pack(fill="x", ipady=6, pady=(0, 6))

        self.update_btn = tk.Button(
            btn_grid,
            text="Save Changes (Update)",
            font=("Segoe UI", 10, "bold"),
            bg=COLORS["navy_accent"] if can_edit else "#94A3B8",
            fg="#FFFFFF",
            relief="flat",
            cursor="hand2" if can_edit else "arrow",
            state="normal" if can_edit else "disabled",
            command=self.handle_update_record,
        )
        self.update_btn.pack(fill="x", ipady=6, pady=(0, 6))

        row2_btns = tk.Frame(btn_grid, bg=COLORS["bg_card"])
        row2_btns.pack(fill="x")

        self.delete_btn = tk.Button(
            row2_btns,
            text="Delete Selected",
            font=("Segoe UI", 9, "bold"),
            bg=COLORS["danger"] if can_edit else "#94A3B8",
            fg="#FFFFFF",
            relief="flat",
            cursor="hand2" if can_edit else "arrow",
            state="normal" if can_edit else "disabled",
            command=self.handle_delete_record,
        )
        self.delete_btn.pack(side="left", fill="x", expand=True, ipady=5, padx=(0, 4))

        self.clear_btn = tk.Button(
            row2_btns,
            text="Clear Form",
            font=("Segoe UI", 9, "bold"),
            bg="#475569",
            fg="#FFFFFF",
            relief="flat",
            cursor="hand2",
            command=self.clear_form,
        )
        self.clear_btn.pack(side="left", fill="x", expand=True, ipady=5, padx=(4, 0))

        if not can_edit:
            tk.Label(
                form_inner,
                text="Read-Only Mode: Viewer accounts cannot add, edit, or delete records.",
                font=("Segoe UI", 8, "italic"),
                fg=COLORS["warning"],
                bg=COLORS["bg_card"],
                wraplength=310,
            ).pack(anchor="w", pady=(10, 0))

        table_card = tk.Frame(body, bg=COLORS["bg_card"], bd=1, relief="solid")
        table_card.pack(side="left", fill="both", expand=True)

        toolbar = tk.Frame(table_card, bg="#F8FAFC", height=54)
        toolbar.pack(fill="x")
        toolbar.pack_propagate(False)

        tk.Label(toolbar, text="Search:", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg="#F8FAFC").pack(side="left", padx=(14, 6))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *args: self.refresh_inventory())
        search_entry = tk.Entry(toolbar, textvariable=self.search_var, font=("Segoe UI", 10), width=26, relief="solid", bd=1)
        search_entry.pack(side="left", ipady=4, padx=(0, 12))

        tk.Label(toolbar, text="Category:", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg="#F8FAFC").pack(side="left", padx=(0, 6))
        self.filter_cat_var = tk.StringVar(value="All")
        self.filter_cat_combo = ttk.Combobox(toolbar, textvariable=self.filter_cat_var, state="readonly", width=16, font=("Segoe UI", 9))
        self.filter_cat_combo.pack(side="left", ipady=2)
        self.filter_cat_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_inventory())

        tk.Button(
            toolbar,
            text="Reset",
            font=("Segoe UI", 9),
            bg="#E2E8F0",
            fg=COLORS["text_dark"],
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self._reset_filters,
        ).pack(side="left", padx=8)

        tk.Button(
            toolbar,
            text="Backup DB",
            font=("Segoe UI", 9, "bold"),
            bg=COLORS["navy_dark"],
            fg="#FFFFFF",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.handle_backup_db,
        ).pack(side="right", padx=(4, 14))

        tk.Button(
            toolbar,
            text="Export Excel",
            font=("Segoe UI", 9, "bold"),
            bg="#15803D",
            fg="#FFFFFF",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.handle_export_excel,
        ).pack(side="right", padx=4)

        tk.Button(
            toolbar,
            text="Export CSV",
            font=("Segoe UI", 9, "bold"),
            bg=COLORS["navy_mid"],
            fg="#FFFFFF",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.handle_export_csv,
        ).pack(side="right", padx=4)

        tree_frame = tk.Frame(table_card, bg="#FFFFFF")
        tree_frame.pack(fill="both", expand=True)

        columns = ("id", "item_name", "category", "quantity", "unit_price", "total_value", "notes", "last_updated")
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings", style="Business.Treeview", selectmode="browse")

        headings = {
            "id": ("Record ID", 80, "center"),
            "item_name": ("Item Name", 190, "w"),
            "category": ("Category", 130, "w"),
            "quantity": ("Quantity", 90, "e"),
            "unit_price": ("Unit Price", 110, "e"),
            "total_value": ("Total Value", 120, "e"),
            "notes": ("Notes", 200, "w"),
            "last_updated": ("Last Updated", 150, "center"),
        }

        for col, (text, width, anchor) in headings.items():
            self.tree.heading(col, text=text, command=lambda c=col: self._sort_treeview(c, False))
            self.tree.column(col, width=width, anchor=anchor, minwidth=60)

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        self.tree.tag_configure("oddrow", background="#FFFFFF")
        self.tree.tag_configure("evenrow", background=COLORS["row_alt"])
        self.tree.bind("<<TreeviewSelect>>", self._on_row_select)

        return container

    def _create_kpi_card(self, parent, title: str, value_var: tk.StringVar, accent_color: str):
        card = tk.Frame(parent, bg=COLORS["bg_card"], bd=1, relief="solid", height=86)
        card.pack_propagate(False)
        strip = tk.Frame(card, bg=accent_color, width=6)
        strip.pack(side="left", fill="y")
        inner = tk.Frame(card, bg=COLORS["bg_card"])
        inner.pack(side="left", fill="both", expand=True, padx=16, pady=10)
        tk.Label(inner, text=title, font=("Segoe UI", 8, "bold"), fg=COLORS["text_muted"], bg=COLORS["bg_card"]).pack(anchor="w")
        tk.Label(inner, textvariable=value_var, font=("Segoe UI", 18, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w", pady=(4, 0))
        return card

    def _build_activity_view(self, parent):
        container = tk.Frame(parent, bg=COLORS["bg_card"], bd=1, relief="solid")

        header = tk.Frame(container, bg=COLORS["navy_mid"], height=46)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="  SYSTEM AUDIT & USER ACTIVITY LOG", font=("Segoe UI", 11, "bold"), fg="#FFFFFF", bg=COLORS["navy_mid"]).pack(side="left", padx=12)
        tk.Button(
            header,
            text="Refresh Logs",
            font=("Segoe UI", 9, "bold"),
            bg=COLORS["navy_accent"],
            fg="#FFFFFF",
            relief="flat",
            padx=12,
            pady=4,
            cursor="hand2",
            command=self.refresh_activity_log,
        ).pack(side="right", padx=14, pady=8)

        cols = ("id", "timestamp", "username", "role", "action", "details")
        self.log_tree = ttk.Treeview(container, columns=cols, show="headings", style="Business.Treeview")
        log_heads = {
            "id": ("Log ID", 70, "center"),
            "timestamp": ("Date & Time", 160, "center"),
            "username": ("User", 130, "w"),
            "role": ("Role", 100, "center"),
            "action": ("Action", 120, "center"),
            "details": ("Details", 520, "w"),
        }
        for col, (txt, w, anc) in log_heads.items():
            self.log_tree.heading(col, text=txt)
            self.log_tree.column(col, width=w, anchor=anc)

        vsb = ttk.Scrollbar(container, orient="vertical", command=self.log_tree.yview)
        self.log_tree.configure(yscrollcommand=vsb.set)
        self.log_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        return container

    def _build_users_view(self, parent):
        container = tk.Frame(parent, bg=COLORS["bg_main"])

        left = tk.Frame(container, bg=COLORS["bg_card"], bd=1, relief="solid", width=360)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)

        lh = tk.Frame(left, bg=COLORS["navy_mid"], height=44)
        lh.pack(fill="x")
        lh.pack_propagate(False)
        tk.Label(lh, text="  CREATE NEW USER ACCOUNT", font=("Segoe UI", 10, "bold"), fg="#FFFFFF", bg=COLORS["navy_mid"]).pack(side="left", padx=10, pady=10)

        inner = tk.Frame(left, bg=COLORS["bg_card"])
        inner.pack(fill="both", expand=True, padx=18, pady=16)

        tk.Label(inner, text="New Username *", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w")
        self.new_user_var = tk.StringVar()
        tk.Entry(inner, textvariable=self.new_user_var, font=("Segoe UI", 10), relief="solid", bd=1).pack(fill="x", pady=(4, 12), ipady=4)

        tk.Label(inner, text="Password *", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w")
        self.new_pass_var = tk.StringVar()
        tk.Entry(inner, textvariable=self.new_pass_var, show="•", font=("Segoe UI", 10), relief="solid", bd=1).pack(fill="x", pady=(4, 12), ipady=4)

        tk.Label(inner, text="Access Role *", font=("Segoe UI", 9, "bold"), fg=COLORS["text_dark"], bg=COLORS["bg_card"]).pack(anchor="w")
        self.new_role_var = tk.StringVar(value="Editor")
        ttk.Combobox(inner, textvariable=self.new_role_var, values=["Admin", "Editor", "Viewer"], state="readonly", font=("Segoe UI", 10)).pack(fill="x", pady=(4, 18), ipady=3)

        tk.Button(
            inner,
            text="Create User Account",
            font=("Segoe UI", 10, "bold"),
            bg=COLORS["success"],
            fg="#FFFFFF",
            relief="flat",
            cursor="hand2",
            command=self.handle_create_user,
        ).pack(fill="x", ipady=7, pady=(0, 10))

        tk.Button(
            inner,
            text="Delete Selected User",
            font=("Segoe UI", 10, "bold"),
            bg=COLORS["danger"],
            fg="#FFFFFF",
            relief="flat",
            cursor="hand2",
            command=self.handle_delete_user,
        ).pack(fill="x", ipady=7)

        right = tk.Frame(container, bg=COLORS["bg_card"], bd=1, relief="solid")
        right.pack(side="left", fill="both", expand=True)

        rh = tk.Frame(right, bg=COLORS["navy_mid"], height=44)
        rh.pack(fill="x")
        rh.pack_propagate(False)
        tk.Label(rh, text="  REGISTERED SYSTEM USERS & PERMISSIONS", font=("Segoe UI", 10, "bold"), fg="#FFFFFF", bg=COLORS["navy_mid"]).pack(side="left", padx=12, pady=10)

        cols = ("id", "username", "role", "permissions", "created_at")
        self.users_tree = ttk.Treeview(right, columns=cols, show="headings", style="Business.Treeview", selectmode="browse")
        u_heads = {
            "id": ("User ID", 80, "center"),
            "username": ("Username", 180, "w"),
            "role": ("Role", 120, "center"),
            "permissions": ("Assigned Permissions", 320, "w"),
            "created_at": ("Created At", 170, "center"),
        }
        for col, (txt, w, anc) in u_heads.items():
            self.users_tree.heading(col, text=txt)
            self.users_tree.column(col, width=w, anchor=anc)

        vsb = ttk.Scrollbar(right, orient="vertical", command=self.users_tree.yview)
        self.users_tree.configure(yscrollcommand=vsb.set)
        self.users_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        return container

    def _recalculate_form_total(self, *args):
        try:
            qty = int(self.quantity_var.get().strip())
            price = float(self.unit_price_var.get().strip())
            if qty < 0 or price < 0:
                self.calc_total_var.set("Invalid")
            else:
                self.calc_total_var.set(f"${qty * price:,.2f}")
        except ValueError:
            self.calc_total_var.set("$0.00")

    def _validate_record_inputs(self):
        item_name = self.item_name_var.get().strip()
        category = self.category_var.get().strip()
        qty_str = self.quantity_var.get().strip()
        price_str = self.unit_price_var.get().strip()
        notes = self.notes_text.get("1.0", "end").strip()

        if not item_name:
            raise ValueError("Item Name is required.")
        if not category:
            raise ValueError("Category is required.")
        try:
            quantity = int(qty_str)
            if quantity < 0:
                raise ValueError()
        except ValueError:
            raise ValueError("Quantity must be a valid non-negative whole number.")

        try:
            unit_price = float(price_str)
            if unit_price < 0:
                raise ValueError()
        except ValueError:
            raise ValueError("Unit Price must be a valid non-negative number.")

        return item_name, category, quantity, round(unit_price, 2), notes

    def handle_add_record(self):
        try:
            item_name, category, quantity, unit_price, notes = self._validate_record_inputs()
            new_id = self.db.add_record(item_name, category, quantity, unit_price, notes, self.current_user)
            self.clear_form()
            self.refresh_all_views()
            self.status_var.set(f"Record #{new_id} ('{item_name}') permanently saved to database.")
            messagebox.showinfo("Record Added", f"Record #{new_id} ('{item_name}') has been saved successfully.")
        except (ValueError, PermissionError) as e:
            messagebox.showwarning("Input / Permission Error", str(e))
        except Exception as e:
            messagebox.showerror("Database Error", f"Failed to add record:\n{e}")

    def handle_update_record(self):
        if self.selected_record_id is None:
            messagebox.showinfo("Select Record", "Please select an existing record from the table first to update it.")
            return
        try:
            item_name, category, quantity, unit_price, notes = self._validate_record_inputs()
            self.db.update_record(self.selected_record_id, item_name, category, quantity, unit_price, notes, self.current_user)
            updated_id = self.selected_record_id
            self.clear_form()
            self.refresh_all_views()
            self.status_var.set(f"Record #{updated_id} updated and committed.")
            messagebox.showinfo("Record Updated", f"Record #{updated_id} has been updated successfully.")
        except (ValueError, PermissionError) as e:
            messagebox.showwarning("Input / Permission Error", str(e))
        except Exception as e:
            messagebox.showerror("Database Error", f"Failed to update record:\n{e}")

    def handle_delete_record(self):
        if self.selected_record_id is None:
            messagebox.showinfo("Select Record", "Please select a record from the table to delete.")
            return
        rec_id = self.selected_record_id
        rec_name = self.item_name_var.get().strip()
        confirm = messagebox.askyesno(
            "Confirm Permanent Deletion",
            f"Are you sure you want to permanently delete Record #{rec_id} ('{rec_name}')?\nThis action cannot be undone.",
        )
        if not confirm:
            return
        try:
            self.db.delete_record(rec_id, self.current_user)
            self.clear_form()
            self.refresh_all_views()
            self.status_var.set(f"Record #{rec_id} permanently deleted.")
            messagebox.showinfo("Record Deleted", f"Record #{rec_id} has been deleted.")
        except (ValueError, PermissionError) as e:
            messagebox.showwarning("Permission Error", str(e))
        except Exception as e:
            messagebox.showerror("Database Error", f"Failed to delete record:\n{e}")

    def _on_row_select(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        values = self.tree.item(selected[0], "values")
        if not values:
            return
        self.selected_record_id = int(values[0])
        self.form_id_var.set(f"Editing Record ID #{self.selected_record_id}")
        self.item_name_var.set(values[1])
        self.category_var.set(values[2])
        self.quantity_var.set(str(values[3]).replace(",", ""))
        self.unit_price_var.set(str(values[4]).replace("$", "").replace(",", ""))
        self.notes_text.delete("1.0", "end")
        self.notes_text.insert("1.0", values[6])

    def clear_form(self):
        self.selected_record_id = None
        self.form_id_var.set("New Record (Auto ID)")
        self.item_name_var.set("")
        self.category_var.set("")
        self.quantity_var.set("1")
        self.unit_price_var.set("0.00")
        self.notes_text.delete("1.0", "end")
        if hasattr(self, "tree"):
            for item in self.tree.selection():
                self.tree.selection_remove(item)

    def _reset_filters(self):
        self.search_var.set("")
        self.filter_cat_var.set("All")
        self.refresh_inventory()

    def refresh_all_views(self):
        self.refresh_inventory()
        self.refresh_activity_log()
        if self.current_user["role"] == "Admin":
            self.refresh_users_table()
        self.last_data_version = self.db.get_data_version()

    def refresh_inventory(self):
        stats = self.db.get_dashboard_stats()
        self.kpi_records_var.set(f"{stats['total_records']:,}")
        self.kpi_qty_var.set(f"{stats['total_quantity']:,}")
        self.kpi_val_var.set(f"${stats['total_value']:,.2f}")

        categories = ["All"] + self.db.get_categories()
        current_cat = self.filter_cat_var.get()
        self.filter_cat_combo["values"] = categories
        if current_cat not in categories:
            self.filter_cat_var.set("All")

        records = self.db.get_records(self.search_var.get(), self.filter_cat_var.get())
        self.tree.delete(*self.tree.get_children())
        for idx, r in enumerate(records):
            tag = "evenrow" if idx % 2 == 0 else "oddrow"
            self.tree.insert(
                "",
                "end",
                values=(
                    r["id"],
                    r["item_name"],
                    r["category"],
                    f"{r['quantity']:,}",
                    f"${r['unit_price']:,.2f}",
                    f"${r['total_value']:,.2f}",
                    r["notes"],
                    r["last_updated"],
                ),
                tags=(tag,),
            )

    def refresh_activity_log(self):
        logs = self.db.get_logs()
        self.log_tree.delete(*self.log_tree.get_children())
        for idx, l in enumerate(logs):
            tag = "evenrow" if idx % 2 == 0 else "oddrow"
            self.log_tree.insert(
                "",
                "end",
                values=(l["id"], l["timestamp"], l["username"], l["role"], l["action"], l["details"]),
                tags=(tag,),
            )

    def refresh_users_table(self):
        if not hasattr(self, "users_tree"):
            return
        perm_map = {
            "Admin": "Full CRUD + User Management + Backup/Export",
            "Editor": "Create, View, Update, Delete Records + Export",
            "Viewer": "Read-Only View + Search + Export",
        }
        users = self.db.get_all_users()
        self.users_tree.delete(*self.users_tree.get_children())
        for u in users:
            self.users_tree.insert(
                "",
                "end",
                values=(u["id"], u["username"], u["role"], perm_map.get(u["role"], ""), u["created_at"]),
            )

    def handle_create_user(self):
        try:
            username = self.new_user_var.get().strip()
            password = self.new_pass_var.get()
            role = self.new_role_var.get()
            self.db.create_user(username, password, role, self.current_user)
            self.new_user_var.set("")
            self.new_pass_var.set("")
            self.refresh_all_views()
            messagebox.showinfo("User Created", f"Account '{username}' ({role}) created successfully.")
        except (ValueError, PermissionError) as e:
            messagebox.showwarning("User Creation Error", str(e))
        except Exception as e:
            messagebox.showerror("Database Error", str(e))

    def handle_delete_user(self):
        selected = self.users_tree.selection()
        if not selected:
            messagebox.showinfo("Select User", "Please select a user from the table to delete.")
            return
        values = self.users_tree.item(selected[0], "values")
        user_id, username = int(values[0]), values[1]
        if not messagebox.askyesno("Confirm Delete User", f"Delete user '{username}'?"):
            return
        try:
            self.db.delete_user(user_id, self.current_user)
            self.refresh_all_views()
            messagebox.showinfo("User Deleted", f"User '{username}' has been deleted.")
        except (ValueError, PermissionError) as e:
            messagebox.showwarning("Action Blocked", str(e))

    def handle_export_csv(self):
        records = self.db.get_records(self.search_var.get(), self.filter_cat_var.get())
        if not records:
            messagebox.showinfo("No Data", "There are no records to export.")
            return
        default_name = f"inventory_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        filepath = filedialog.asksaveasfilename(
            defaultextension=".csv",
            initialfile=default_name,
            filetypes=[("CSV Files", "*.csv")],
            title="Export Records to CSV",
        )
        if not filepath:
            return
        try:
            with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(["Record ID", "Item Name", "Category", "Quantity", "Unit Price", "Total Value", "Notes", "Last Updated"])
                for r in records:
                    writer.writerow([r["id"], r["item_name"], r["category"], r["quantity"], r["unit_price"], r["total_value"], r["notes"], r["last_updated"]])
            self.db.log_activity(self.current_user["username"], self.current_user["role"], "EXPORT_CSV", f"Exported {len(records)} records to {os.path.basename(filepath)}")
            self.refresh_activity_log()
            messagebox.showinfo("CSV Export Complete", f"Successfully exported {len(records)} records to:\n{filepath}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export CSV:\n{e}")

    def handle_export_excel(self):
        if not HAS_OPENPYXL:
            messagebox.showwarning(
                "OpenPyXL Not Installed",
                "Excel export requires 'openpyxl'. Please run install_dependencies.bat or use CSV Export.",
            )
            return
        records = self.db.get_records(self.search_var.get(), self.filter_cat_var.get())
        if not records:
            messagebox.showinfo("No Data", "There are no records to export.")
            return
        default_name = f"inventory_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        filepath = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Workbook", "*.xlsx")],
            title="Export Records to Excel",
        )
        if not filepath:
            return
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Business Inventory"

            headers = ["Record ID", "Item Name", "Category", "Quantity", "Unit Price", "Total Value", "Notes", "Last Updated"]
            ws.append(headers)

            header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            for col_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")

            for r in records:
                ws.append([r["id"], r["item_name"], r["category"], r["quantity"], r["unit_price"], r["total_value"], r["notes"], r["last_updated"]])

            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                row[3].number_format = "#,##0"
                row[4].number_format = "$#,##0.00"
                row[5].number_format = "$#,##0.00"

            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 42)

            wb.save(filepath)
            self.db.log_activity(self.current_user["username"], self.current_user["role"], "EXPORT_EXCEL", f"Exported {len(records)} records to {os.path.basename(filepath)}")
            self.refresh_activity_log()
            messagebox.showinfo("Excel Export Complete", f"Successfully exported {len(records)} records to:\n{filepath}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export Excel:\n{e}")

    def handle_backup_db(self):
        default_name = f"business_records_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
        filepath = filedialog.asksaveasfilename(
            initialdir=BACKUP_DEFAULT_DIR,
            defaultextension=".db",
            initialfile=default_name,
            filetypes=[("SQLite Database Backup", "*.db")],
            title="Save Database Backup",
        )
        if not filepath:
            return
        try:
            self.db.backup_database(filepath)
            self.db.log_activity(self.current_user["username"], self.current_user["role"], "DB_BACKUP", f"Database backed up to {os.path.basename(filepath)}")
            self.refresh_activity_log()
            messagebox.showinfo("Backup Successful", f"Database backup saved safely to:\n{filepath}")
        except Exception as e:
            messagebox.showerror("Backup Error", f"Failed to create database backup:\n{e}")

    def _sort_treeview(self, col: str, reverse: bool):
        items = [(self.tree.set(k, col), k) for k in self.tree.get_children("")]
        def sort_key(val_tuple):
            v = val_tuple[0].replace("$", "").replace(",", "")
            try:
                return float(v)
            except ValueError:
                return v.lower()
        items.sort(key=sort_key, reverse=reverse)
        for index, (_, k) in enumerate(items):
            self.tree.move(k, "", index)
        self.tree.heading(col, command=lambda: self._sort_treeview(col, not reverse))

    def _poll_external_db_changes(self):
        """Auto-refreshes UI if another running instance modifies the SQLite database."""
        try:
            current_ver = self.db.get_data_version()
            if current_ver != self.last_data_version:
                self.last_data_version = current_ver
                self.refresh_all_views()
                self.status_var.set(f"Synced external database updates at {datetime.now().strftime('%H:%M:%S')}")
        except Exception:
            pass
        self.after(2000, self._poll_external_db_changes)

    def _logout(self):
        self.db.log_activity(self.current_user["username"], self.current_user["role"], "LOGOUT", "User signed out.")
        self.switch_account_requested = True
        self.destroy()


def main():
    db = DatabaseManager(DB_PATH)
    while True:
        login = LoginWindow(db)
        login.mainloop()
        if not login.authenticated_user:
            break
        app = BusinessRecordManagerApp(db, login.authenticated_user)
        app.mainloop()
        if not app.switch_account_requested:
            break


if __name__ == "__main__":
    main()
