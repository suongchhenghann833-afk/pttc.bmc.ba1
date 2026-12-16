import argparse
import hashlib
import hmac
import ipaddress
import json
import re
import secrets
import sqlite3
import socket
import ssl
import threading
import time
import unicodedata
import webbrowser
import zipfile
from datetime import date, datetime, timedelta
from http.cookies import CookieError, SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlsplit
import xml.etree.ElementTree as ET


ROOT = Path(__file__).resolve().parent
DATABASE = ROOT / "attendance.sqlite3"
ROSTER_FILE = ROOT / "បញ្ជីឈ្មោះគរុនិស្សិត.xlsx"
SUBJECTS = ["ចិត្តវិទ្យា", "គរុកោសល្យ", "ស្រាវជ្រាវអប់រំ", "ចំណេះដឹង(គ ខ វ ស)"]
SHIFTS = ["១ ដល់ ២", "២ ដល់ ៣", "៣ ដល់ ៤", "៤ ដល់ ៥"]
GRADES = ["ក", "ខ", "គ", "ឃ", "ង", "ច", "ឆ", "ជ"]
STATUSES = {"P", "L", "A", "T"}
MENU_LABELS = {
    "attendance": "ស្រង់វត្តមាន",
    "students": "គរុនិស្សិត",
    "reports": "របាយការណ៍",
}
PASSWORD_ITERATIONS = 310_000
SESSION_SECONDS = 12 * 60 * 60
XML_NS = {
    "a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def _column_name(cell_reference):
    return "".join(character for character in cell_reference if character.isalpha())


def _excel_date(value):
    if not value:
        return None
    try:
        return (datetime(1899, 12, 30) + timedelta(days=float(value))).date().isoformat()
    except (TypeError, ValueError, OverflowError):
        for date_format in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
            try:
                return datetime.strptime(value.strip(), date_format).date().isoformat()
            except ValueError:
                continue
    return None


def _normalized_name(value):
    normalized = unicodedata.normalize("NFC", value)
    visible = "".join(character for character in normalized if unicodedata.category(character) != "Cf")
    return " ".join(visible.split()).casefold()


def load_roster():
    if not ROSTER_FILE.is_file():
        raise FileNotFoundError(f"Required roster workbook was not found: {ROSTER_FILE.name}")

    roster = {}
    with zipfile.ZipFile(ROSTER_FILE) as workbook:
        workbook_xml = ET.fromstring(workbook.read("xl/workbook.xml"))
        relationships_xml = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
        relationships = {item.attrib["Id"]: item.attrib["Target"] for item in relationships_xml}
        shared_strings = []
        if "xl/sharedStrings.xml" in workbook.namelist():
            strings_xml = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
            shared_strings = [
                "".join(part.text or "" for part in item.findall(".//a:t", XML_NS))
                for item in strings_xml.findall("a:si", XML_NS)
            ]

        for sheet in workbook_xml.findall("a:sheets/a:sheet", XML_NS):
            grade = sheet.attrib["name"]
            if grade not in GRADES:
                continue
            target = relationships[sheet.attrib[f"{{{XML_NS['r']}}}id"]].lstrip("/")
            if not target.startswith("xl/"):
                target = f"xl/{target}"
            sheet_xml = ET.fromstring(workbook.read(target))
            rows = sheet_xml.findall(".//a:sheetData/a:row", XML_NS)
            for row_index, row in enumerate(rows):
                if row_index == 0:
                    continue
                cells = {}
                for cell in row.findall("a:c", XML_NS):
                    value_node = cell.find("a:v", XML_NS)
                    value = "" if value_node is None else value_node.text or ""
                    if cell.attrib.get("t") == "s" and value:
                        value = shared_strings[int(value)]
                    elif cell.find("a:is", XML_NS) is not None:
                        value = "".join(part.text or "" for part in cell.findall(".//a:t", XML_NS))
                    cells[_column_name(cell.attrib["r"])] = value
                student_id = str(cells.get("B", "")).strip()
                name = str(cells.get("C", "")).strip()
                if not student_id or not name:
                    continue
                if student_id in roster:
                    raise ValueError(f"Duplicate student ID in roster: {student_id}")
                roster[student_id] = {
                    "id": student_id,
                    "name": name,
                    "grade": grade,
                    "birth_date": _excel_date(str(cells.get("E", "")).strip()),
                }

    if not roster:
        raise ValueError("No student records were found in the roster workbook.")
    return roster


def connect_database():
    connection = sqlite3.connect(DATABASE, timeout=15)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def initialize_database(roster):
    with connect_database() as connection:
        connection.execute("PRAGMA journal_mode = WAL")
        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS roster (
                student_id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                grade TEXT NOT NULL,
                birth_date TEXT
            );
            CREATE TABLE IF NOT EXISTS users (
                student_id TEXT PRIMARY KEY REFERENCES roster(student_id),
                salt BLOB NOT NULL,
                password_hash BLOB NOT NULL,
                created_at INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS sessions (
                token_hash TEXT PRIMARY KEY,
                student_id TEXT NOT NULL REFERENCES users(student_id),
                expires_at INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS admins (
                username TEXT PRIMARY KEY,
                salt BLOB NOT NULL,
                password_hash BLOB NOT NULL,
                created_at INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS admin_sessions (
                token_hash TEXT PRIMARY KEY,
                username TEXT NOT NULL REFERENCES admins(username),
                expires_at INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS menu_passwords (
                menu TEXT PRIMARY KEY,
                salt BLOB NOT NULL,
                password_hash BLOB NOT NULL,
                created_at INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS admin_menu_sessions (
                token_hash TEXT PRIMARY KEY,
                menu TEXT NOT NULL,
                expires_at INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS attendance (
                student_id TEXT NOT NULL REFERENCES roster(student_id),
                attendance_date TEXT NOT NULL,
                grade TEXT NOT NULL,
                subject TEXT NOT NULL,
                shift TEXT NOT NULL,
                status TEXT NOT NULL,
                source TEXT NOT NULL,
                created_at INTEGER NOT NULL,
                PRIMARY KEY (student_id, attendance_date, subject, shift)
            );
            """
        )
        connection.executemany(
            """
            INSERT INTO roster (student_id, name, grade, birth_date)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(student_id) DO UPDATE SET
                name = excluded.name,
                grade = excluded.grade,
                birth_date = excluded.birth_date
            """,
            [
                (student["id"], student["name"], student["grade"], student["birth_date"])
                for student in roster.values()
            ],
        )
        stored_roster = connection.execute(
            "SELECT student_id, name, grade, birth_date FROM roster"
        ).fetchall()
    return {
        row["student_id"]: {
            "id": row["student_id"],
            "name": row["name"],
            "grade": row["grade"],
            "birth_date": row["birth_date"],
        }
        for row in stored_roster
    }


def local_ipv4_addresses():
    addresses = set()
    for result in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
        address = result[4][0]
        if not ipaddress.ip_address(address).is_loopback:
            addresses.add(address)
    return sorted(addresses)


class AttendanceServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True

    def __init__(self, address, handler, roster, allow_insecure_lan):
        super().__init__(address, handler)
        self.roster = roster
        self.allow_insecure_lan = allow_insecure_lan
        self.rate_lock = threading.Lock()
        self.rate_limits = {}


class Handler(BaseHTTPRequestHandler):
    server_version = "AttendanceServer/1.0"

    def log_message(self, format_string, *args):
        print(f"{self.address_string()} - {format_string % args}")

    def _client_is_local(self):
        try:
            return ipaddress.ip_address(self.client_address[0]).is_loopback
        except ValueError:
            return False

    def _secure_connection(self):
        return isinstance(self.connection, ssl.SSLSocket)

    def _json(self, status, value, headers=None):
        payload = json.dumps(value, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "same-origin")
        self.send_header("Content-Security-Policy", "default-src 'self'; frame-ancestors 'none'; base-uri 'self'")
        if self._secure_connection():
            self.send_header("Strict-Transport-Security", "max-age=31536000")
        for name, value in headers or []:
            self.send_header(name, value)
        self.end_headers()
        self.wfile.write(payload)

    def _read_json(self):
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            return None
        if length <= 0 or length > 16_384:
            return None
        try:
            return json.loads(self.rfile.read(length).decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            return None

    def _same_origin(self):
        origin = self.headers.get("Origin")
        if not origin:
            return True
        scheme = "https" if self._secure_connection() else "http"
        return hmac.compare_digest(origin, f"{scheme}://{self.headers.get('Host', '')}")

    def _rate_allowed(self, action, identity, limit, seconds):
        now = time.time()
        key = f"{action}:{self.client_address[0]}:{identity}"
        with self.server.rate_lock:
            recent = [stamp for stamp in self.server.rate_limits.get(key, []) if now - stamp < seconds]
            if len(recent) >= limit:
                self.server.rate_limits[key] = recent
                return False
            recent.append(now)
            self.server.rate_limits[key] = recent
        return True

    def _remote_auth_allowed(self):
        if self._client_is_local() or self._secure_connection() or self.server.allow_insecure_lan:
            return True
        self._json(426, {"error": "សូមប្រើការតភ្ជាប់ HTTPS ដើម្បីចុះឈ្មោះ និងចូលប្រើ។"})
        return False

    def _session_cookie(self, token, max_age):
        secure = "; Secure" if self._secure_connection() else ""
        return (
            f"attendance_session={token}; HttpOnly; SameSite=Strict; Path=/; "
            f"Max-Age={max_age}{secure}"
        )

    def _menu_session_cookie(self, menu, token, max_age):
        secure = "; Secure" if self._secure_connection() else ""
        return (
            f"attendance_menu_{menu}={token}; HttpOnly; SameSite=Strict; Path=/; "
            f"Max-Age={max_age}{secure}"
        )

    def _current_user(self):
        cookie = SimpleCookie()
        try:
            cookie.load(self.headers.get("Cookie", ""))
        except CookieError:
            return None
        morsel = cookie.get("attendance_session")
        if morsel is None:
            return None
        token_hash = hashlib.sha256(morsel.value.encode("ascii", "ignore")).hexdigest()
        with connect_database() as connection:
            row = connection.execute(
                """
                SELECT users.student_id, roster.name, roster.grade
                FROM sessions
                JOIN users ON users.student_id = sessions.student_id
                JOIN roster ON roster.student_id = users.student_id
                WHERE sessions.token_hash = ? AND sessions.expires_at > ?
                """,
                (token_hash, int(time.time())),
            ).fetchone()
        return dict(row) if row else None

    def _create_session(self, student_id):
        token = secrets.token_urlsafe(32)
        token_hash = hashlib.sha256(token.encode("ascii")).hexdigest()
        expires_at = int(time.time()) + SESSION_SECONDS
        with connect_database() as connection:
            connection.execute(
                "INSERT INTO sessions (token_hash, student_id, expires_at) VALUES (?, ?, ?)",
                (token_hash, student_id, expires_at),
            )
        return token

    def _current_menu(self, menu):
        if menu not in MENU_LABELS:
            return False
        cookie = SimpleCookie()
        try:
            cookie.load(self.headers.get("Cookie", ""))
        except CookieError:
            return False
        morsel = cookie.get(f"attendance_menu_{menu}")
        if morsel is None:
            return False
        token_hash = hashlib.sha256(morsel.value.encode("ascii", "ignore")).hexdigest()
        with connect_database() as connection:
            row = connection.execute(
                """
                SELECT menu FROM admin_menu_sessions
                WHERE token_hash = ? AND menu = ? AND expires_at > ?
                """,
                (token_hash, menu, int(time.time())),
            ).fetchone()
        return row is not None

    def _create_menu_session(self, menu):
        token = secrets.token_urlsafe(32)
        token_hash = hashlib.sha256(token.encode("ascii")).hexdigest()
        expires_at = int(time.time()) + SESSION_SECONDS
        with connect_database() as connection:
            connection.execute(
                "INSERT INTO admin_menu_sessions (token_hash, menu, expires_at) VALUES (?, ?, ?)",
                (token_hash, menu, expires_at),
            )
        return token

    def _require_local_menu(self, menu):
        if not self._client_is_local():
            self._json(403, {"error": "ផ្ទាំងរដ្ឋបាលអាចប្រើបានតែលើកុំព្យូទ័រ Server ប៉ុណ្ណោះ។"})
            return False
        if not self._current_menu(menu):
            self._json(401, {
                "error": f"សូមបញ្ចូលលេខសម្ងាត់ម៉ឺនុយ «{MENU_LABELS[menu]}» ជាមុនសិន។",
                "menu": menu,
            })
            return False
        return True

    def do_GET(self):
        request = urlsplit(self.path)
        path = unquote(request.path)
        if path == "/api/health":
            self._json(200, {"ok": True, "students": len(self.server.roster)})
            return
        if path == "/api/me":
            user = self._current_user()
            if user is None:
                self._json(401, {"error": "សូមចូលគណនីជាមុនសិន។"})
            else:
                self._json(200, {"student": user, "today": date.today().isoformat()})
            return
        if path == "/api/admin/menu-setup-status":
            if not self._client_is_local():
                self._json(403, {"error": "ផ្ទាំងរដ្ឋបាលអាចប្រើបានតែលើកុំព្យូទ័រ Server ប៉ុណ្ណោះ។"})
                return
            with connect_database() as connection:
                configured = {
                    row["menu"]
                    for row in connection.execute("SELECT menu FROM menu_passwords").fetchall()
                }
            self._json(200, {"configured": set(MENU_LABELS).issubset(configured)})
            return
        if path == "/api/admin/menu-auth":
            if not self._client_is_local():
                self._json(403, {"error": "ផ្ទាំងរដ្ឋបាលអាចប្រើបានតែលើកុំព្យូទ័រ Server ប៉ុណ្ណោះ។"})
            else:
                menu = parse_qs(request.query).get("menu", [""])[0]
                if menu not in MENU_LABELS:
                    self._json(400, {"error": "ម៉ឺនុយមិនត្រឹមត្រូវ។"})
                else:
                    self._json(200, {"authorized": self._current_menu(menu)})
            return
        if path == "/api/admin/roster":
            menu = parse_qs(request.query).get("menu", ["students"])[0]
            if menu not in ("attendance", "students"):
                self._json(400, {"error": "ម៉ឺនុយមិនត្រឹមត្រូវ។"})
                return
            if not self._require_local_menu(menu):
                return
            with connect_database() as connection:
                rows = connection.execute(
                    """
                    SELECT roster.student_id, roster.name, roster.grade,
                        EXISTS(
                            SELECT 1 FROM users
                            WHERE users.student_id = roster.student_id
                        ) AS has_account
                    FROM roster
                    ORDER BY roster.grade, roster.name
                    """
                ).fetchall()
            self._json(
                200,
                {"students": [
                    {
                        "id": row["student_id"],
                        "name": row["name"],
                        "grade": row["grade"],
                        "has_account": bool(row["has_account"]),
                    }
                    for row in rows
                ]},
            )
            return
        if path == "/api/admin/session":
            if not self._require_local_menu("attendance"):
                return
            params = parse_qs(request.query)
            values = [params.get(field, [""])[0] for field in ("date", "grade", "subject", "shift")]
            if values[1] not in GRADES or values[2] not in SUBJECTS or values[3] not in SHIFTS:
                self._json(400, {"error": "ព័ត៌មានម៉ោងរៀនមិនត្រឹមត្រូវ។"})
                return
            with connect_database() as connection:
                rows = connection.execute(
                    """
                    SELECT student_id, status FROM attendance
                    WHERE attendance_date = ? AND grade = ? AND subject = ? AND shift = ?
                    """,
                    values,
                ).fetchall()
            self._json(200, {"attendance": {row["student_id"]: row["status"] for row in rows}})
            return
        if path == "/api/admin/attendance":
            if not self._require_local_menu("reports"):
                return
            month = parse_qs(request.query).get("month", [""])[0]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                self._json(400, {"error": "ខែរបាយការណ៍មិនត្រឹមត្រូវ។"})
                return
            with connect_database() as connection:
                rows = connection.execute(
                    """
                    SELECT attendance_date, student_id, grade, subject, shift, status
                    FROM attendance
                    WHERE attendance_date LIKE ?
                    ORDER BY attendance_date, grade, subject, shift, student_id
                    """,
                    (f"{month}-%",),
                ).fetchall()
            self._json(200, {"records": [dict(row) for row in rows]})
            return
        if path == "/" and not self._client_is_local():
            self.send_response(302)
            self.send_header("Location", "/student.html")
            self.end_headers()
            return
        if path == "/":
            self.send_response(302)
            self.send_header("Location", "/index.html")
            self.end_headers()
            return
        if path == "/index.html" and not self._client_is_local():
            self._json(403, {"error": "ទំព័ររដ្ឋបាលមិនអាចចូលពីឧបករណ៍នេះបានទេ។"})
            return
        allowed_files = {"/index.html", "/student.html"}
        if path not in allowed_files:
            self._json(404, {"error": "រកមិនឃើញទំព័រនេះទេ។"})
            return
        file_path = ROOT / path.lstrip("/")
        if not file_path.is_file():
            self._json(404, {"error": "មិនអាចរកឃើញឯកសារកម្មវិធីទេ។"})
            return
        payload = file_path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "same-origin")
        self.send_header("Content-Security-Policy", "default-src 'self'; style-src 'self' 'unsafe-inline'; script-src 'self' 'unsafe-inline'; frame-ancestors 'none'; base-uri 'self'")
        self.end_headers()
        self.wfile.write(payload)

    def do_POST(self):
        path = urlsplit(self.path).path
        if not self._same_origin():
            self._json(403, {"error": "សំណើមិនមានប្រភពដែលអនុញ្ញាតទេ។"})
            return
        if path == "/api/admin/menu-setup" and not self.headers.get("Origin"):
            self._json(403, {"error": "សំណើកំណត់លេខសម្ងាត់ត្រូវមកពី Interface។"})
            return
        if path in ("/api/signup", "/api/login", "/api/self-attendance") and not self._remote_auth_allowed():
            return
        if path.startswith("/api/admin/") and not self._client_is_local():
            self._json(403, {"error": "ផ្ទាំងរដ្ឋបាលអាចប្រើបានតែលើកុំព្យូទ័រ Server ប៉ុណ្ណោះ។"})
            return
        body = self._read_json()
        if not isinstance(body, dict):
            self._json(400, {"error": "ទិន្នន័យសំណើមិនត្រឹមត្រូវ។"})
            return
        if path == "/api/admin/menu-login":
            self._menu_login(body)
        elif path == "/api/admin/menu-setup":
            self._menu_setup(body)
        elif path == "/api/admin/menu-logout":
            self._menu_logout()
        elif path == "/api/signup":
            self._signup(body)
        elif path == "/api/login":
            self._login(body)
        elif path == "/api/logout":
            self._logout()
        elif path == "/api/self-attendance":
            self._self_attendance(body)
        elif path == "/api/admin/roster":
            if self._require_local_menu("students"):
                self._admin_roster(body)
        elif path == "/api/admin/account/delete":
            if self._require_local_menu("students"):
                self._admin_delete_account(body)
        elif path == "/api/admin/attendance/delete":
            if self._require_local_menu("reports"):
                self._admin_delete_attendance(body)
        elif path == "/api/admin/attendance":
            if self._require_local_menu("attendance"):
                self._admin_attendance(body)
        else:
            self._json(404, {"error": "រកមិនឃើញសេវាកម្មនេះទេ។"})

    def _menu_login(self, body):
        menu = body.get("menu")
        if not isinstance(menu, str) or menu not in MENU_LABELS:
            self._json(400, {"error": "ម៉ឺនុយមិនត្រឹមត្រូវ។"})
            return
        if not self._rate_allowed("menu-login", menu, 8, 10 * 60):
            self._json(429, {"error": "មានការព្យាយាមច្រើនពេក។ សូមរង់ចាំ ១០ នាទីហើយសាកម្ដងទៀត។"})
            return
        password = body.get("password", "")
        if not isinstance(password, str) or len(password) > 128:
            self._json(401, {"error": f"លេខសម្ងាត់ម៉ឺនុយ «{MENU_LABELS[menu]}» មិនត្រឹមត្រូវទេ។"})
            return
        with connect_database() as connection:
            row = connection.execute(
                "SELECT salt, password_hash FROM menu_passwords WHERE menu = ?",
                (menu,),
            ).fetchone()
        if row is None:
            self._json(503, {"error": "សូមកំណត់លេខសម្ងាត់តាម Interface ជាមុនសិន។"})
            return
        password_hash = hashlib.pbkdf2_hmac(
            "sha256", password.encode("utf-8"), row["salt"], PASSWORD_ITERATIONS
        )
        if not hmac.compare_digest(password_hash, row["password_hash"]):
            self._json(401, {"error": f"លេខសម្ងាត់ម៉ឺនុយ «{MENU_LABELS[menu]}» មិនត្រឹមត្រូវទេ។"})
            return
        token = self._create_menu_session(menu)
        self._json(
            200,
            {"ok": True, "menu": menu},
            [("Set-Cookie", self._menu_session_cookie(menu, token, SESSION_SECONDS))],
        )

    def _menu_setup(self, body):
        passwords = body.get("passwords")
        if not isinstance(passwords, dict) or set(passwords) != set(MENU_LABELS):
            self._json(400, {"error": "សូមបញ្ចូលលេខសម្ងាត់សម្រាប់ម៉ឺនុយទាំង ៣។"})
            return
        if any(not isinstance(password, str) or not 12 <= len(password) <= 128 for password in passwords.values()):
            self._json(400, {"error": "លេខសម្ងាត់នីមួយៗត្រូវមានចន្លោះពី ១២ ដល់ ១២៨ តួអក្សរ។"})
            return
        if len(set(passwords.values())) != len(MENU_LABELS):
            self._json(400, {"error": "សូមប្រើលេខសម្ងាត់ផ្សេងគ្នាសម្រាប់ម៉ឺនុយនីមួយៗ។"})
            return
        if not self._rate_allowed("menu-setup", "initial-setup", 5, 10 * 60):
            self._json(429, {"error": "មានការព្យាយាមច្រើនពេក។ សូមរង់ចាំ ១០ នាទីហើយសាកម្ដងទៀត។"})
            return

        password_rows = []
        for menu, password in passwords.items():
            salt = secrets.token_bytes(16)
            password_hash = hashlib.pbkdf2_hmac(
                "sha256", password.encode("utf-8"), salt, PASSWORD_ITERATIONS
            )
            password_rows.append((menu, salt, password_hash, int(time.time())))

        with connect_database() as connection:
            connection.execute("BEGIN IMMEDIATE")
            configured = {
                row["menu"]
                for row in connection.execute("SELECT menu FROM menu_passwords").fetchall()
            }
            if set(MENU_LABELS).issubset(configured):
                self._json(409, {"error": "លេខសម្ងាត់ត្រូវបានកំណត់រួចហើយ។"})
                return
            connection.execute("DELETE FROM menu_passwords")
            connection.executemany(
                """
                INSERT INTO menu_passwords (menu, salt, password_hash, created_at)
                VALUES (?, ?, ?, ?)
                """,
                password_rows,
            )
            connection.execute("DELETE FROM admin_menu_sessions")
            connection.execute("DELETE FROM admin_sessions")
            connection.execute("DELETE FROM admins")
        self._json(201, {"ok": True})

    def _menu_logout(self):
        cookie = SimpleCookie()
        try:
            cookie.load(self.headers.get("Cookie", ""))
        except CookieError:
            cookie = SimpleCookie()
        expired_cookies = []
        with connect_database() as connection:
            for menu in MENU_LABELS:
                morsel = cookie.get(f"attendance_menu_{menu}")
                if morsel is not None:
                    token_hash = hashlib.sha256(morsel.value.encode("ascii", "ignore")).hexdigest()
                    connection.execute("DELETE FROM admin_menu_sessions WHERE token_hash = ?", (token_hash,))
                expired_cookies.append(("Set-Cookie", self._menu_session_cookie(menu, "", 0)))
        self._json(200, {"ok": True}, expired_cookies)

    def _signup(self, body):
        student_id = str(body.get("student_id", "")).strip()
        if not self._rate_allowed("signup", student_id, 10, 15 * 60):
            self._json(429, {"error": "មានការព្យាយាមច្រើនពេក។ សូមរង់ចាំបន្តិចហើយសាកម្ដងទៀត។"})
            return
        password = body.get("password", "")
        birth_date = str(body.get("birth_date", "")).strip()
        submitted_name = _normalized_name(str(body.get("name", "")))
        if not isinstance(password, str) or not 8 <= len(password) <= 128:
            self._json(400, {"error": "លេខសម្ងាត់ត្រូវមានយ៉ាងតិច ៨ តួអក្សរ។"})
            return
        student = self.server.roster.get(student_id)
        if student is None:
            self._json(400, {"error": "ព័ត៌មានផ្ទៀងផ្ទាត់មិនត្រឹមត្រូវ។"})
            return
        if student["birth_date"]:
            valid_identity = hmac.compare_digest(birth_date, student["birth_date"])
        else:
            expected_name = _normalized_name(student["name"])
            valid_identity = bool(submitted_name) and hmac.compare_digest(
                submitted_name.encode("utf-8"), expected_name.encode("utf-8")
            )
        if not valid_identity:
            self._json(400, {"error": "ព័ត៌មានផ្ទៀងផ្ទាត់មិនត្រឹមត្រូវ។"})
            return

        salt = secrets.token_bytes(16)
        password_hash = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, PASSWORD_ITERATIONS)
        try:
            with connect_database() as connection:
                connection.execute(
                    "INSERT INTO users (student_id, salt, password_hash, created_at) VALUES (?, ?, ?, ?)",
                    (student_id, salt, password_hash, int(time.time())),
                )
        except sqlite3.IntegrityError:
            self._json(409, {"error": "គណនីនេះបានចុះឈ្មោះរួចហើយ។"})
            return
        token = self._create_session(student_id)
        self._json(
            201,
            {"student": {"student_id": student_id, "name": student["name"], "grade": student["grade"]}},
            [("Set-Cookie", self._session_cookie(token, SESSION_SECONDS))],
        )

    def _login(self, body):
        student_id = str(body.get("student_id", "")).strip()
        if not self._rate_allowed("login", student_id, 10, 10 * 60):
            self._json(429, {"error": "មានការព្យាយាមច្រើនពេក។ សូមរង់ចាំ ១០ នាទីហើយសាកម្ដងទៀត។"})
            return
        password = body.get("password", "")
        if not isinstance(password, str) or len(password) > 128:
            self._json(401, {"error": "អត្តលេខ ឬលេខសម្ងាត់មិនត្រឹមត្រូវទេ។"})
            return
        with connect_database() as connection:
            row = connection.execute(
                """
                SELECT users.student_id, users.salt, users.password_hash, roster.name, roster.grade
                FROM users JOIN roster ON roster.student_id = users.student_id
                WHERE users.student_id = ?
                """,
                (student_id,),
            ).fetchone()
        if row is None:
            self._json(401, {"error": "អត្តលេខ ឬលេខសម្ងាត់មិនត្រឹមត្រូវទេ។"})
            return
        calculated_hash = hashlib.pbkdf2_hmac(
            "sha256", password.encode("utf-8"), row["salt"], PASSWORD_ITERATIONS
        )
        if not hmac.compare_digest(calculated_hash, row["password_hash"]):
            self._json(401, {"error": "អត្តលេខ ឬលេខសម្ងាត់មិនត្រឹមត្រូវទេ។"})
            return
        token = self._create_session(student_id)
        self._json(
            200,
            {"student": {"student_id": student_id, "name": row["name"], "grade": row["grade"]}},
            [("Set-Cookie", self._session_cookie(token, SESSION_SECONDS))],
        )

    def _logout(self):
        cookie = SimpleCookie()
        try:
            cookie.load(self.headers.get("Cookie", ""))
        except CookieError:
            cookie = SimpleCookie()
        morsel = cookie.get("attendance_session")
        if morsel is not None:
            token_hash = hashlib.sha256(morsel.value.encode("ascii", "ignore")).hexdigest()
            with connect_database() as connection:
                connection.execute("DELETE FROM sessions WHERE token_hash = ?", (token_hash,))
        self._json(200, {"ok": True}, [("Set-Cookie", self._session_cookie("", 0))])

    def _self_attendance(self, body):
        user = self._current_user()
        if user is None:
            self._json(401, {"error": "សម័យចូលប្រើបានផុតកំណត់។ សូមចូលគណនីឡើងវិញ។"})
            return
        attendance_date = str(body.get("date", ""))
        try:
            submitted_date = date.fromisoformat(attendance_date)
        except ValueError:
            self._json(400, {"error": "កាលបរិច្ឆេទមិនត្រឹមត្រូវ។"})
            return
        if submitted_date != date.today():
            self._json(400, {"error": "អាចចុះវត្តមានបានតែក្នុងថ្ងៃបច្ចុប្បន្នប៉ុណ្ណោះ។"})
            return
        subject = body.get("subject")
        shift = body.get("shift")
        if subject not in SUBJECTS or shift not in SHIFTS:
            self._json(400, {"error": "មុខវិជ្ជា ឬម៉ោងរៀនមិនត្រឹមត្រូវ។"})
            return
        try:
            with connect_database() as connection:
                connection.execute(
                    """
                    INSERT INTO attendance
                    (student_id, attendance_date, grade, subject, shift, status, source, created_at)
                    VALUES (?, ?, ?, ?, ?, 'P', 'student', ?)
                    """,
                    (user["student_id"], attendance_date, user["grade"], subject, shift, int(time.time())),
                )
        except sqlite3.IntegrityError:
            self._json(409, {"error": "អ្នកបានចុះវត្តមានសម្រាប់ម៉ោងរៀននេះរួចហើយ។"})
            return
        self._json(201, {"ok": True, "student": user, "date": attendance_date, "subject": subject, "shift": shift})

    def _admin_attendance(self, body):
        attendance_date = str(body.get("date", ""))
        grade = body.get("grade")
        subject = body.get("subject")
        shift = body.get("shift")
        statuses = body.get("attendance")
        try:
            date.fromisoformat(attendance_date)
        except ValueError:
            self._json(400, {"error": "កាលបរិច្ឆេទមិនត្រឹមត្រូវ។"})
            return
        if grade not in GRADES or subject not in SUBJECTS or shift not in SHIFTS or not isinstance(statuses, dict):
            self._json(400, {"error": "ព័ត៌មានវត្តមានមិនត្រឹមត្រូវ។"})
            return
        rows = []
        for student_id, status in statuses.items():
            student = self.server.roster.get(student_id)
            if student is None or student["grade"] != grade or not isinstance(status, str) or status not in STATUSES:
                self._json(400, {"error": "មានទិន្នន័យគរុនិស្សិត ឬស្ថានភាពវត្តមានមិនត្រឹមត្រូវ។"})
                return
            rows.append((student_id, attendance_date, grade, subject, shift, status, int(time.time())))
        if not rows:
            self._json(400, {"error": "បញ្ជីវត្តមានទទេ។"})
            return
        with connect_database() as connection:
            connection.executemany(
                """
                INSERT INTO attendance
                (student_id, attendance_date, grade, subject, shift, status, source, created_at)
                VALUES (?, ?, ?, ?, ?, ?, 'admin', ?)
                ON CONFLICT(student_id, attendance_date, subject, shift) DO UPDATE SET
                    grade = excluded.grade,
                    status = excluded.status,
                    source = 'admin',
                    created_at = excluded.created_at
                """,
                rows,
            )
        self._json(200, {"ok": True, "saved": len(rows)})

    def _admin_roster(self, body):
        students = body.get("students")
        if not isinstance(students, list) or not students or len(students) > 500:
            self._json(400, {"error": "បញ្ជីគរុនិស្សិតមិនត្រឹមត្រូវ។"})
            return
        rows = []
        seen = set()
        for student in students:
            if not isinstance(student, dict):
                self._json(400, {"error": "ទម្រង់គរុនិស្សិតមិនត្រឹមត្រូវ។"})
                return
            student_id = str(student.get("id", "")).strip()
            name = " ".join(str(student.get("name", "")).split())
            grade = student.get("grade")
            if not student_id or len(student_id) > 40 or not name or len(name) > 100 or grade not in GRADES:
                self._json(400, {"error": "អត្តលេខ ឈ្មោះ ឬថ្នាក់មិនត្រឹមត្រូវ។"})
                return
            if student_id in seen or student_id in self.server.roster:
                self._json(409, {"error": f"អត្តលេខ {student_id} មានរួចហើយ។"})
                return
            seen.add(student_id)
            rows.append((student_id, name, grade, None))
        with connect_database() as connection:
            connection.executemany(
                "INSERT INTO roster (student_id, name, grade, birth_date) VALUES (?, ?, ?, ?)",
                rows,
            )
        for student_id, name, grade, birth_date in rows:
            self.server.roster[student_id] = {
                "id": student_id,
                "name": name,
                "grade": grade,
                "birth_date": birth_date,
            }
        self._json(201, {"ok": True, "created": len(rows)})

    def _admin_delete_account(self, body):
        student_id = body.get("student_id")
        if not isinstance(student_id, str) or not student_id.strip() or len(student_id) > 40:
            self._json(400, {"error": "អត្តលេខគរុនិស្សិតមិនត្រឹមត្រូវ។"})
            return
        student_id = student_id.strip()
        with connect_database() as connection:
            connection.execute("BEGIN IMMEDIATE")
            account = connection.execute(
                "SELECT 1 FROM users WHERE student_id = ?",
                (student_id,),
            ).fetchone()
            if account is None:
                self._json(404, {"error": "គរុនិស្សិតនេះមិនទាន់មានគណនីទេ។"})
                return
            connection.execute("DELETE FROM sessions WHERE student_id = ?", (student_id,))
            connection.execute("DELETE FROM users WHERE student_id = ?", (student_id,))
        self._json(200, {"ok": True})

    def _admin_delete_attendance(self, body):
        attendance_date = body.get("attendance_date")
        student_id = body.get("student_id")
        subject = body.get("subject")
        shift = body.get("shift")
        if (
            not isinstance(attendance_date, str)
            or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", attendance_date)
            or not isinstance(student_id, str)
            or not student_id.strip()
            or len(student_id) > 40
            or subject not in SUBJECTS
            or shift not in SHIFTS
        ):
            self._json(400, {"error": "ព័ត៌មានកំណត់ត្រាវត្តមានមិនត្រឹមត្រូវ។"})
            return
        try:
            date.fromisoformat(attendance_date)
        except ValueError:
            self._json(400, {"error": "កាលបរិច្ឆេទមិនត្រឹមត្រូវ។"})
            return
        student_id = student_id.strip()
        if student_id not in self.server.roster:
            self._json(400, {"error": "គរុនិស្សិតនេះមិនមានក្នុងបញ្ជីទេ។"})
            return
        with connect_database() as connection:
            cursor = connection.execute(
                """
                DELETE FROM attendance
                WHERE attendance_date = ? AND student_id = ? AND subject = ? AND shift = ?
                """,
                (attendance_date, student_id, subject, shift),
            )
            if cursor.rowcount == 0:
                self._json(404, {"error": "រកមិនឃើញកំណត់ត្រាវត្តមាននេះទេ។"})
                return
        self._json(200, {"ok": True})


def main():
    parser = argparse.ArgumentParser(description="LAN attendance server for teacher trainees")
    parser.add_argument("--host", default="127.0.0.1", help="Bind address; use 0.0.0.0 for LAN access")
    parser.add_argument("--port", type=int, default=8000)
    parser.add_argument("--certfile", help="TLS certificate file for HTTPS access")
    parser.add_argument("--keyfile", help="TLS private key file for HTTPS access")
    parser.add_argument("--open-browser", action="store_true", help="Open the admin dashboard after the server starts")
    parser.add_argument(
        "--allow-insecure-lan",
        action="store_true",
        help="Allow passwords over plain HTTP on a trusted LAN; not recommended",
    )
    args = parser.parse_args()
    if bool(args.certfile) != bool(args.keyfile):
        parser.error("--certfile and --keyfile must be used together")
    is_loopback_host = args.host in ("localhost", "127.0.0.1", "::1")
    if not is_loopback_host and not args.certfile and not args.allow_insecure_lan:
        parser.error("LAN access requires HTTPS certificates or the explicit --allow-insecure-lan option")

    roster = load_roster()
    roster = initialize_database(roster)
    server = AttendanceServer((args.host, args.port), Handler, roster, args.allow_insecure_lan)
    if args.certfile:
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        context.minimum_version = ssl.TLSVersion.TLSv1_2
        context.load_cert_chain(args.certfile, args.keyfile)
        server.socket = context.wrap_socket(server.socket, server_side=True)
    print(f"Loaded {len(roster)} students from {ROSTER_FILE.name}.")
    print(f"Attendance server listening on {args.host}:{args.port}.")
    scheme = "https" if args.certfile else "http"
    print(f"Admin dashboard: {scheme}://localhost:{args.port}/index.html")
    addresses = [] if is_loopback_host else local_ipv4_addresses()
    for address in addresses:
        print(f"Student portal: {scheme}://{address}:{args.port}/student.html")
    if args.allow_insecure_lan and not args.certfile:
        print("WARNING: LAN passwords are sent without TLS. Use HTTPS for real accounts.")
    if args.open_browser:
        threading.Timer(1, webbrowser.open, args=(f"http://localhost:{args.port}/index.html",)).start()
    if is_loopback_host:
        print("Local-only mode. Phone access requires a trusted HTTPS certificate and --host 0.0.0.0.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping attendance server.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
