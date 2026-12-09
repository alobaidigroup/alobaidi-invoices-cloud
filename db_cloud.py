# -*- coding: utf-8 -*-
import os
import json
import hashlib
import datetime
import sqlite3

DATABASE_URL = os.getenv("DATABASE_URL", "").strip()
USE_POSTGRES = DATABASE_URL.startswith("postgres://") or DATABASE_URL.startswith("postgresql://")

if USE_POSTGRES:
    import psycopg2
    from psycopg2.extras import RealDictCursor


class CloudDatabase:
    def __init__(self, base_dir: str):
        self.base_dir = base_dir
        self.sqlite_path = os.path.join(base_dir, "cloud_invoices.db")
        self.init_schema()
        self.seed_default_users()

    def _connect(self):
        if USE_POSTGRES:
            dsn = DATABASE_URL.replace("postgres://", "postgresql://", 1)
            return psycopg2.connect(dsn, cursor_factory=RealDictCursor)
        conn = sqlite3.connect(self.sqlite_path, check_same_thread=False)
        conn.row_factory = sqlite3.Row
        return conn

    def _ph(self, sql: str) -> str:
        return sql.replace("?", "%s") if USE_POSTGRES else sql

    def _hash_password(self, password: str) -> str:
        return hashlib.sha256(password.encode("utf-8")).hexdigest()

    def init_schema(self):
        conn = self._connect()
        try:
            cur = conn.cursor()
            if USE_POSTGRES:
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS users (
                        id SERIAL PRIMARY KEY,
                        username TEXT UNIQUE NOT NULL,
                        full_name TEXT NOT NULL,
                        role TEXT NOT NULL DEFAULT 'accountant',
                        password_hash TEXT NOT NULL,
                        is_active INTEGER NOT NULL DEFAULT 1
                    )
                """)
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS invoices (
                        id SERIAL PRIMARY KEY,
                        template_id TEXT NOT NULL,
                        template_label TEXT NOT NULL,
                        mode TEXT NOT NULL,
                        inv_no INTEGER NOT NULL,
                        inv_date TEXT NOT NULL,
                        customer TEXT NOT NULL,
                        address TEXT NOT NULL,
                        visa_note TEXT DEFAULT '',
                        grand_total DOUBLE PRECISION NOT NULL DEFAULT 0.0,
                        docx_path TEXT DEFAULT '',
                        pdf_path TEXT DEFAULT '',
                        items_json TEXT NOT NULL DEFAULT '{}',
                        created_by TEXT DEFAULT '',
                        updated_by TEXT DEFAULT '',
                        created_at TEXT NOT NULL,
                        updated_at TEXT NOT NULL
                    )
                """)
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS counters (
                        template_id TEXT PRIMARY KEY,
                        last_invoice_no INTEGER NOT NULL
                    )
                """)
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS clients (
                        id SERIAL PRIMARY KEY,
                        name TEXT UNIQUE NOT NULL,
                        address TEXT NOT NULL DEFAULT 'MAKKAH'
                    )
                """)
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS lists_config (
                        list_key TEXT PRIMARY KEY,
                        items_json TEXT NOT NULL
                    )
                """)
            else:
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS users (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        username TEXT UNIQUE NOT NULL,
                        full_name TEXT NOT NULL,
                        role TEXT NOT NULL DEFAULT 'accountant',
                        password_hash TEXT NOT NULL,
                        is_active INTEGER NOT NULL DEFAULT 1
                    )
                """)
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS invoices (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        template_id TEXT NOT NULL,
                        template_label TEXT NOT NULL,
                        mode TEXT NOT NULL,
                        inv_no INTEGER NOT NULL,
                        inv_date TEXT NOT NULL,
                        customer TEXT NOT NULL,
                        address TEXT NOT NULL,
                        visa_note TEXT DEFAULT '',
                        grand_total REAL NOT NULL DEFAULT 0.0,
                        docx_path TEXT DEFAULT '',
                        pdf_path TEXT DEFAULT '',
                        items_json TEXT NOT NULL DEFAULT '{}',
                        created_by TEXT DEFAULT '',
                        updated_by TEXT DEFAULT '',
                        created_at TEXT NOT NULL,
                        updated_at TEXT NOT NULL
                    )
                """)
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS counters (
                        template_id TEXT PRIMARY KEY,
                        last_invoice_no INTEGER NOT NULL
                    )
                """)
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS clients (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        name TEXT UNIQUE NOT NULL,
                        address TEXT NOT NULL DEFAULT 'MAKKAH'
                    )
                """)
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS lists_config (
                        list_key TEXT PRIMARY KEY,
                        items_json TEXT NOT NULL
                    )
                """)
            conn.commit()
        finally:
            conn.close()

    def seed_default_users(self):
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) AS cnt FROM users")
            row = cur.fetchone()
            cnt = row["cnt"] if USE_POSTGRES else row[0]
            if cnt == 0:
                cur.execute(
                    self._ph("INSERT INTO users (username, full_name, role, password_hash) VALUES (?, ?, ?, ?)"),
                    ("admin", "المدير المالي", "admin", self._hash_password("Admin@123")),
                )
                cur.execute(
                    self._ph("INSERT INTO users (username, full_name, role, password_hash) VALUES (?, ?, ?, ?)"),
                    ("acc1", "محاسب الفرع 1", "accountant", self._hash_password("Acc@123")),
                )
                conn.commit()
        finally:
            conn.close()

    def authenticate_user(self, username: str, password: str):
        u = (username or "").strip().lower()
        ph = self._hash_password(password or "")
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute(
                self._ph("SELECT id, username, full_name, role FROM users WHERE LOWER(username)=? AND password_hash=? AND is_active=1"),
                (u, ph),
            )
            r = cur.fetchone()
            return dict(r) if r else None
        finally:
            conn.close()

    def list_users(self):
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute("SELECT id, username, full_name, role, is_active FROM users ORDER BY id ASC")
            return [dict(r) for r in cur.fetchall()]
        finally:
            conn.close()

    def create_user(self, username: str, full_name: str, password: str, role: str = "accountant"):
        u = (username or "").strip().lower()
        fn = (full_name or "").strip()
        if not u or not fn or not password:
            raise ValueError("جميع حقول المستخدم مطلوبة")
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute(
                self._ph("INSERT INTO users (username, full_name, role, password_hash) VALUES (?, ?, ?, ?)"),
                (u, fn, role or "accountant", self._hash_password(password)),
            )
            conn.commit()
        finally:
            conn.close()

    def get_next_invoice_number(self, start_no: int = 1000) -> int:
        max_no = int(start_no)
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute("SELECT MAX(last_invoice_no) AS m FROM counters")
            r1 = cur.fetchone()
            v1 = r1["m"] if USE_POSTGRES else r1[0]
            if v1 is not None:
                max_no = max(max_no, int(v1))

            cur.execute("SELECT MAX(inv_no) AS m FROM invoices")
            r2 = cur.fetchone()
            v2 = r2["m"] if USE_POSTGRES else r2[0]
            if v2 is not None:
                max_no = max(max_no, int(v2))
            return max_no + 1
        finally:
            conn.close()

    def check_duplicate_invoice(self, inv_no: int, exclude_record_id=None):
        conn = self._connect()
        try:
            cur = conn.cursor()
            if exclude_record_id is not None:
                cur.execute(
                    self._ph("SELECT id, inv_no, customer, inv_date, template_label FROM invoices WHERE inv_no=? AND id!=?"),
                    (int(inv_no), int(exclude_record_id)),
                )
            else:
                cur.execute(
                    self._ph("SELECT id, inv_no, customer, inv_date, template_label FROM invoices WHERE inv_no=?"),
                    (int(inv_no),),
                )
            return [dict(r) for r in cur.fetchall()]
        finally:
            conn.close()

    def save_invoice(self, payload: dict, actor_name: str, record_id=None) -> int:
        now_str = datetime.datetime.now().isoformat(timespec="seconds")
        items_str = json.dumps({
            "summary_items": payload.get("summary_items", []),
            "umrah_items": payload.get("umrah_items", []),
            "transport_items": payload.get("transport_items", []),
        }, ensure_ascii=False)
        inv_no = int(payload["inv_no"])
        conn = self._connect()
        try:
            cur = conn.cursor()
            if record_id is not None:
                cur.execute(self._ph("""
                    UPDATE invoices SET
                        template_id=?, template_label=?, mode=?, inv_no=?, inv_date=?,
                        customer=?, address=?, visa_note=?, grand_total=?, docx_path=?,
                        pdf_path=?, items_json=?, updated_by=?, updated_at=?
                    WHERE id=?
                """), (
                    payload["template_id"], payload["template_label"], payload["mode"],
                    inv_no, payload["inv_date"], payload["customer"], payload["address"],
                    payload.get("visa_note", ""), float(payload["grand_total"]),
                    payload.get("docx_path", ""), payload.get("pdf_path", ""),
                    items_str, actor_name, now_str, int(record_id),
                ))
                saved_id = int(record_id)
            else:
                if USE_POSTGRES:
                    cur.execute(self._ph("""
                        INSERT INTO invoices (
                            template_id, template_label, mode, inv_no, inv_date,
                            customer, address, visa_note, grand_total, docx_path,
                            pdf_path, items_json, created_by, updated_by, created_at, updated_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id
                    """), (
                        payload["template_id"], payload["template_label"], payload["mode"],
                        inv_no, payload["inv_date"], payload["customer"], payload["address"],
                        payload.get("visa_note", ""), float(payload["grand_total"]),
                        payload.get("docx_path", ""), payload.get("pdf_path", ""),
                        items_str, actor_name, actor_name, now_str, now_str,
                    ))
                    saved_id = int(cur.fetchone()["id"])
                else:
                    cur.execute(self._ph("""
                        INSERT INTO invoices (
                            template_id, template_label, mode, inv_no, inv_date,
                            customer, address, visa_note, grand_total, docx_path,
                            pdf_path, items_json, created_by, updated_by, created_at, updated_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """), (
                        payload["template_id"], payload["template_label"], payload["mode"],
                        inv_no, payload["inv_date"], payload["customer"], payload["address"],
                        payload.get("visa_note", ""), float(payload["grand_total"]),
                        payload.get("docx_path", ""), payload.get("pdf_path", ""),
                        items_str, actor_name, actor_name, now_str, now_str,
                    ))
                    saved_id = int(cur.lastrowid)

            cur.execute("SELECT last_invoice_no FROM counters WHERE template_id='global'")
            existing_c = cur.fetchone()
            prev_no = int(existing_c["last_invoice_no"] if USE_POSTGRES else existing_c[0]) if existing_c else 0
            next_no = max(prev_no, inv_no)
            if existing_c:
                cur.execute(self._ph("UPDATE counters SET last_invoice_no=? WHERE template_id='global'"), (next_no,))
            else:
                cur.execute(self._ph("INSERT INTO counters (template_id, last_invoice_no) VALUES ('global', ?)"), (next_no,))
            conn.commit()
            return saved_id
        finally:
            conn.close()

    def list_invoices(self):
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute("SELECT * FROM invoices ORDER BY id DESC")
            rows = [dict(r) for r in cur.fetchall()]
            for r in rows:
                try:
                    r["items"] = json.loads(r.get("items_json") or "{}")
                except Exception:
                    r["items"] = {}
            return rows
        finally:
            conn.close()

    def get_invoice(self, rec_id: int):
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute(self._ph("SELECT * FROM invoices WHERE id=?"), (int(rec_id),))
            r = cur.fetchone()
            if not r:
                return None
            d = dict(r)
            try:
                d["items"] = json.loads(d.get("items_json") or "{}")
            except Exception:
                d["items"] = {}
            return d
        finally:
            conn.close()

    def upsert_client(self, name: str, address: str = "MAKKAH"):
        cname = (name or "").strip()
        caddr = (address or "MAKKAH").strip() or "MAKKAH"
        if not cname:
            return
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute(self._ph("SELECT id FROM clients WHERE LOWER(name)=LOWER(?)"), (cname,))
            row = cur.fetchone()
            if row:
                cur.execute(self._ph("UPDATE clients SET name=?, address=? WHERE id=?"), (cname, caddr, row["id"] if USE_POSTGRES else row[0]))
            else:
                cur.execute(self._ph("INSERT INTO clients (name, address) VALUES (?, ?)"), (cname, caddr))
            conn.commit()
        finally:
            conn.close()

    def list_clients(self):
        conn = self._connect()
        try:
            cur = conn.cursor()
            cur.execute("SELECT name, address FROM clients ORDER BY name ASC")
            return [dict(r) for r in cur.fetchall()]
        finally:
            conn.close()
