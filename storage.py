# -*- coding: utf-8 -*-
"""
وحدة التخزين المنظم (SQLite + JSON + Excel Sync) والنسخ الاحتياطي وإدارة القوائم والعملاء.
"""

import os
import re
import json
import shutil
import sqlite3
import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

DEFAULT_LISTS = {
    "umrah_types": ["VISA", "VISA RE ENTRY", "VISIT VISA"],
    "transport_vehicles": ["BUS", "BUS VIP", "MERCEDES", "FORD", "STARIA", "GMS", "HIACE", "COASTER"],
    "summary_items": [
        "قيمة خدمات عمرة ونقل",
        "خدمات عمرة متكاملة",
        "خدمات نقل وحجوزات",
        "إقامة فندقية وخدمات عمرة",
    ],
    "countries": [
        "MAKKAH",
        "SAUDI ARABIA",
        "INDONESIA",
        "EGYPT",
        "MALAYSIA",
        "TURKEY",
        "PAKISTAN",
        "INDIA",
        "ALGERIA",
        "MOROCCO",
        "IRAQ",
        "JORDAN",
    ],
}

DEFAULT_CLIENTS = [
    {"name": "شركة الرفادة الفندقية", "address": "MAKKAH"},
    {"name": "مؤسسة لامار السعودية", "address": "MAKKAH"},
]

TEMPLATES_REGISTRY = [
    {
        "id": "arkan_detailed",
        "label": "أركان المشاعر — تفصيلي (عمرة + نقل)",
        "file": "Arkan_Detailed_Template.docx",
        "mode": "detailed",
        "prefix": "ARK",
        "start_no": 7810,
    },
    {
        "id": "arkan_summary",
        "label": "أركان المشاعر — إجمالي (شرح + مبلغ فقط)",
        "file": "Arkan_Summary_Template.docx",
        "mode": "summary",
        "prefix": "ARK-S",
        "start_no": 7810,
    },
    {
        "id": "lamar_detailed",
        "label": "لامار السعودية — تفصيلي (عمرة + نقل)",
        "file": "Lamar_Detailed_Template.docx",
        "mode": "detailed",
        "prefix": "LMR",
        "start_no": 1000,
    },
    {
        "id": "lamar_summary",
        "label": "لامار السعودية — إجمالي (شرح + مبلغ فقط)",
        "file": "Lamar_Summary_Template.docx",
        "mode": "summary",
        "prefix": "LMR-S",
        "start_no": 1000,
    },
    {
        "id": "alrefada_summary",
        "label": "الرفادة الفندقية — إجمالي (شرح + مبلغ فقط)",
        "file": "Alrefada_Summary_Template.docx",
        "mode": "summary",
        "prefix": "RFD",
        "start_no": 1000,
    },
]


class StorageManager:
    def __init__(self, base_dir: str):
        self.base_dir = base_dir
        self.templates_dir = os.path.join(base_dir, "Templates")
        self.output_dir = os.path.join(base_dir, "Saved_Invoices")
        self.backup_dir = os.path.join(base_dir, "Auto_Backups")
        self.db_path = os.path.join(base_dir, "invoices_store.db")
        self.archive_excel = os.path.join(base_dir, "Invoices_Archive.xlsx")
        self.lists_file = os.path.join(base_dir, "lists_config.json")
        self.clients_file = os.path.join(base_dir, "clients_registry.json")

        os.makedirs(self.templates_dir, exist_ok=True)
        os.makedirs(self.output_dir, exist_ok=True)
        os.makedirs(self.backup_dir, exist_ok=True)
        self._init_db()
        self._migrate_excel_if_needed()

    def _connect(self):
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self):
        with self._connect() as conn:
            conn.execute("""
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
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
            """)
            conn.execute("CREATE INDEX IF NOT EXISTS idx_inv_no ON invoices(inv_no)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_tpl_id ON invoices(template_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_customer ON invoices(customer)")
            conn.execute("""
                CREATE TABLE IF NOT EXISTS counters (
                    template_id TEXT PRIMARY KEY,
                    last_invoice_no INTEGER NOT NULL
                )
            """)

    def _migrate_excel_if_needed(self):
        """استيراد البيانات الموجودة مسبقاً في Excel إلى SQLite مرة واحدة عند أول تشغيل."""
        with self._connect() as conn:
            cnt = conn.execute("SELECT COUNT(*) FROM invoices").fetchone()[0]
            if cnt > 0 or not os.path.exists(self.archive_excel) or not HAS_OPENPYXL:
                return
            try:
                wb = openpyxl.load_workbook(self.archive_excel, read_only=True)
                ws = wb.active
                now_str = datetime.datetime.now().isoformat(timespec="seconds")
                for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                    if r_idx == 0 or not row:
                        continue
                    tpl_lbl = str(row[0] or "").strip()
                    inv_no_raw = str(row[1] or "").strip()
                    if not inv_no_raw.isdigit():
                        continue
                    inv_no = int(inv_no_raw)
                    inv_dt = str(row[2] or "").strip()
                    cust = str(row[3] or "").strip()
                    addr = str(row[4] or "MAKKAH").strip() or "MAKKAH"
                    try:
                        tot = float(row[5] or 0.0)
                    except Exception:
                        tot = 0.0
                    fpath = str(row[6] or "").strip()
                    visa_desc = str(row[7] or "").strip() if len(row) > 7 else ""
                    pdf_p = os.path.splitext(fpath)[0] + ".pdf" if fpath else ""
                    if pdf_p and not os.path.exists(pdf_p):
                        pdf_p = ""

                    tpl_id = self.resolve_template_id_from_label(tpl_lbl)
                    mode = "detailed" if "تفصيلي" in tpl_lbl else "summary"
                    conn.execute("""
                        INSERT INTO invoices (
                            template_id, template_label, mode, inv_no, inv_date,
                            customer, address, visa_note, grand_total, docx_path, pdf_path,
                            items_json, created_at, updated_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        tpl_id, tpl_lbl, mode, inv_no, inv_dt,
                        cust, addr, visa_desc, tot, fpath, pdf_p,
                        "{}", now_str, now_str
                    ))
                wb.close()
            except Exception:
                pass

    def resolve_template_id_from_label(self, label: str) -> str:
        for entry in TEMPLATES_REGISTRY:
            if entry["label"] == label:
                return entry["id"]
        return re.sub(r"[^A-Za-z0-9]+", "_", label).strip("_").lower() or "custom_template"

    def get_next_invoice_number(self, template_id: str = "global", start_no: int = 1000) -> int:
        """تسلسل موحد لجميع القوالب: يأخذ أعلى رقم فاتورة عبر كل القوالب والعدادات ويضيف 1."""
        max_no = int(start_no)
        with self._connect() as conn:
            row = conn.execute("SELECT MAX(last_invoice_no) FROM counters").fetchone()
            if row and row[0] is not None:
                max_no = max(max_no, int(row[0]))
            inv_row = conn.execute("SELECT MAX(inv_no) FROM invoices").fetchone()
            if inv_row and inv_row[0] is not None:
                max_no = max(max_no, int(inv_row[0]))

        for fn in os.listdir(self.base_dir):
            if fn.startswith("counter_") and fn.endswith(".json"):
                legacy_file = os.path.join(self.base_dir, fn)
                try:
                    with open(legacy_file, "r", encoding="utf-8") as f:
                        max_no = max(max_no, int(json.load(f).get("last_invoice_no", start_no)))
                except Exception:
                    pass
        return max_no + 1

    def update_counter(self, template_id: str, inv_no: int):
        """تحديث العداد الموحد (global) وكذلك عداد القالب لضمان استمرار التسلسل الموحد."""
        with self._connect() as conn:
            row_all = conn.execute("SELECT MAX(last_invoice_no) FROM counters").fetchone()
            prev_max = int(row_all[0]) if (row_all and row_all[0] is not None) else 0
            new_val = max(int(inv_no), prev_max)
            for key in ("global", template_id):
                conn.execute("""
                    INSERT INTO counters (template_id, last_invoice_no)
                    VALUES (?, ?)
                    ON CONFLICT(template_id) DO UPDATE SET last_invoice_no = excluded.last_invoice_no
                """, (key, new_val))

    def check_duplicate_invoice(self, template_id: str, template_label: str, inv_no: int, exclude_record_id=None):
        """فحص تكرار رقم الفاتورة على مستوى جميع القوالب لأن التسلسل موحد."""
        with self._connect() as conn:
            if exclude_record_id is not None:
                rows = conn.execute(
                    "SELECT * FROM invoices WHERE inv_no = ? AND id != ? ORDER BY id DESC",
                    (int(inv_no), int(exclude_record_id))
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM invoices WHERE inv_no = ? ORDER BY id DESC",
                    (int(inv_no),)
                ).fetchall()

        all_matches = [dict(r) for r in rows]
        return all_matches, []

    def save_invoice_record(self, payload: dict, record_id=None) -> int:
        now_str = datetime.datetime.now().isoformat(timespec="seconds")
        items_str = json.dumps({
            "summary_items": payload.get("summary_items", []),
            "umrah_items": payload.get("umrah_items", []),
            "transport_items": payload.get("transport_items", []),
        }, ensure_ascii=False)

        with self._connect() as conn:
            if record_id is not None:
                conn.execute("""
                    UPDATE invoices SET
                        template_id = ?, template_label = ?, mode = ?,
                        inv_no = ?, inv_date = ?, customer = ?, address = ?,
                        visa_note = ?, grand_total = ?, docx_path = ?, pdf_path = ?,
                        items_json = ?, updated_at = ?
                    WHERE id = ?
                """, (
                    payload["template_id"], payload["template_label"], payload["mode"],
                    int(payload["inv_no"]), payload["inv_date"], payload["customer"], payload["address"],
                    payload.get("visa_note", ""), float(payload["grand_total"]),
                    payload.get("docx_path", ""), payload.get("pdf_path", ""),
                    items_str, now_str, int(record_id)
                ))
                saved_id = int(record_id)
            else:
                cur = conn.execute("""
                    INSERT INTO invoices (
                        template_id, template_label, mode, inv_no, inv_date,
                        customer, address, visa_note, grand_total, docx_path, pdf_path,
                        items_json, created_at, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    payload["template_id"], payload["template_label"], payload["mode"],
                    int(payload["inv_no"]), payload["inv_date"], payload["customer"], payload["address"],
                    payload.get("visa_note", ""), float(payload["grand_total"]),
                    payload.get("docx_path", ""), payload.get("pdf_path", ""),
                    items_str, now_str, now_str
                ))
                saved_id = int(cur.lastrowid)

        self.update_counter(payload["template_id"], int(payload["inv_no"]))
        return saved_id

    def update_pdf_path_for_docx(self, docx_path: str, pdf_path: str):
        with self._connect() as conn:
            conn.execute(
                "UPDATE invoices SET pdf_path = ?, updated_at = ? WHERE docx_path = ?",
                (pdf_path, datetime.datetime.now().isoformat(timespec="seconds"), docx_path)
            )

    def get_all_invoices(self):
        with self._connect() as conn:
            rows = conn.execute("SELECT * FROM invoices ORDER BY id DESC").fetchall()
        result = []
        for r in rows:
            d = dict(r)
            try:
                d["items"] = json.loads(d.get("items_json") or "{}")
            except Exception:
                d["items"] = {}
            result.append(d)
        return result

    def get_invoice_by_id(self, record_id: int):
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM invoices WHERE id = ?", (int(record_id),)).fetchone()
        if not row:
            return None
        d = dict(row)
        try:
            d["items"] = json.loads(d.get("items_json") or "{}")
        except Exception:
            d["items"] = {}
        return d

    def find_invoice_by_docx_path(self, docx_path: str):
        norm = os.path.normpath(docx_path)
        with self._connect() as conn:
            rows = conn.execute("SELECT * FROM invoices ORDER BY id DESC").fetchall()
        for r in rows:
            if r["docx_path"] and os.path.normpath(r["docx_path"]) == norm:
                d = dict(r)
                try:
                    d["items"] = json.loads(d.get("items_json") or "{}")
                except Exception:
                    d["items"] = {}
                return d
        return None

    def sync_excel_archive(self):
        """إعادة بناء ملف Excel من قاعدة البيانات المنظمة لضمان عدم التكرار أو التضارب."""
        if not HAS_OPENPYXL:
            return True, None
        records = list(reversed(self.get_all_invoices()))
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "سجل الفواتير"
        headers = [
            "المعرف", "النموذج / الشركة", "رقم الفاتورة", "التاريخ", "اسم العميل",
            "العنوان / الدولة", "الإجمالي الكلي (SAR)", "مسار الملف المحفوظ", "الشرح / مرجع الفيزا"
        ]
        ws.append(headers)
        header_fill = PatternFill(start_color="0F2557", end_color="0F2557", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for r in records:
            ws.append([
                r["id"],
                r["template_label"],
                r["inv_no"],
                r["inv_date"],
                r["customer"],
                r["address"],
                round(float(r["grand_total"]), 2),
                r["docx_path"],
                r.get("visa_note", ""),
            ])

        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 5, 45)

        try:
            wb.save(self.archive_excel)
            return True, None
        except PermissionError:
            return False, (
                "ملف سجل الإكسل (Invoices_Archive.xlsx) مفتوح حالياً في برنامج Excel.\n"
                "تم حفظ الفاتورة في قاعدة البيانات، يرجى إغلاق ملف Excel للمزامنة."
            )
        except Exception as e:
            return False, str(e)

    def load_lists_config(self) -> dict:
        data = {k: list(v) for k, v in DEFAULT_LISTS.items()}
        if os.path.exists(self.lists_file):
            try:
                with open(self.lists_file, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                for k in DEFAULT_LISTS:
                    if isinstance(loaded.get(k), list):
                        cleaned = []
                        for item in loaded[k]:
                            s = str(item).strip()
                            if s and s.upper() not in {x.upper() for x in cleaned}:
                                cleaned.append(s)
                        data[k] = cleaned
            except Exception:
                pass
        self.save_lists_config(data)
        return data

    def save_lists_config(self, data: dict):
        with open(self.lists_file, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    def add_list_item(self, lists_data: dict, key: str, new_val: str) -> bool:
        val = str(new_val or "").strip()
        if not val:
            return False
        existing_upper = {x.upper() for x in lists_data.get(key, [])}
        if val.upper() not in existing_upper:
            lists_data.setdefault(key, []).insert(0, val)
            self.save_lists_config(lists_data)
        return True

    def remove_list_item(self, lists_data: dict, key: str, target_val: str) -> bool:
        val = str(target_val or "").strip()
        if not val or key not in lists_data:
            return False
        before = len(lists_data[key])
        lists_data[key] = [x for x in lists_data[key] if x.strip().lower() != val.lower()]
        if len(lists_data[key]) != before:
            self.save_lists_config(lists_data)
            return True
        return False

    def load_clients_registry(self) -> list:
        clients = []
        if os.path.exists(self.clients_file):
            try:
                with open(self.clients_file, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                if isinstance(raw, list):
                    for entry in raw:
                        if isinstance(entry, dict) and str(entry.get("name", "")).strip():
                            clients.append({
                                "name": str(entry["name"]).strip(),
                                "address": str(entry.get("address", "MAKKAH")).strip() or "MAKKAH",
                            })
                        elif isinstance(entry, str) and entry.strip():
                            clients.append({"name": entry.strip(), "address": "MAKKAH"})
            except Exception:
                pass

        if not clients:
            clients = [dict(c) for c in DEFAULT_CLIENTS]
            self.save_clients_registry(clients)
        return clients

    def save_clients_registry(self, clients: list):
        with open(self.clients_file, "w", encoding="utf-8") as f:
            json.dump(clients, f, ensure_ascii=False, indent=2)

    def upsert_client(self, clients: list, name: str, address: str):
        cname = str(name or "").strip()
        caddr = str(address or "").strip() or "MAKKAH"
        if not cname:
            return
        for c in clients:
            if c["name"].lower() == cname.lower():
                c["name"] = cname
                c["address"] = caddr
                self.save_clients_registry(clients)
                return
        clients.insert(0, {"name": cname, "address": caddr})
        self.save_clients_registry(clients)

    def delete_client(self, clients: list, name: str) -> bool:
        cname = str(name or "").strip().lower()
        if not cname:
            return False
        before = len(clients)
        clients[:] = [c for c in clients if c["name"].strip().lower() != cname]
        if len(clients) != before:
            self.save_clients_registry(clients)
            return True
        return False

    def run_auto_backup(self, reason="startup", max_backups=25):
        try:
            os.makedirs(self.backup_dir, exist_ok=True)
            files_to_backup = []
            for fn in os.listdir(self.base_dir):
                if fn in (
                    "invoices_store.db",
                    "Invoices_Archive.xlsx",
                    "lists_config.json",
                    "clients_registry.json",
                ) or (fn.startswith("counter_") and fn.endswith(".json")):
                    fp = os.path.join(self.base_dir, fn)
                    if os.path.isfile(fp):
                        files_to_backup.append(fp)

            if not files_to_backup:
                return None

            stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S-%f")[:22]
            snap_dir = os.path.join(self.backup_dir, f"Backup_{stamp}_{reason}")
            os.makedirs(snap_dir, exist_ok=True)
            for fp in files_to_backup:
                shutil.copy2(fp, os.path.join(snap_dir, os.path.basename(fp)))

            snaps = sorted([
                os.path.join(self.backup_dir, d)
                for d in os.listdir(self.backup_dir)
                if os.path.isdir(os.path.join(self.backup_dir, d)) and d.startswith("Backup_")
            ])
            while len(snaps) > max_backups:
                old_dir = snaps.pop(0)
                shutil.rmtree(old_dir, ignore_errors=True)
            return snap_dir
        except Exception:
            return None
