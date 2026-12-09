# -*- coding: utf-8 -*-
import os
import json
import sqlite3
from db_cloud import CloudDatabase

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OLD_DB = os.path.join(BASE_DIR, "invoices_store.db")
OLD_CLIENTS = os.path.join(BASE_DIR, "clients_registry.json")


def run_migration():
    cloud = CloudDatabase(BASE_DIR)

    if os.path.exists(OLD_CLIENTS):
        with open(OLD_CLIENTS, "r", encoding="utf-8") as f:
            for c in json.load(f):
                if isinstance(c, dict) and c.get("name"):
                    cloud.upsert_client(c["name"], c.get("address", "MAKKAH"))

    if os.path.exists(OLD_DB):
        conn = sqlite3.connect(OLD_DB)
        conn.row_factory = sqlite3.Row
        rows = conn.execute("SELECT * FROM invoices ORDER BY id ASC").fetchall()
        for r in rows:
            items = {}
            try:
                items = json.loads(r["items_json"] or "{}")
            except Exception:
                pass
            cloud.save_invoice(
                {
                    "template_id": r["template_id"],
                    "template_label": r["template_label"],
                    "mode": r["mode"],
                    "inv_no": r["inv_no"],
                    "inv_date": r["inv_date"],
                    "customer": r["customer"],
                    "address": r["address"],
                    "visa_note": r["visa_note"] or "",
                    "grand_total": r["grand_total"],
                    "docx_path": r["docx_path"] or "",
                    "pdf_path": r["pdf_path"] or "",
                    "summary_items": items.get("summary_items", []),
                    "umrah_items": items.get("umrah_items", []),
                    "transport_items": items.get("transport_items", []),
                },
                actor_name="ترحيل سابق",
            )
        conn.close()
    print("اكتمل ترحيل البيانات بنجاح.")


if __name__ == "__main__":
    run_migration()
