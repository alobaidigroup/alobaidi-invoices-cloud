# -*- coding: utf-8 -*-
"""
وحدة معالجة قوالب Word (دعم Placeholders + التوافق الخلفي مع الجداول) وتحويل PDF وتسمية الملفات.
"""

import os
import re
import copy
import shutil
import datetime
import subprocess
import docx
from docx.oxml import OxmlElement

from tafqeet import number_to_words_en
from storage import TEMPLATES_REGISTRY


def format_money(val: float) -> str:
    if abs(val - round(val)) < 1e-6:
        return f"{int(round(val)):,}"
    return f"{val:,.2f}"


def sanitize_filename_part(text: str) -> str:
    cleaned = re.sub(r'[\\/*?:"<>|\r\n\t]+', " ", str(text or ""))
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned


def build_invoice_base_filename(
    inv_no, customer_name, visa_note="", summary_items=None, umrah_items=None, transport_items=None
) -> str:
    no_part = sanitize_filename_part(str(inv_no)) or "1000"
    cust_part = sanitize_filename_part(customer_name) or "Customer"

    note_part = sanitize_filename_part(visa_note)
    if not note_part:
        if summary_items:
            note_part = sanitize_filename_part(summary_items[0].get("description", ""))
        elif umrah_items:
            note_part = sanitize_filename_part(umrah_items[0].get("item", ""))
        elif transport_items:
            note_part = sanitize_filename_part(transport_items[0].get("service", ""))

    if note_part:
        return f"{no_part}-{cust_part}-{note_part}"
    return f"{no_part}-{cust_part}"


def ensure_templates_folder(base_dir: str, templates_dir: str):
    os.makedirs(templates_dir, exist_ok=True)
    for entry in TEMPLATES_REGISTRY:
        dst = os.path.join(templates_dir, entry["file"])
        if not os.path.exists(dst):
            src = os.path.join(base_dir, entry["file"])
            if os.path.exists(src):
                shutil.copy2(src, dst)


def detect_template_mode(docx_path: str) -> str:
    try:
        d = docx.Document(docx_path)
        all_text = "\n".join([p.text for p in d.paragraphs])
        for t in d.tables:
            for row in t.rows:
                all_text += "\n" + " ".join(c.text for c in row.cells)
        if "{{UMRAH_TABLE}}" in all_text or "{{TRANSPORT_TABLE}}" in all_text:
            return "detailed"
        if "{{SUMMARY_TABLE}}" in all_text:
            return "summary"
        if len(d.tables) >= 3:
            return "detailed"
        return "summary"
    except Exception:
        return "summary"


def get_available_templates(base_dir: str, templates_dir: str) -> dict:
    ensure_templates_folder(base_dir, templates_dir)
    catalog = {}
    known_files = {e["file"].lower() for e in TEMPLATES_REGISTRY}

    for entry in TEMPLATES_REGISTRY:
        path = os.path.join(templates_dir, entry["file"])
        if os.path.exists(path):
            mode = detect_template_mode(path)
            catalog[entry["label"]] = {
                "id": entry["id"],
                "path": path,
                "mode": mode,
                "prefix": entry["prefix"],
                "start_no": entry["start_no"],
            }

    if os.path.exists(templates_dir):
        for fname in sorted(os.listdir(templates_dir)):
            if fname.lower().endswith(".docx") and not fname.startswith("~$") and fname.lower() not in known_files:
                fpath = os.path.join(templates_dir, fname)
                mode = detect_template_mode(fpath)
                mode_ar = "تفصيلي" if mode == "detailed" else "إجمالي"
                slug = re.sub(r"[^A-Za-z0-9]+", "_", os.path.splitext(fname)[0]).strip("_").lower()
                label = f"{os.path.splitext(fname)[0].replace('_', ' ')} — {mode_ar}"
                catalog[label] = {
                    "id": slug or "custom_tpl",
                    "path": fpath,
                    "mode": mode,
                    "prefix": "INV",
                    "start_no": 1000,
                }
    return catalog


def _replace_placeholders_in_paragraph(paragraph, mapping: dict) -> bool:
    full_text = paragraph.text
    if not full_text or "{{" not in full_text:
        return False

    replaced_any = False
    for run in paragraph.runs:
        r_txt = run.text
        if "{{" in r_txt:
            new_r = r_txt
            for key, val in mapping.items():
                if key in new_r:
                    new_r = new_r.replace(key, str(val))
                    replaced_any = True
            run.text = new_r

    current_full = paragraph.text
    if "{{" in current_full:
        new_full = current_full
        for key, val in mapping.items():
            if key in new_full:
                new_full = new_full.replace(key, str(val))
                replaced_any = True
        if replaced_any and paragraph.runs:
            paragraph.runs[0].text = new_full
            for extra_r in paragraph.runs[1:]:
                extra_r.text = ""
    return replaced_any


def apply_placeholders_everywhere(doc, mapping: dict) -> set:
    found_keys = set()

    def scan_and_replace(p):
        before = p.text
        if "{{" in before:
            for k in mapping:
                if k in before:
                    found_keys.add(k)
            _replace_placeholders_in_paragraph(p, mapping)

    for p in doc.paragraphs:
        scan_and_replace(p)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    scan_and_replace(p)

    for sec in doc.sections:
        for hdr_ftr in (sec.header, sec.footer):
            if hdr_ftr:
                for p in hdr_ftr.paragraphs:
                    scan_and_replace(p)
                for tbl in hdr_ftr.tables:
                    for row in tbl.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                scan_and_replace(p)
    return found_keys


def set_tc_text_keep_style(tc, new_text: str, symbol_suffix: str = ""):
    p_lst = tc.p_lst
    if not p_lst:
        return
    first_p = p_lst[0]
    for extra_p in p_lst[1:]:
        tc.remove(extra_p)

    r_lst = first_p.r_lst
    if not r_lst:
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = new_text + symbol_suffix
        r.append(t)
        first_p.append(r)
        return

    if symbol_suffix and len(r_lst) >= 2:
        r_lst[0].text = new_text
        for mid_r in r_lst[1:-1]:
            mid_r.text = ""
        r_lst[-1].text = symbol_suffix
    else:
        r_lst[0].text = new_text + symbol_suffix
        for extra_r in r_lst[1:]:
            extra_r.text = ""


def append_tafqeet_en_under_table(target_table, grand_total: float):
    """إضافة التفقيط الإنجليزي فقط أسفل جدول الإجمالي إذا لم تكن العلامة {{TAFQEET_EN}} مستخدمة."""
    en_words = number_to_words_en(grand_total)
    tbl_el = target_table._tbl

    p_en = OxmlElement("w:p")
    pPr_en = OxmlElement("w:pPr")
    jc_en = OxmlElement("w:jc")
    jc_en.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "left")
    spacing_en = OxmlElement("w:spacing")
    spacing_en.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}before", "100")
    spacing_en.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}after", "100")
    pPr_en.append(jc_en)
    pPr_en.append(spacing_en)
    p_en.append(pPr_en)

    r_en = OxmlElement("w:r")
    rPr_en = OxmlElement("w:rPr")
    b_en = OxmlElement("w:b")
    color_en = OxmlElement("w:color")
    color_en.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "0F2557")
    sz_en = OxmlElement("w:sz")
    sz_en.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "20")
    rPr_en.append(b_en)
    rPr_en.append(color_en)
    rPr_en.append(sz_en)
    r_en.append(rPr_en)
    t_en = OxmlElement("w:t")
    t_en.text = en_words
    r_en.append(t_en)
    p_en.append(r_en)

    tbl_el.addnext(p_en)


def populate_legacy_header_and_customer(doc, inv_no, inv_date, customer_name, customer_address, used_placeholders: set):
    """توافق خلفي مع القوالب القديمة التي لا تحتوي على Placeholders."""
    if "{{INV_NO}}" not in used_placeholders or "{{DATE}}" not in used_placeholders:
        for p in doc.paragraphs:
            if "NO." in p.text and "{{INV_NO}}" not in used_placeholders:
                for r in p.runs:
                    if "7810" in r.text:
                        r.text = r.text.replace("7810", str(inv_no))
                    elif r.text.strip().isdigit():
                        r.text = str(inv_no)
            elif "DATE" in p.text and "{{DATE}}" not in used_placeholders:
                date_runs = [r for r in p.runs if "[" in r.text or "2026" in r.text or "-" in r.text]
                if date_runs:
                    date_runs[0].text = inv_date
                    for extra in date_runs[1:]:
                        extra.text = ""

    if ("{{CUSTOMER}}" not in used_placeholders or "{{ADDRESS}}" not in used_placeholders) and len(doc.tables) >= 1:
        t0 = doc.tables[0]
        cell0 = t0.cell(0, 0)
        for p in cell0.paragraphs:
            if "[Customer Name]" in p.text and "{{CUSTOMER}}" not in used_placeholders:
                for r in p.runs:
                    if "[Customer Name]" in r.text:
                        r.text = r.text.replace("[Customer Name]", customer_name)
            elif "Address" in p.text and customer_address.strip() and "{{ADDRESS}}" not in used_placeholders:
                if len(p.runs) >= 2:
                    p.runs[-1].text = f" {customer_address.strip()}"
                else:
                    p.runs[0].text = f"Address {customer_address.strip()}"


def check_pdf_converter_status() -> tuple:
    """فحص توفر Microsoft Word أو LibreOffice على الجهاز."""
    if os.name == "nt":
        try:
            import win32com.client  # noqa: F401
            return True, "Microsoft Word (COM)"
        except Exception:
            pass
    if shutil.which("soffice") or shutil.which("libreoffice"):
        return True, "LibreOffice (soffice)"
    return False, "غير متوفر (سيتم حفظ Word فقط)"


def convert_docx_to_pdf(docx_path: str) -> tuple:
    """
    تحويل ملف .docx إلى .pdf بأمان مع إغلاق Word داخل finally.
    يعيد: (pdf_path_or_None, error_message_or_None)
    """
    pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
    last_err = None

    if os.name == "nt":
        word = None
        doc_com = None
        try:
            import win32com.client
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc_com = word.Documents.Open(os.path.abspath(docx_path))
            doc_com.SaveAs(os.path.abspath(pdf_path), FileFormat=17)
            if os.path.exists(pdf_path):
                return pdf_path, None
        except Exception as e:
            last_err = f"فشل التحويل عبر Word: {e}"
        finally:
            try:
                if doc_com is not None:
                    doc_com.Close(False)
            except Exception:
                pass
            try:
                if word is not None:
                    word.Quit()
            except Exception:
                pass

    soffice_bin = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice_bin:
        try:
            creationflags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
            subprocess.run(
                [soffice_bin, "--headless", "--convert-to", "pdf", "--outdir", os.path.dirname(docx_path), docx_path],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=creationflags,
                timeout=25,
            )
            if os.path.exists(pdf_path):
                return pdf_path, None
        except Exception as e:
            last_err = f"فشل التحويل عبر LibreOffice: {e}"

    if not last_err:
        last_err = "لم يتم العثور على Microsoft Word أو LibreOffice على هذا الجهاز."
    return None, last_err


def generate_invoice_documents(
    tpl_cfg: dict,
    output_dir: str,
    inv_no: int,
    inv_date: str,
    customer_name: str,
    customer_address: str,
    visa_note: str,
    summary_items: list,
    umrah_items: list,
    transport_items: list,
    export_pdf: bool = True,
) -> dict:
    template_path = tpl_cfg["path"]
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"ملف القالب غير موجود:\n{template_path}")

    os.makedirs(output_dir, exist_ok=True)
    doc = docx.Document(template_path)

    mode = tpl_cfg["mode"]
    grand_total = 0.0
    umrah_total = 0.0
    transport_total = 0.0
    last_total_table = None

    if mode == "summary":
        grand_total = sum(float(it["amount"]) for it in summary_items)
        if len(doc.tables) >= 2:
            t1 = doc.tables[1]
            last_total_table = t1
            tbl1 = t1._tbl
            trs1 = tbl1.tr_lst

            total_idx = None
            for idx, tr in enumerate(trs1):
                row_txt = "".join(tr.itertext()).upper()
                if "TOTAL" in row_txt and "TOTAL AMOUNT" not in row_txt and total_idx is None:
                    total_idx = idx
                elif "TOTAL AMOUNT" in row_txt and total_idx is None:
                    total_idx = idx

            sample_tr = copy.deepcopy(trs1[1])
            first_summary_tr = trs1[total_idx if total_idx is not None else len(trs1) - 1]
            end_remove = total_idx if total_idx is not None else len(trs1)
            for old_tr in trs1[1:end_remove]:
                tbl1.remove(old_tr)

            items_to_insert = summary_items if summary_items else [{"description": "-", "amount": 0.0}]
            for i, it in enumerate(items_to_insert, start=1):
                new_tr = copy.deepcopy(sample_tr)
                tcs = new_tr.tc_lst
                amt = float(it["amount"])
                if len(tcs) >= 3:
                    set_tc_text_keep_style(tcs[0], str(i) if summary_items else "-")
                    set_tc_text_keep_style(tcs[1], str(it["description"]))
                    set_tc_text_keep_style(tcs[2], f"{format_money(amt)} ", "⃁")
                first_summary_tr.addprevious(new_tr)

            for tr in tbl1.tr_lst:
                row_txt = "".join(tr.itertext()).upper()
                if "TOTAL AMOUNT" in row_txt:
                    set_tc_text_keep_style(tr.tc_lst[-1], f"SAR {format_money(grand_total)}")
                elif "TOTAL" in row_txt:
                    set_tc_text_keep_style(tr.tc_lst[-1], f"{format_money(grand_total)} ", "⃁")
    else:
        row_counter = 1
        if len(doc.tables) >= 2:
            t1 = doc.tables[1]
            last_total_table = t1
            tbl1 = t1._tbl
            trs1 = tbl1.tr_lst
            sample_tr1 = copy.deepcopy(trs1[1])
            total_tr1 = trs1[-1]

            for old_tr in trs1[1:-1]:
                tbl1.remove(old_tr)

            u_insert = umrah_items if umrah_items else [{"item": "-", "type": "-", "pax": 0, "price": 0.0}]
            for item in u_insert:
                new_tr = copy.deepcopy(sample_tr1)
                tcs = new_tr.tc_lst
                pax = float(item["pax"])
                price = float(item["price"])
                amount = pax * price
                umrah_total += amount

                pax_str = str(int(pax)) if pax == int(pax) else f"{pax:g}"
                set_tc_text_keep_style(tcs[0], str(row_counter) if umrah_items else "-")
                set_tc_text_keep_style(tcs[1], str(item["item"]))
                set_tc_text_keep_style(tcs[2], str(item["type"]))
                set_tc_text_keep_style(tcs[3], pax_str if umrah_items else "-")
                set_tc_text_keep_style(tcs[4], f"{format_money(price)} ", "⃁")
                set_tc_text_keep_style(tcs[5], f"{format_money(amount)} ", "⃁")

                total_tr1.addprevious(new_tr)
                if umrah_items:
                    row_counter += 1

            set_tc_text_keep_style(total_tr1.tc_lst[-1], f"{format_money(umrah_total)} ", "⃁")

        if len(doc.tables) >= 3:
            t2 = doc.tables[2]
            last_total_table = t2
            tbl2 = t2._tbl
            trs2 = tbl2.tr_lst
            sample_tr2 = copy.deepcopy(trs2[1])
            grand_total_tr = trs2[-1]

            for old_tr in trs2[1:-1]:
                tbl2.remove(old_tr)

            t_insert = transport_items if transport_items else [{"service": "-", "vehicle": "-", "qty": 0, "price": 0.0}]
            for item in t_insert:
                new_tr = copy.deepcopy(sample_tr2)
                tcs = new_tr.tc_lst
                qty = float(item.get("qty", 1))
                price = float(item["price"])
                amount = qty * price
                transport_total += amount

                service_label = str(item["service"])
                if qty > 1:
                    qty_str = str(int(qty)) if qty == int(qty) else f"{qty:g}"
                    service_label = f"{service_label} (x{qty_str})"

                set_tc_text_keep_style(tcs[0], str(row_counter) if transport_items else "-")
                set_tc_text_keep_style(tcs[1], service_label)
                set_tc_text_keep_style(tcs[2], str(item["vehicle"]))
                if len(tcs) >= 6:
                    qty_s = str(int(qty)) if qty == int(qty) else f"{qty:g}"
                    set_tc_text_keep_style(tcs[3], qty_s if transport_items else "-")
                    set_tc_text_keep_style(tcs[4], f"{format_money(price)} ", "⃁")
                    set_tc_text_keep_style(tcs[5], f"{format_money(amount)} ", "⃁")
                else:
                    set_tc_text_keep_style(tcs[3], f"{format_money(price)} ", "⃁")
                    set_tc_text_keep_style(tcs[4], f"{format_money(amount)} ", "⃁")

                grand_total_tr.addprevious(new_tr)
                if transport_items:
                    row_counter += 1

            grand_total = umrah_total + transport_total
            set_tc_text_keep_style(grand_total_tr.tc_lst[-1], f"SAR {format_money(grand_total)}")
        else:
            grand_total = umrah_total

    en_tafqeet = number_to_words_en(grand_total)
    placeholders_map = {
        "{{INV_NO}}": str(inv_no),
        "{{DATE}}": str(inv_date),
        "{{CUSTOMER}}": str(customer_name),
        "{{ADDRESS}}": str(customer_address),
        "{{VISA_NOTE}}": str(visa_note or ""),
        "{{UMRAH_TOTAL}}": format_money(umrah_total),
        "{{TRANSPORT_TOTAL}}": format_money(transport_total),
        "{{TOTAL}}": format_money(grand_total),
        "{{GRAND_TOTAL}}": f"SAR {format_money(grand_total)}",
        "{{TAFQEET_EN}}": en_tafqeet,
    }

    used_placeholders = apply_placeholders_everywhere(doc, placeholders_map)
    populate_legacy_header_and_customer(
        doc, inv_no, inv_date, customer_name, customer_address, used_placeholders
    )

    if "{{TAFQEET_EN}}" not in used_placeholders and last_total_table is not None:
        append_tafqeet_en_under_table(last_total_table, grand_total)

    base_filename = build_invoice_base_filename(
        inv_no, customer_name, visa_note, summary_items, umrah_items, transport_items
    )
    docx_out_path = os.path.join(output_dir, f"{base_filename}.docx")
    doc.save(docx_out_path)

    pdf_out_path = None
    pdf_err = None
    if export_pdf:
        pdf_out_path, pdf_err = convert_docx_to_pdf(docx_out_path)

    return {
        "docx_path": docx_out_path,
        "pdf_path": pdf_out_path,
        "pdf_error": pdf_err,
        "grand_total": grand_total,
        "base_filename": base_filename,
    }


def _extract_cell_text(tc) -> str:
    return "".join(tc.itertext()).strip()


def _parse_num_from_cell(tc) -> float:
    txt = _extract_cell_text(tc).replace(",", "").replace("⃁", "").replace("SAR", "").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", txt)
    if not m:
        return 0.0
    try:
        return float(m.group(0))
    except ValueError:
        return 0.0


def parse_invoice_from_docx(docx_path: str) -> dict:
    if not os.path.exists(docx_path):
        raise FileNotFoundError(f"ملف الفاتورة غير موجود:\n{docx_path}")

    doc = docx.Document(docx_path)
    inv_no = ""
    inv_date = datetime.date.today().strftime("%d-%m-%Y")
    customer = ""
    address = "MAKKAH"
    visa_note = ""

    bname = os.path.splitext(os.path.basename(docx_path))[0]
    bparts = bname.split("-", 2)
    if len(bparts) == 3:
        visa_note = bparts[2].strip()

    for p in doc.paragraphs:
        txt = p.text.strip()
        if "NO." in txt.upper():
            m = re.search(r"(\d+)", txt)
            if m:
                inv_no = m.group(1)
        elif "DATE" in txt.upper():
            m = re.search(r"(\d{2}[-/]\d{2}[-/]\d{4}|\d{4}[-/]\d{2}[-/]\d{2})", txt)
            if m:
                inv_date = m.group(1)

    if len(doc.tables) >= 1:
        cell0 = doc.tables[0].cell(0, 0)
        for p in cell0.paragraphs:
            ptxt = p.text.strip()
            low = ptxt.lower()
            if low.startswith("to") or low.startswith("customer"):
                parts = ptxt.split(":", 1)
                if len(parts) == 2 and parts[1].strip():
                    customer = parts[1].strip()
                else:
                    customer = re.sub(r"^(to|customer)\s*:?\s*", "", ptxt, flags=re.IGNORECASE).strip()
            elif low.startswith("address"):
                parts = re.split(r"address\s*:?", ptxt, flags=re.IGNORECASE)
                if len(parts) > 1 and parts[-1].strip():
                    address = parts[-1].strip()

    mode = detect_template_mode(docx_path)
    summary_items = []
    umrah_items = []
    transport_items = []

    if mode == "summary":
        if len(doc.tables) >= 2:
            trs = doc.tables[1]._tbl.tr_lst
            for tr in trs[1:]:
                row_txt = "".join(tr.itertext()).upper()
                if "TOTAL" in row_txt:
                    break
                tcs = tr.tc_lst
                if len(tcs) >= 3:
                    desc = _extract_cell_text(tcs[1])
                    amt = _parse_num_from_cell(tcs[2])
                    if desc and desc != "-":
                        summary_items.append({"description": desc, "amount": amt})
    else:
        if len(doc.tables) >= 2:
            trs1 = doc.tables[1]._tbl.tr_lst
            for tr in trs1[1:-1]:
                tcs = tr.tc_lst
                if len(tcs) >= 6:
                    item_name = _extract_cell_text(tcs[1])
                    v_type = _extract_cell_text(tcs[2])
                    pax = _parse_num_from_cell(tcs[3])
                    price = _parse_num_from_cell(tcs[4])
                    amount = pax * price if (pax and price) else _parse_num_from_cell(tcs[5])
                    if item_name and item_name != "-":
                        umrah_items.append({
                            "item": item_name,
                            "type": v_type or "VISA",
                            "pax": pax if pax > 0 else 1.0,
                            "price": price,
                            "amount": amount,
                        })

        if len(doc.tables) >= 3:
            trs2 = doc.tables[2]._tbl.tr_lst
            for tr in trs2[1:-1]:
                tcs = tr.tc_lst
                if len(tcs) >= 5:
                    srv_raw = _extract_cell_text(tcs[1])
                    vehicle = _extract_cell_text(tcs[2])
                    qty = 1.0
                    m_qty = re.search(r"\(x(\d+(?:\.\d+)?)\)\s*$", srv_raw, flags=re.IGNORECASE)
                    if m_qty:
                        qty = float(m_qty.group(1))
                        srv_clean = re.sub(r"\s*\(x\d+(?:\.\d+)?\)\s*$", "", srv_raw, flags=re.IGNORECASE).strip()
                    else:
                        srv_clean = srv_raw
                        if len(tcs) >= 6:
                            q_cell = _parse_num_from_cell(tcs[3])
                            if q_cell > 0:
                                qty = q_cell

                    if len(tcs) >= 6:
                        price = _parse_num_from_cell(tcs[4])
                        amt_cell = _parse_num_from_cell(tcs[5])
                    else:
                        price = _parse_num_from_cell(tcs[3])
                        amt_cell = _parse_num_from_cell(tcs[4])

                    amount = qty * price if (qty and price) else amt_cell
                    if srv_clean and srv_clean != "-":
                        transport_items.append({
                            "service": srv_clean,
                            "vehicle": vehicle or "BUS",
                            "qty": qty if qty > 0 else 1.0,
                            "price": price,
                            "amount": amount,
                        })

    return {
        "mode": mode,
        "inv_no": inv_no,
        "inv_date": inv_date,
        "customer": customer,
        "address": address,
        "visa_note": visa_note,
        "summary_items": summary_items,
        "umrah_items": umrah_items,
        "transport_items": transport_items,
    }
