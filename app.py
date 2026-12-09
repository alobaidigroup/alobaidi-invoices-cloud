# -*- coding: utf-8 -*-
import os
import hmac
import json
import base64
import hashlib
import datetime
from typing import List, Optional

from fastapi import FastAPI, Request, Form, HTTPException
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from tafqeet import number_to_words_en
from db_cloud import CloudDatabase
from storage import DEFAULT_LISTS
from doc_engine import (
    format_money,
    build_invoice_base_filename,
    get_available_templates,
    generate_invoice_documents,
    check_pdf_converter_status,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(BASE_DIR, "Templates")
SAVED_DIR = os.path.join(BASE_DIR, "Saved_Invoices")
os.makedirs(TEMPLATES_DIR, exist_ok=True)
os.makedirs(SAVED_DIR, exist_ok=True)

SECRET_KEY = os.getenv("APP_SECRET_KEY", "alobaidi-cloud-secret-change-in-prod")
db = CloudDatabase(BASE_DIR)
TEMPLATES_CATALOG = get_available_templates(BASE_DIR, TEMPLATES_DIR)

app = FastAPI(title="نظام الفواتير السحابي — مجموعة محمد العبيدي")
if os.path.isdir(SAVED_DIR):
    app.mount("/files", StaticFiles(directory=SAVED_DIR), name="files")


def _find_template_by_id(template_id: str):
    for label, cfg in TEMPLATES_CATALOG.items():
        if cfg["id"] == template_id:
            item = dict(cfg)
            item["label"] = label
            return item
    return None


def sign_session(payload: str) -> str:
    encoded_payload = base64.urlsafe_b64encode(payload.encode("utf-8")).decode("ascii")
    sig = hmac.new(SECRET_KEY.encode("utf-8"), encoded_payload.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{encoded_payload}|{sig}"


def verify_session(token: Optional[str]):
    if not token or "|" not in token:
        return None
    parts = token.rsplit("|", 1)
    if len(parts) != 2:
        return None
    encoded_payload, sig = parts
    expected = hmac.new(SECRET_KEY.encode("utf-8"), encoded_payload.encode("ascii"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(sig, expected):
        return None
    try:
        padded = encoded_payload + "=" * (-len(encoded_payload) % 4)
        payload = base64.urlsafe_b64decode(padded.encode("ascii")).decode("utf-8")
    except Exception:
        payload = encoded_payload
    user_parts = payload.split("::", 2)
    if len(user_parts) != 3:
        return None
    return {"username": user_parts[0], "full_name": user_parts[1], "role": user_parts[2]}


def get_current_user(request: Request):
    return verify_session(request.cookies.get("session_token"))


def _safe_json_for_script(obj) -> str:
    return json.dumps(obj, ensure_ascii=True).replace("</", "<\/")


class InvoiceCreatePayload(BaseModel):
    record_id: Optional[int] = None
    template_id: str
    inv_no: int
    inv_date: str
    customer: str
    address: str = "MAKKAH"
    visa_note: str = ""
    summary_items: List[dict] = []
    umrah_items: List[dict] = []
    transport_items: List[dict] = []
    force_duplicate: bool = False


class UserCreatePayload(BaseModel):
    username: str
    full_name: str
    password: str
    role: str = "accountant"


class ClientUpsertPayload(BaseModel):
    name: str
    address: str = "MAKKAH"


class ItemAddPayload(BaseModel):
    category: str  # "summary" | "umrah" | "transport"
    value: str


LOGIN_HTML = """<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>دخول المحاسبين — نظام الفواتير السحابي</title>
<style>
  body { font-family: Tahoma, Arial, sans-serif; background: #eef2f7; display:flex; align-items:center; justify-content:center; height:100vh; margin:0; }
  .card { background:#fff; padding:32px; border-radius:12px; width:360px; box-shadow:0 8px 24px rgba(15,37,87,.08); border-top:5px solid #0f2557; }
  h2 { margin:0 0 8px; color:#0f2557; font-size:20px; }
  p { margin:0 0 20px; color:#64748b; font-size:13px; }
  label { display:block; font-size:13px; font-weight:bold; margin-bottom:6px; color:#1e293b; }
  input { width:100%; box-sizing:border-box; padding:10px; border:1px solid #cbd5e1; border-radius:8px; margin-bottom:14px; font-size:14px; }
  button { width:100%; padding:11px; background:#0f2557; color:#fff; border:0; border-radius:8px; font-size:15px; font-weight:bold; cursor:pointer; }
  button:hover { background:#1e3a8a; }
  .err { background:#fee2e2; color:#991b1b; padding:10px; border-radius:8px; margin-bottom:14px; font-size:13px; }
</style>
</head>
<body>
  <form class="card" method="post" action="/login">
    <h2>تسجيل دخول المحاسبين</h2>
    <p>مجموعة محمد العبيدي — النظام الموحد للفواتير</p>
    {%ERR%}
    <label>اسم المستخدم</label>
    <input type="text" name="username" required placeholder="مثال: admin أو acc1" />
    <label>كلمة المرور</label>
    <input type="password" name="password" required placeholder="••••••••" />
    <button type="submit">دخول إلى النظام</button>
  </form>
</body>
</html>"""


DASHBOARD_HTML = """<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>نظام الفواتير السحابي — مجموعة محمد العبيدي</title>
<style>
  body { font-family: Tahoma, Arial, sans-serif; background:#eef2f7; margin:0; color:#0f172a; }
  header { background:#0f2557; color:#fff; padding:14px 24px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; }
  header h1 { margin:0; font-size:18px; }
  .user-bar { display:flex; align-items:center; gap:12px; font-size:13px; }
  .btn { border:0; border-radius:7px; padding:7px 12px; cursor:pointer; font-weight:bold; font-size:12px; text-decoration:none; display:inline-block; }
  .btn-primary { background:#0f2557; color:#fff; }
  .btn-teal { background:#0d9488; color:#fff; }
  .btn-amber { background:#d97706; color:#fff; }
  .btn-danger { background:#dc2626; color:#fff; }
  .btn-cyan { background:#0284c7; color:#fff; }
  .btn-light { background:#f1f5f9; color:#0f172a; }
  .container { max-width:1360px; margin:18px auto; padding:0 16px; }
  .stats { display:grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap:12px; margin-bottom:14px; }
  .stat-card { background:#fff; border:1px solid #cbd5e1; border-radius:10px; padding:12px 16px; }
  .stat-title { font-size:12px; color:#64748b; font-weight:bold; }
  .stat-val { font-size:17px; color:#0f2557; font-weight:bold; margin-top:4px; }
  .grid { display:grid; grid-template-columns: 1.2fr 1fr; gap:16px; }
  @media (max-width: 960px) { .grid { grid-template-columns: 1fr; } }
  .card { background:#fff; border:1px solid #cbd5e1; border-radius:10px; padding:16px; margin-bottom:14px; }
  .card h3 { margin:0 0 12px; color:#0f2557; font-size:15px; border-bottom:1px solid #e2e8f0; padding-bottom:8px; }
  .row { display:grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap:10px; margin-bottom:10px; }
  label { display:block; font-size:12px; font-weight:bold; color:#475569; margin-bottom:4px; }
  input, select { width:100%; box-sizing:border-box; padding:8px 10px; border:1px solid #cbd5e1; border-radius:6px; font-size:13px; }
  table { width:100%; border-collapse:collapse; margin-top:8px; font-size:13px; }
  th, td { border:1px solid #e2e8f0; padding:8px; text-align:right; }
  th { background:#0f2557; color:#fff; }
  .total-box { background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:12px; margin-top:10px; }
  .total-num { font-size:18px; font-weight:bold; color:#0f2557; }
  .tafqeet { font-size:12px; color:#0d9488; font-weight:bold; margin-top:4px; }
  .badge { background:#e0f2fe; color:#0369a1; padding:2px 8px; border-radius:99px; font-size:11px; }
  .file-links { display:flex; gap:6px; flex-wrap:wrap; margin-top:4px; }
  .hint { font-size:11px; color:#64748b; margin-top:4px; }
</style>
</head>
<body>
<header>
  <div>
    <h1>نظام الفواتير الموحد أونلاين — مجموعة محمد العبيدي</h1>
    <div style="font-size:11px;color:#cbd5e1;margin-top:2px;">محرك PDF: {{PDF_ENGINE}}</div>
  </div>
  <div class="user-bar">
    <span>المحاسب: <strong>{{FULL_NAME}}</strong></span>
    <button class="btn btn-teal" onclick="loadMetaAndInvoices()">تحديث البيانات</button>
    <a class="btn btn-light" href="/logout">خروج</a>
  </div>
</header>

<div class="container">
  <div class="stats">
    <div class="stat-card"><div class="stat-title">فواتير اليوم</div><div class="stat-val" id="statToday">0 (0.00 SAR)</div></div>
    <div class="stat-card"><div class="stat-title">فواتير الشهر الحالي</div><div class="stat-val" id="statMonth">0 (0.00 SAR)</div></div>
    <div class="stat-card"><div class="stat-title">إجمالي الأرشيف الموحد</div><div class="stat-val" id="statAll">0 فاتورة (0.00 SAR)</div></div>
  </div>

  <div class="grid">
    <div>
      <div class="card">
        <h3 id="formTitle">إصدار فاتورة جديدة (مشتركة لجميع الفروع)</h3>
        <input type="hidden" id="record_id" value="" />
        <div class="row">
          <div>
            <label>النموذج / الشركة</label>
            <select id="template_id" onchange="onTemplateChange()">{{TEMPLATE_OPTIONS}}</select>
          </div>
          <div>
            <label>رقم الفاتورة الموحد</label>
            <input type="number" id="inv_no" />
          </div>
          <div>
            <label>التاريخ</label>
            <input type="text" id="inv_date" value="{{TODAY}}" />
          </div>
        </div>
        <div class="row">
          <div>
            <label>اسم العميل</label>
            <input type="text" id="customer" list="clients_datalist" placeholder="اكتب أو اختر عميلاً" oninput="autoFillAddress()" />
            <datalist id="clients_datalist">{{CLIENT_OPTIONS}}</datalist>
          </div>
          <div>
            <label>الدولة / العنوان</label>
            <input type="text" id="address" value="MAKKAH" />
          </div>
          <div>
            <label>شرح الفيزا / مرجع الملف</label>
            <input type="text" id="visa_note" placeholder="اختياري" />
          </div>
        </div>
      </div>

      <div class="card" id="summarySection">
        <h3>بنود الفاتورة الإجمالية</h3>
        <div class="row">
          <div>
            <label>الشرح / البيان (صنف جاهز أو مخصص)</label>
            <input type="text" id="s_desc" list="summary_datalist" placeholder="مثال: قيمة خدمات عمرة ونقل" />
            <datalist id="summary_datalist">{{SUMMARY_OPTIONS}}</datalist>
          </div>
          <div>
            <label>المبلغ (SAR)</label>
            <input type="number" step="0.01" id="s_amt" />
          </div>
          <div style="display:flex;align-items:flex-end;">
            <button class="btn btn-teal" onclick="addSummaryRow()">+ إضافة بند</button>
          </div>
        </div>
        <table>
          <thead><tr><th>البيان</th><th>المبلغ (SAR)</th><th>حذف</th></tr></thead>
          <tbody id="s_tbody"></tbody>
        </table>
      </div>

      <div class="card" id="detailedSection" style="display:none;">
        <h3>خدمات العمرة (Umrah SERVICES)</h3>
        <div class="row">
          <div>
            <label>Item / الصنف</label>
            <input type="text" id="u_item" list="umrah_datalist" placeholder="اختر أو اكتب صنف العمرة" />
            <datalist id="umrah_datalist">{{UMRAH_OPTIONS}}</datalist>
          </div>
          <div><label>TYPE</label><input type="text" id="u_type" value="VISA" /></div>
          <div><label>PAX</label><input type="number" step="any" id="u_pax" value="1" /></div>
          <div><label>PRICE</label><input type="number" step="any" id="u_price" /></div>
          <div style="display:flex;align-items:flex-end;"><button class="btn btn-teal" onclick="addUmrahRow()">+ عمرة</button></div>
        </div>
        <table>
          <thead><tr><th>Item</th><th>TYPE</th><th>PAX</th><th>PRICE</th><th>AMOUNT</th><th>حذف</th></tr></thead>
          <tbody id="u_tbody"></tbody>
        </table>

        <h3 style="margin-top:16px;">خدمات النقل (TRANSPORTATION)</h3>
        <div class="row">
          <div>
            <label>SERVICE / خط النقل</label>
            <input type="text" id="t_service" list="transport_datalist" placeholder="اختر أو اكتب خدمة النقل" />
            <datalist id="transport_datalist">{{TRANSPORT_OPTIONS}}</datalist>
          </div>
          <div><label>VEHICLE</label><input type="text" id="t_vehicle" value="BUS" /></div>
          <div><label>QTY</label><input type="number" step="any" id="t_qty" value="1" /></div>
          <div><label>PRICE</label><input type="number" step="any" id="t_price" /></div>
          <div style="display:flex;align-items:flex-end;"><button class="btn btn-teal" onclick="addTransportRow()">+ نقل</button></div>
        </div>
        <table>
          <thead><tr><th>SERVICE</th><th>VEHICLE</th><th>QTY</th><th>PRICE</th><th>AMOUNT</th><th>حذف</th></tr></thead>
          <tbody id="t_tbody"></tbody>
        </table>
      </div>

      <div class="card">
        <div class="total-box">
          <div class="total-num" id="grandTotalText">الإجمالي: 0.00 SAR</div>
          <div class="tafqeet" id="tafqeetText">Only Zero Saudi Riyals.</div>
        </div>
        <div style="margin-top:12px;display:flex;gap:8px;flex-wrap:wrap;">
          <button class="btn btn-primary" onclick="saveInvoice(false)">حفظ وتوليد الفاتورة (Word / PDF)</button>
          <button class="btn btn-light" onclick="resetForm()">فاتورة جديدة</button>
        </div>
      </div>

      <div class="card">
        <h3>إدارة العملاء والأصناف الجاهزة</h3>
        <div class="row">
          <div>
            <label>اسم العميل</label>
            <input type="text" id="m_client_name" placeholder="اسم الشركة أو العميل" />
          </div>
          <div>
            <label>الدولة / العنوان</label>
            <input type="text" id="m_client_addr" value="MAKKAH" />
          </div>
          <div style="display:flex;align-items:flex-end;">
            <button class="btn btn-teal" onclick="saveClientItem()">حفظ / تحديث عميل</button>
          </div>
        </div>
        <div class="hint">يتم حفظ العميل تلقائياً عند إصدار فاتورة أيضاً، ويمكن إضافته أو تعديل عنوانه من هنا.</div>

        <hr style="border:0;border-top:1px solid #e2e8f0;margin:14px 0;" />

        <div class="row">
          <div>
            <label>تصنيف الصنف الجاهز</label>
            <select id="m_item_cat">
              <option value="summary">بنود الفاتورة الإجمالية</option>
              <option value="umrah">خدمات العمرة (Item)</option>
              <option value="transport">خدمات النقل (SERVICE)</option>
            </select>
          </div>
          <div>
            <label>اسم الصنف / البيان الجديد</label>
            <input type="text" id="m_item_val" placeholder="مثال: نقل مكة - المدينة" />
          </div>
          <div style="display:flex;align-items:flex-end;">
            <button class="btn btn-primary" onclick="addCatalogItem()">+ إضافة صنف للقائمة</button>
          </div>
        </div>
      </div>

      {{ADMIN_PANEL}}
    </div>

    <div class="card">
      <h3>الأرشيف المركزي المباشر (جميع المحاسبين)</h3>
      <div class="row">
        <div><input type="text" id="searchInput" placeholder="بحث برقم الفاتورة أو العميل أو المحاسب" oninput="renderInvoices()" /></div>
      </div>
      <div style="overflow-x:auto;">
        <table>
          <thead>
            <tr>
              <th>رقم</th>
              <th>العميل</th>
              <th>الإجمالي</th>
              <th>المحاسب</th>
              <th>الملفات والإجراءات</th>
            </tr>
          </thead>
          <tbody id="inv_tbody"></tbody>
        </table>
      </div>
    </div>
  </div>
</div>

<script>
const TEMPLATES = {{TEMPLATES_JSON}} || [];
const CLIENTS_MAP = {{CLIENTS_MAP_JSON}} || {};
const TODAY_STR = "{{TODAY}}";
let summaryRows = [];
let umrahRows = [];
let transportRows = [];
let allInvoices = [];

function autoFillAddress() {
  const c = document.getElementById('customer').value.trim();
  if (CLIENTS_MAP[c]) {
    document.getElementById('address').value = CLIENTS_MAP[c];
  }
}

function currentMode() {
  const sel = document.getElementById('template_id');
  if (!sel || !sel.value) return 'summary';
  const tpl = TEMPLATES.find(t => t.id === sel.value);
  return tpl ? tpl.mode : 'summary';
}

function onTemplateChange() {
  const mode = currentMode();
  document.getElementById('summarySection').style.display = mode === 'summary' ? 'block' : 'none';
  document.getElementById('detailedSection').style.display = mode === 'detailed' ? 'block' : 'none';
  recalcTotal();
}

function addSummaryRow() {
  const desc = document.getElementById('s_desc').value.trim();
  const amt = parseFloat(document.getElementById('s_amt').value);
  if (!desc || isNaN(amt)) return alert('أدخل البيان والمبلغ بشكل صحيح');
  summaryRows.push({ description: desc, amount: amt });
  document.getElementById('s_desc').value = '';
  document.getElementById('s_amt').value = '';
  renderSummary();
}

function renderSummary() {
  const tb = document.getElementById('s_tbody');
  tb.innerHTML = summaryRows.map((r, i) => `
    <tr>
      <td>${r.description}</td>
      <td>${Number(r.amount).toFixed(2)}</td>
      <td><button class="btn btn-danger" onclick="summaryRows.splice(${i},1);renderSummary()">×</button></td>
    </tr>
  `).join('');
  recalcTotal();
}

function addUmrahRow() {
  const item = document.getElementById('u_item').value.trim();
  const type = document.getElementById('u_type').value.trim() || 'VISA';
  const pax = parseFloat(document.getElementById('u_pax').value);
  const price = parseFloat(document.getElementById('u_price').value);
  if (!item || isNaN(pax) || isNaN(price)) return alert('أكمل بيانات خدمة العمرة');
  umrahRows.push({ item, type, pax, price, amount: pax * price });
  document.getElementById('u_item').value = '';
  document.getElementById('u_price').value = '';
  renderUmrah();
}

function renderUmrah() {
  document.getElementById('u_tbody').innerHTML = umrahRows.map((r, i) => `
    <tr>
      <td>${r.item}</td><td>${r.type}</td><td>${r.pax}</td><td>${Number(r.price).toFixed(2)}</td><td>${Number(r.amount).toFixed(2)}</td>
      <td><button class="btn btn-danger" onclick="umrahRows.splice(${i},1);renderUmrah()">×</button></td>
    </tr>
  `).join('');
  recalcTotal();
}

function addTransportRow() {
  const service = document.getElementById('t_service').value.trim();
  const vehicle = document.getElementById('t_vehicle').value.trim() || 'BUS';
  const qty = parseFloat(document.getElementById('t_qty').value);
  const price = parseFloat(document.getElementById('t_price').value);
  if (!service || isNaN(qty) || isNaN(price)) return alert('أكمل بيانات خدمة النقل');
  transportRows.push({ service, vehicle, qty, price, amount: qty * price });
  document.getElementById('t_service').value = '';
  document.getElementById('t_price').value = '';
  renderTransport();
}

function renderTransport() {
  document.getElementById('t_tbody').innerHTML = transportRows.map((r, i) => `
    <tr>
      <td>${r.service}</td><td>${r.vehicle}</td><td>${r.qty}</td><td>${Number(r.price).toFixed(2)}</td><td>${Number(r.amount).toFixed(2)}</td>
      <td><button class="btn btn-danger" onclick="transportRows.splice(${i},1);renderTransport()">×</button></td>
    </tr>
  `).join('');
  recalcTotal();
}

function fallbackWords(amount) {
  const num = Number(amount || 0);
  return `Total: ${num.toFixed(2)} SAR`;
}

async function recalcTotal() {
  let total = 0;
  if (currentMode() === 'summary') {
    total = summaryRows.reduce((acc, r) => acc + Number(r.amount || 0), 0);
  } else {
    total = umrahRows.reduce((acc, r) => acc + Number(r.amount || 0), 0) +
            transportRows.reduce((acc, r) => acc + Number(r.amount || 0), 0);
  }
  document.getElementById('grandTotalText').innerText = `الإجمالي: ${total.toFixed(2)} SAR`;
  try {
    const res = await fetch(`/api/tafqeet?amount=${encodeURIComponent(total)}`);
    if (res.ok) {
      const data = await res.json();
      document.getElementById('tafqeetText').innerText = data.words || fallbackWords(total);
      return;
    }
  } catch (e) {}
  document.getElementById('tafqeetText').innerText = fallbackWords(total);
}

function fileUrl(pathStr) {
  if (!pathStr) return '';
  const norm = pathStr.replace(/\\/g, '/').replace(/\/g, '/');
  const idx = norm.lastIndexOf('/Saved_Invoices/');
  if (idx !== -1) return '/files/' + encodeURIComponent(norm.slice(idx + '/Saved_Invoices/'.length));
  const base = norm.split('/').pop();
  return base ? '/files/' + encodeURIComponent(base) : '';
}

function updateStats() {
  const monthSuffix = TODAY_STR.slice(2);
  let tCnt = 0, tSum = 0, mCnt = 0, mSum = 0, allSum = 0;
  for (const r of allInvoices) {
    const val = Number(r.grand_total || 0);
    allSum += val;
    if (r.inv_date === TODAY_STR) { tCnt++; tSum += val; }
    if ((r.inv_date || '').endsWith(monthSuffix)) { mCnt++; mSum += val; }
  }
  document.getElementById('statToday').innerText = `${tCnt} (${tSum.toFixed(2)} SAR)`;
  document.getElementById('statMonth').innerText = `${mCnt} (${mSum.toFixed(2)} SAR)`;
  document.getElementById('statAll').innerText = `${allInvoices.length} فاتورة (${allSum.toFixed(2)} SAR)`;
}

async function loadMetaAndInvoices() {
  try {
    const [nextRes, invRes] = await Promise.all([
      fetch('/api/next-number'),
      fetch('/api/invoices')
    ]);
    if (nextRes.ok) {
      const nextData = await nextRes.json();
      const invNoEl = document.getElementById('inv_no');
      if (!document.getElementById('record_id').value && invNoEl && !invNoEl.value) {
        invNoEl.value = nextData.next_no;
      }
    }
    if (invRes.ok) {
      allInvoices = await invRes.json();
      updateStats();
      renderInvoices();
    }
  } catch (e) {}
}

function renderInvoices() {
  const q = document.getElementById('searchInput').value.trim().toLowerCase();
  const rows = allInvoices.filter(r =>
    !q ||
    String(r.inv_no).includes(q) ||
    (r.customer || '').toLowerCase().includes(q) ||
    (r.updated_by || r.created_by || '').toLowerCase().includes(q)
  );
  document.getElementById('inv_tbody').innerHTML = rows.map(r => {
    const docxLink = fileUrl(r.docx_path);
    const pdfLink = fileUrl(r.pdf_path);
    return `
      <tr>
        <td><strong>#${r.inv_no}</strong><br><span style="font-size:11px;color:#64748b">${r.inv_date}</span></td>
        <td>${r.customer}<br><span class="badge">${(r.template_label || '').split('—')[0]}</span></td>
        <td>${Number(r.grand_total).toFixed(2)} SAR</td>
        <td>${r.updated_by || r.created_by || '-'}</td>
        <td>
          <div class="file-links">
            <button class="btn btn-amber" onclick="editInvoice(${r.id})">تعديل</button>
            ${docxLink ? `<a class="btn btn-cyan" href="${docxLink}" target="_blank">DOCX</a>` : ''}
            ${pdfLink ? `<a class="btn btn-teal" href="${pdfLink}" target="_blank">PDF</a>` : ''}
          </div>
        </td>
      </tr>
    `;
  }).join('');
}

async function editInvoice(id) {
  const res = await fetch(`/api/invoices/${id}`);
  if (!res.ok) return;
  const r = await res.json();
  document.getElementById('record_id').value = r.id;
  document.getElementById('formTitle').innerText = `تعديل الفاتورة رقم #${r.inv_no}`;
  document.getElementById('template_id').value = r.template_id;
  document.getElementById('inv_no').value = r.inv_no;
  document.getElementById('inv_date').value = r.inv_date;
  document.getElementById('customer').value = r.customer;
  document.getElementById('address').value = r.address || 'MAKKAH';
  document.getElementById('visa_note').value = r.visa_note || '';
  summaryRows = (r.items && r.items.summary_items) || [];
  umrahRows = (r.items && r.items.umrah_items) || [];
  transportRows = (r.items && r.items.transport_items) || [];
  onTemplateChange();
  renderSummary();
  renderUmrah();
  renderTransport();
}

function resetForm() {
  document.getElementById('record_id').value = '';
  document.getElementById('inv_no').value = '';
  document.getElementById('formTitle').innerText = 'إصدار فاتورة جديدة (مشتركة لجميع الفروع)';
  document.getElementById('customer').value = '';
  document.getElementById('visa_note').value = '';
  summaryRows = []; umrahRows = []; transportRows = [];
  renderSummary(); renderUmrah(); renderTransport();
  loadMetaAndInvoices();
}

async function saveInvoice(forceDup) {
  const payload = {
    record_id: document.getElementById('record_id').value ? parseInt(document.getElementById('record_id').value) : null,
    template_id: document.getElementById('template_id').value,
    inv_no: parseInt(document.getElementById('inv_no').value),
    inv_date: document.getElementById('inv_date').value.trim(),
    customer: document.getElementById('customer').value.trim(),
    address: document.getElementById('address').value.trim() || 'MAKKAH',
    visa_note: document.getElementById('visa_note').value.trim(),
    summary_items: summaryRows,
    umrah_items: umrahRows,
    transport_items: transportRows,
    force_duplicate: forceDup,
  };
  if (!payload.customer || isNaN(payload.inv_no)) return alert('يرجى إدخال اسم العميل ورقم الفاتورة');
  const res = await fetch('/api/invoices', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  });
  const data = await res.json();
  if (res.status === 409) {
    if (confirm(data.detail + '\n\nهل تريد المتابعة والحفظ على أي حال؟')) {
      return saveInvoice(true);
    }
    return;
  }
  if (!res.ok) return alert(data.detail || 'حدث خطأ أثناء الحفظ');
  alert(`تم حفظ الفاتورة رقم #${payload.inv_no} بنجاح!`);
  resetForm();
}

async function saveClientItem() {
  const name = document.getElementById('m_client_name').value.trim();
  const address = document.getElementById('m_client_addr').value.trim() || 'MAKKAH';
  if (!name) return alert('يرجى إدخال اسم العميل');
  const res = await fetch('/api/clients', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name, address })
  });
  const data = await res.json();
  if (!res.ok) return alert(data.detail || 'تعذر حفظ العميل');
  CLIENTS_MAP[name] = address;
  const dl = document.getElementById('clients_datalist');
  if (![...dl.options].some(o => o.value === name)) {
    const opt = document.createElement('option');
    opt.value = name;
    dl.appendChild(opt);
  }
  document.getElementById('m_client_name').value = '';
  alert('تم حفظ بيانات العميل بنجاح');
}

async function addCatalogItem() {
  const category = document.getElementById('m_item_cat').value;
  const value = document.getElementById('m_item_val').value.trim();
  if (!value) return alert('يرجى إدخال اسم الصنف أو البيان');
  const res = await fetch('/api/items', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ category, value })
  });
  const data = await res.json();
  if (!res.ok) return alert(data.detail || 'تعذر إضافة الصنف');
  const listId = category === 'umrah' ? 'umrah_datalist' : (category === 'transport' ? 'transport_datalist' : 'summary_datalist');
  const dl = document.getElementById(listId);
  if (dl && ![...dl.options].some(o => o.value === value)) {
    const opt = document.createElement('option');
    opt.value = value;
    dl.appendChild(opt);
  }
  document.getElementById('m_item_val').value = '';
  alert('تمت إضافة الصنف إلى القائمة بنجاح');
}

async function createAccountant() {
  const username = document.getElementById('new_u_name').value.trim();
  const full_name = document.getElementById('new_u_full').value.trim();
  const password = document.getElementById('new_u_pass').value;
  const role = document.getElementById('new_u_role').value;
  if (!username || !full_name || !password) return alert('أكمل بيانات المحاسب الجديد');
  const res = await fetch('/api/users', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ username, full_name, password, role })
  });
  const data = await res.json();
  if (!res.ok) return alert(data.detail || 'تعذر إضافة المستخدم');
  alert('تم إنشاء حساب المحاسب بنجاح');
  document.getElementById('new_u_name').value = '';
  document.getElementById('new_u_full').value = '';
  document.getElementById('new_u_pass').value = '';
}

onTemplateChange();
loadMetaAndInvoices();
</script>
</body>
</html>"""


@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    user = get_current_user(request)
    if not user:
        return HTMLResponse(LOGIN_HTML.replace("{%ERR%}", ""))

    clients = db.list_clients()
    tpl_opts = "".join(
        f'<option value="{cfg["id"]}">{label}</option>' for label, cfg in TEMPLATES_CATALOG.items()
    )
    client_opts = "".join(
        f'<option value="{c["name"]}"></option>' for c in clients
    )
    clients_map_json = _safe_json_for_script(
        {c["name"]: c["address"] for c in clients}
    )
    summary_opts = "".join(
        f'<option value="{s}"></option>' for s in DEFAULT_LISTS.get("summary_items", [])
    )
    umrah_opts = "".join(
        f'<option value="{u}"></option>' for u in DEFAULT_LISTS.get("umrah_items", [])
    )
    transport_opts = "".join(
        f'<option value="{t}"></option>' for t in DEFAULT_LISTS.get("transport_items", [])
    )
    templates_json = _safe_json_for_script(
        [
            {"id": cfg["id"], "label": label, "mode": cfg["mode"]}
            for label, cfg in TEMPLATES_CATALOG.items()
        ]
    )

    _, pdf_engine = check_pdf_converter_status()
    admin_panel = ""
    if user.get("role") == "admin":
        admin_panel = """
        <div class="card">
          <h3>إدارة حسابات المحاسبين (للمدير فقط)</h3>
          <div class="row">
            <div><label>اسم المستخدم للدخول</label><input type="text" id="new_u_name" placeholder="مثال: acc_jeddah" /></div>
            <div><label>الاسم الظاهر في الفواتير</label><input type="text" id="new_u_full" placeholder="محاسب فرع جدة" /></div>
            <div><label>كلمة المرور</label><input type="password" id="new_u_pass" /></div>
            <div>
              <label>الصلاحية</label>
              <select id="new_u_role">
                <option value="accountant">محاسب</option>
                <option value="admin">مدير نظام</option>
              </select>
            </div>
            <div style="display:flex;align-items:flex-end;">
              <button class="btn btn-primary" onclick="createAccountant()">+ إضافة محاسب</button>
            </div>
          </div>
        </div>
        """

    page = (
        DASHBOARD_HTML
        .replace("{{FULL_NAME}}", user["full_name"])
        .replace("{{PDF_ENGINE}}", pdf_engine)
        .replace("{{TEMPLATE_OPTIONS}}", tpl_opts)
        .replace("{{CLIENT_OPTIONS}}", client_opts)
        .replace("{{CLIENTS_MAP_JSON}}", clients_map_json)
        .replace("{{SUMMARY_OPTIONS}}", summary_opts)
        .replace("{{UMRAH_OPTIONS}}", umrah_opts)
        .replace("{{TRANSPORT_OPTIONS}}", transport_opts)
        .replace("{{TEMPLATES_JSON}}", templates_json)
        .replace("{{ADMIN_PANEL}}", admin_panel)
        .replace("{{TODAY}}", datetime.date.today().strftime("%d-%m-%Y"))
    )
    return HTMLResponse(page)


@app.post("/login")
def login(username: str = Form(...), password: str = Form(...)):
    user = db.authenticate_user(username, password)
    if not user:
        err_box = '<div class="err">اسم المستخدم أو كلمة المرور غير صحيحة</div>'
        return HTMLResponse(LOGIN_HTML.replace("{%ERR%}", err_box), status_code=401)
    token = sign_session(f"{user['username']}::{user['full_name']}::{user['role']}")
    resp = RedirectResponse(url="/", status_code=303)
    resp.set_cookie("session_token", token, httponly=True, samesite="lax")
    return resp


@app.get("/logout")
def logout():
    resp = RedirectResponse(url="/", status_code=303)
    resp.delete_cookie("session_token")
    return resp


@app.get("/api/tafqeet")
def api_tafqeet(amount: float = 0.0):
    return {"amount": round(float(amount), 2), "words": number_to_words_en(amount)}


@app.get("/api/next-number")
def api_next_number(request: Request):
    if not get_current_user(request):
        raise HTTPException(status_code=401)
    start_no = min((cfg.get("start_no", 1000) for cfg in TEMPLATES_CATALOG.values()), default=1000)
    return {"next_no": db.get_next_invoice_number(start_no=start_no)}


@app.get("/api/invoices")
def api_list_invoices(request: Request):
    if not get_current_user(request):
        raise HTTPException(status_code=401)
    return JSONResponse(db.list_invoices())


@app.get("/api/invoices/{rec_id}")
def api_get_invoice(rec_id: int, request: Request):
    if not get_current_user(request):
        raise HTTPException(status_code=401)
    rec = db.get_invoice(rec_id)
    if not rec:
        raise HTTPException(status_code=404)
    return JSONResponse(rec)


@app.post("/api/clients")
def api_upsert_client(payload: ClientUpsertPayload, request: Request):
    if not get_current_user(request):
        raise HTTPException(status_code=401)
    name = payload.name.strip()
    address = payload.address.strip() or "MAKKAH"
    if not name:
        raise HTTPException(status_code=400, detail="اسم العميل مطلوب")
    db.upsert_client(name, address)
    return JSONResponse({"ok": True, "name": name, "address": address})


@app.post("/api/items")
def api_add_item(payload: ItemAddPayload, request: Request):
    if not get_current_user(request):
        raise HTTPException(status_code=401)
    val = payload.value.strip()
    if not val:
        raise HTTPException(status_code=400, detail="اسم الصنف مطلوب")
    key_map = {
        "summary": "summary_items",
        "umrah": "umrah_items",
        "transport": "transport_items",
    }
    list_key = key_map.get(payload.category)
    if not list_key:
        raise HTTPException(status_code=400, detail="تصنيف غير صالح")
    items = DEFAULT_LISTS.setdefault(list_key, [])
    if val not in items:
        items.append(val)
    return JSONResponse({"ok": True, "category": payload.category, "value": val})


@app.post("/api/users")
def api_create_user(payload: UserCreatePayload, request: Request):
    user = get_current_user(request)
    if not user or user.get("role") != "admin":
        raise HTTPException(status_code=403, detail="هذه الصلاحية للمدير فقط")
    try:
        db.create_user(payload.username, payload.full_name, payload.password, payload.role)
        return JSONResponse({"ok": True})
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/api/invoices")
def api_save_invoice(payload: InvoiceCreatePayload, request: Request):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401)

    tpl = _find_template_by_id(payload.template_id)
    if not tpl:
        raise HTTPException(status_code=400, detail="نموذج الفاتورة غير معروف")

    if not payload.force_duplicate:
        dups = db.check_duplicate_invoice(int(payload.inv_no), exclude_record_id=payload.record_id)
        if dups:
            first = dups[0]
            raise HTTPException(
                status_code=409,
                detail=f"تحذير: رقم الفاتورة ({payload.inv_no}) مستخدم مسبقاً للعميل ({first['customer']}) بتاريخ {first['inv_date']}.",
            )

    if tpl["mode"] == "summary":
        grand_total = sum(float(i.get("amount", 0)) for i in payload.summary_items)
    else:
        grand_total = (
            sum(float(i.get("amount", 0)) for i in payload.umrah_items)
            + sum(float(i.get("amount", 0)) for i in payload.transport_items)
        )

    gen = generate_invoice_documents(
        tpl_cfg=tpl,
        output_dir=SAVED_DIR,
        inv_no=int(payload.inv_no),
        inv_date=payload.inv_date,
        customer_name=payload.customer,
        customer_address=payload.address,
        visa_note=payload.visa_note,
        summary_items=payload.summary_items,
        umrah_items=payload.umrah_items,
        transport_items=payload.transport_items,
        export_pdf=True,
    )

    rec_id = db.save_invoice(
        {
            "template_id": tpl["id"],
            "template_label": tpl["label"],
            "mode": tpl["mode"],
            "inv_no": int(payload.inv_no),
            "inv_date": payload.inv_date,
            "customer": payload.customer,
            "address": payload.address,
            "visa_note": payload.visa_note,
            "grand_total": float(gen.get("grand_total", grand_total)),
            "docx_path": gen.get("docx_path", ""),
            "pdf_path": gen.get("pdf_path") or "",
            "summary_items": payload.summary_items,
            "umrah_items": payload.umrah_items,
            "transport_items": payload.transport_items,
        },
        actor_name=user["full_name"],
        record_id=payload.record_id,
    )
    db.upsert_client(payload.customer, payload.address)
    return JSONResponse({
        "ok": True,
        "id": rec_id,
        "grand_total": gen.get("grand_total", grand_total),
        "formatted_total": format_money(gen.get("grand_total", grand_total)),
        "base_filename": build_invoice_base_filename(
            payload.inv_no, payload.customer, payload.visa_note,
            payload.summary_items, payload.umrah_items, payload.transport_items
        ),
        "pdf_error": gen.get("pdf_error"),
    })
