"""
ShopMaster Pro — app.py
Pure Python Backend (no MongoDB, no database needed)
Data stored in JSON files in the 'data' folder
VAT @ 13% | PAN Number | Multi-User Login | Excel Export

Run:   python app.py
Open:  http://localhost:8000

Requirements: pip install fastapi uvicorn openpyxl python-jose passlib[bcrypt] python-multipart
"""

import os, json, uuid, hashlib, hmac, base64, time, shutil
from pathlib import Path
from datetime import datetime, date
from typing import Optional, List, Any
from functools import wraps

# ── stdlib HTTP server ────────────────────────────────────
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs, unquote
import threading

# ── Excel ────────────────────────────────────────────────
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Password hashing (stdlib only) ───────────────────────
import hashlib, secrets

# ── JWT (stdlib only) ────────────────────────────────────
import struct

# =============================================================
#  CONFIG
# =============================================================
PORT        = int(os.getenv("PORT", 8000))
SECRET_KEY  = os.getenv("SECRET_KEY", "shopmaster_secret_key_change_me")
VAT_RATE    = 13.0
DATA_DIR    = Path("data")
EXCEL_DIR   = Path("data/excel")
FRONTEND    = Path("frontend.html")

DATA_DIR.mkdir(exist_ok=True)
EXCEL_DIR.mkdir(exist_ok=True)

# =============================================================
#  JSON FILE STORAGE  (replaces MongoDB)
# =============================================================

def _file(name: str) -> Path:
    return DATA_DIR / f"{name}.json"

def _read(name: str) -> list:
    f = _file(name)
    if not f.exists():
        return []
    try:
        return json.loads(f.read_text(encoding="utf-8"))
    except:
        return []

def _write(name: str, data: list):
    _file(name).write_text(json.dumps(data, default=str, ensure_ascii=False, indent=2), encoding="utf-8")

def _read_one(name: str) -> dict:
    f = _file(name)
    if not f.exists():
        return {}
    try:
        return json.loads(f.read_text(encoding="utf-8"))
    except:
        return {}

def _write_one(name: str, data: dict):
    _file(name).write_text(json.dumps(data, default=str, ensure_ascii=False, indent=2), encoding="utf-8")

def new_id() -> str:
    return str(uuid.uuid4())

def now_str() -> str:
    return datetime.now().isoformat()

def now_date() -> str:
    return date.today().isoformat()

# =============================================================
#  PASSWORD HASHING (stdlib)
# =============================================================

def hash_password(pw: str) -> str:
    salt = secrets.token_hex(16)
    h = hashlib.sha256((salt + pw + SECRET_KEY).encode()).hexdigest()
    return f"{salt}:{h}"

def verify_password(pw: str, stored: str) -> bool:
    try:
        salt, h = stored.split(":", 1)
        return hashlib.sha256((salt + pw + SECRET_KEY).encode()).hexdigest() == h
    except:
        return False

# =============================================================
#  JWT (stdlib — simple implementation)
# =============================================================

def _b64url(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode()

def _b64url_decode(s: str) -> bytes:
    s += "=" * (4 - len(s) % 4)
    return base64.urlsafe_b64decode(s)

def make_token(uid: str) -> str:
    header  = _b64url(json.dumps({"alg":"HS256","typ":"JWT"}).encode())
    payload = _b64url(json.dumps({"sub": uid, "exp": int(time.time()) + 60*60*24*7}).encode())
    sig = _b64url(hmac.new(SECRET_KEY.encode(), f"{header}.{payload}".encode(), hashlib.sha256).digest())
    return f"{header}.{payload}.{sig}"

def verify_token(token: str) -> Optional[str]:
    try:
        parts = token.split(".")
        if len(parts) != 3:
            return None
        header, payload, sig = parts
        expected = _b64url(hmac.new(SECRET_KEY.encode(), f"{header}.{payload}".encode(), hashlib.sha256).digest())
        if not secrets.compare_digest(sig, expected):
            return None
        data = json.loads(_b64url_decode(payload))
        if data.get("exp", 0) < time.time():
            return None
        return data.get("sub")
    except:
        return None

# =============================================================
#  USER STORE
# =============================================================

def get_users() -> list:         return _read("users")
def save_users(users: list):     _write("users", users)

def find_user_by_email(email: str) -> Optional[dict]:
    return next((u for u in get_users() if u["email"] == email.lower()), None)

def find_user_by_id(uid: str) -> Optional[dict]:
    return next((u for u in get_users() if u["id"] == uid), None)

# =============================================================
#  SHOP SETTINGS STORE (per user)
# =============================================================

def get_settings(uid: str) -> dict:
    all_s = _read_one("settings")
    return all_s.get(uid, {
        "shop_name": "My Shop", "owner_name": "", "address1": "",
        "address2": "", "city": "", "state": "", "pin_code": "",
        "phone": "", "alt_phone": "", "email": "", "website": "",
        "pan_number": "", "vat_reg_no": "", "default_vat": VAT_RATE,
        "bill_prefix": "BILL", "bill_counter": 1,
        "bill_footer": "Thank you for shopping with us!",
        "bank_name": "", "account_no": "", "ifsc_code": "", "upi_id": "",
    })

def save_settings(uid: str, s: dict):
    all_s = _read_one("settings")
    all_s[uid] = s
    _write_one("settings", all_s)

def next_bill_no(uid: str) -> str:
    s = get_settings(uid)
    prefix  = s.get("bill_prefix", "BILL")
    counter = s.get("bill_counter", 1)
    bill_no = f"{prefix}-{str(counter).zfill(4)}"
    s["bill_counter"] = counter + 1
    save_settings(uid, s)
    return bill_no

# =============================================================
#  DATA STORES (per user, filtered by user_id)
# =============================================================

def get_products(uid: str) -> list:
    return [p for p in _read("products") if p.get("user_id") == uid and p.get("is_active", True)]

def save_all_products(products: list): _write("products", products)

def get_customers(uid: str) -> list:
    return [c for c in _read("customers") if c.get("user_id") == uid and c.get("is_active", True)]

def save_all_customers(customers: list): _write("customers", customers)

def get_sales(uid: str) -> list:
    return [s for s in _read("sales") if s.get("user_id") == uid]

def save_all_sales(sales: list): _write("sales", sales)

def get_purchases(uid: str) -> list:
    return [p for p in _read("purchases") if p.get("user_id") == uid]

def save_all_purchases(purchases: list): _write("purchases", purchases)

# =============================================================
#  EXCEL SYNC
# =============================================================

SHEET_DEFS = {
    "Products":  {"color":"1F4E79","headers":["Code","Name","Category","MRP (₹)","Sale Price (₹)","Purchase Price (₹)","VAT %","Stock","Min Stock","Unit","Supplier","Added On"]},
    "Customers": {"color":"375623","headers":["Name","Phone","Alt Phone","Email","Address","City","State","PIN","PAN Number","VAT Reg No","Notes","Added On"]},
    "Sales":     {"color":"7B2D8B","headers":["Bill No","Date","Customer","Phone","PAN","Items","Subtotal (₹)","Discount %","Discount (₹)","Taxable (₹)","VAT 13% (₹)","Grand Total (₹)","Payment","Notes"]},
    "Sale_Items":{"color":"4A235A","headers":["Bill No","Date","Product","Qty","Unit","Rate (₹)","VAT %","VAT Amt (₹)","Line Total (₹)"]},
    "Purchases": {"color":"7B3F00","headers":["Date","Supplier","Supplier PAN","Product","Qty","Unit","Unit Price (₹)","VAT %","VAT Amt (₹)","Total (₹)","Invoice No","Payment","Notes"]},
    "VAT_Report":{"color":"1A5276","headers":["Bill No","Date","Customer","Customer PAN","Taxable Amt (₹)","VAT Rate %","VAT Amount (₹)","Grand Total (₹)","Payment"]},
}

def _style_hdr(ws, headers, color):
    s = Side(style="thin", color="DDDDDD")
    b = Border(left=s, right=s, top=s, bottom=s)
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font      = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        c.fill      = PatternFill("solid", start_color=color)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = b
        ws.column_dimensions[get_column_letter(col)].width = max(14, len(h) + 3)
    ws.row_dimensions[1].height = 20
    ws.freeze_panes = "A2"

def excel_path(uid: str) -> Path:
    return EXCEL_DIR / f"shop_{uid}.xlsx"

def rebuild_excel(uid: str):
    """Rebuild entire Excel from current JSON data."""
    path = excel_path(uid)
    s    = get_settings(uid)
    wb   = Workbook()
    wb.remove(wb.active)

    # Info sheet
    info = wb.create_sheet("Shop_Info")
    info["A1"] = "ShopMaster Pro — Data Export"
    info["A1"].font = Font(bold=True, size=14, name="Arial")
    info["A2"] = f"Shop: {s.get('shop_name','My Shop')}"
    info["A3"] = f"PAN: {s.get('pan_number','—')}   VAT Reg: {s.get('vat_reg_no','—')}"
    info["A4"] = f"VAT Rate: {VAT_RATE}%"
    info["A5"] = f"Generated: {datetime.now().strftime('%d %b %Y %H:%M')}"
    info.column_dimensions["A"].width = 55

    # Data sheets
    for name, cfg in SHEET_DEFS.items():
        ws = wb.create_sheet(name)
        _style_hdr(ws, cfg["headers"], cfg["color"])

    # Fill Products
    ws = wb["Products"]
    for p in get_products(uid):
        ws.append([p.get("code",""), p.get("name",""), p.get("category",""),
                   p.get("mrp",0), p.get("sale_price",0), p.get("purchase_price",0),
                   p.get("vat_rate",VAT_RATE), p.get("stock",0), p.get("min_stock",5),
                   p.get("unit","Pcs"), p.get("supplier",""), p.get("created_at","")[:10]])

    # Fill Customers
    ws = wb["Customers"]
    for c in get_customers(uid):
        ws.append([c.get("name",""), c.get("phone",""), c.get("alt_phone",""),
                   c.get("email",""), c.get("address",""), c.get("city",""),
                   c.get("state",""), c.get("pin_code",""), c.get("pan_number",""),
                   c.get("vat_reg_no",""), c.get("notes",""), c.get("created_at","")[:10]])

    # Fill Sales + Sale_Items + VAT_Report
    ws_s  = wb["Sales"]
    ws_si = wb["Sale_Items"]
    ws_v  = wb["VAT_Report"]
    for sale in get_sales(uid):
        bd = sale.get("bill_date","")[:10]
        ws_s.append([sale.get("bill_no",""), bd, sale.get("customer_name",""),
                     sale.get("customer_phone",""), sale.get("customer_pan",""),
                     len(sale.get("items",[])), sale.get("subtotal",0),
                     sale.get("discount_pct",0), sale.get("discount_amt",0),
                     sale.get("taxable_amt",0), sale.get("total_vat",0),
                     sale.get("grand_total",0), sale.get("payment_method",""),
                     sale.get("notes","")])
        for it in sale.get("items",[]):
            ws_si.append([sale.get("bill_no",""), bd, it.get("product_name",""),
                          it.get("quantity",0), it.get("unit","Pcs"),
                          it.get("sale_price",0), it.get("vat_rate",VAT_RATE),
                          it.get("vat_amount",0), it.get("line_total",0)])
        ws_v.append([sale.get("bill_no",""), bd, sale.get("customer_name",""),
                     sale.get("customer_pan",""), sale.get("taxable_amt",0),
                     VAT_RATE, sale.get("total_vat",0), sale.get("grand_total",0),
                     sale.get("payment_method","")])

    # Fill Purchases
    ws_p = wb["Purchases"]
    for p in get_purchases(uid):
        ws_p.append([p.get("purchase_date","")[:10], p.get("supplier",""),
                     p.get("supplier_pan",""), p.get("product_name",""),
                     p.get("quantity",0), p.get("unit","Pcs"),
                     p.get("purchase_price",0), p.get("vat_rate",VAT_RATE),
                     p.get("vat_amount",0), p.get("total_amount",0),
                     p.get("invoice_no",""), p.get("payment_method",""),
                     p.get("notes","")])

    wb.save(path)

# =============================================================
#  HTTP HANDLER
# =============================================================

def json_response(data, status=200) -> tuple:
    return status, "application/json", json.dumps(data, default=str, ensure_ascii=False)

def error(msg: str, status=400) -> tuple:
    return json_response({"error": msg}, status)

def auth_user(handler) -> Optional[dict]:
    auth = handler.headers.get("Authorization","")
    if not auth.startswith("Bearer "):
        return None
    token = auth[7:]
    uid   = verify_token(token)
    if not uid:
        return None
    return find_user_by_id(uid)

def read_body(handler) -> dict:
    length = int(handler.headers.get("Content-Length", 0))
    if length == 0:
        return {}
    raw = handler.rfile.read(length)
    try:
        return json.loads(raw)
    except:
        return {}

def parse_qs_flat(qs: str) -> dict:
    result = {}
    for k, v in parse_qs(qs).items():
        result[k] = v[0] if v else ""
    return result

class ShopHandler(BaseHTTPRequestHandler):

    def log_message(self, fmt, *args):
        print(f"  {self.command} {self.path} → {args[1]}")

    def send(self, status: int, ctype: str, body):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET,POST,PUT,DELETE,OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type,Authorization")
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send(204, "text/plain", b"")

    def do_GET(self):    self.route("GET")
    def do_POST(self):   self.route("POST")
    def do_PUT(self):    self.route("PUT")
    def do_DELETE(self): self.route("DELETE")

    def route(self, method: str):
        parsed = urlparse(self.path)
        path   = parsed.path.rstrip("/")
        qs     = parse_qs_flat(parsed.query)

        # ── Serve frontend ──────────────────────────────
        if method == "GET" and path in ("", "/"):
            if FRONTEND.exists():
                body = FRONTEND.read_bytes()
                self.send(200, "text/html; charset=utf-8", body)
            else:
                self.send(404, "text/html", b"<h2>frontend.html not found</h2>")
            return

        # ── Health ──────────────────────────────────────
        if method == "GET" and path == "/api/health":
            s, ct, b = json_response({"status": "ok", "vat": VAT_RATE})
            self.send(s, ct, b); return

        # ── AUTH ────────────────────────────────────────
        if method == "POST" and path == "/api/auth/signup":
            self._signup(); return
        if method == "POST" and path == "/api/auth/login":
            self._login(); return
        if method == "GET" and path == "/api/auth/me":
            self._me(); return

        # ── SETTINGS ────────────────────────────────────
        if path == "/api/settings":
            if method == "GET":   self._get_settings(); return
            if method == "PUT":   self._put_settings(); return

        # ── PRODUCTS ────────────────────────────────────
        if method == "GET" and path == "/api/products":
            self._list_products(qs); return
        if method == "POST" and path == "/api/products":
            self._create_product(); return
        if path.startswith("/api/products/"):
            pid = path[len("/api/products/"):]
            if method == "GET":    self._get_product(pid); return
            if method == "PUT":    self._update_product(pid); return
            if method == "DELETE": self._delete_product(pid); return

        # ── CUSTOMERS ───────────────────────────────────
        if method == "GET" and path == "/api/customers":
            self._list_customers(qs); return
        if method == "POST" and path == "/api/customers":
            self._create_customer(); return
        if path.startswith("/api/customers/"):
            cid = path[len("/api/customers/"):]
            if method == "GET":    self._get_customer(cid); return
            if method == "PUT":    self._update_customer(cid); return
            if method == "DELETE": self._delete_customer(cid); return

        # ── SALES ───────────────────────────────────────
        if method == "GET" and path == "/api/sales":
            self._list_sales(qs); return
        if method == "POST" and path == "/api/sales":
            self._create_sale(); return
        if path.startswith("/api/sales/"):
            sid = path[len("/api/sales/"):]
            if method == "GET":    self._get_sale(sid); return
            if method == "DELETE": self._delete_sale(sid); return

        # ── PURCHASES ───────────────────────────────────
        if method == "GET" and path == "/api/purchases":
            self._list_purchases(qs); return
        if method == "POST" and path == "/api/purchases":
            self._create_purchase(); return
        if path.startswith("/api/purchases/"):
            pid = path[len("/api/purchases/"):]
            if method == "DELETE": self._delete_purchase(pid); return

        # ── REPORTS ─────────────────────────────────────
        if method == "GET" and path == "/api/reports/dashboard":
            self._dashboard(); return
        if method == "GET" and path == "/api/reports/vat":
            self._vat_report(qs); return
        if method == "GET" and path == "/api/reports/download-excel":
            self._download_excel(); return

        s, ct, b = error("Not found", 404)
        self.send(s, ct, b)

    # ====================================================
    #  AUTH HANDLERS
    # ====================================================

    def _signup(self):
        data  = read_body(self)
        name  = data.get("name","").strip()
        email = data.get("email","").strip().lower()
        pw    = data.get("password","")
        if not name or not email or not pw:
            s,ct,b = error("All fields required"); self.send(s,ct,b); return
        if find_user_by_email(email):
            s,ct,b = error("Email already registered"); self.send(s,ct,b); return
        if len(pw) < 6:
            s,ct,b = error("Password must be at least 6 characters"); self.send(s,ct,b); return
        uid   = new_id()
        user  = {"id":uid,"name":name,"email":email,"password":hash_password(pw),"created_at":now_str()}
        users = get_users(); users.append(user); save_users(users)
        # Init default settings
        save_settings(uid, get_settings(uid))
        token = make_token(uid)
        s,ct,b = json_response({"access_token":token,"token_type":"bearer","user":{"id":uid,"name":name,"email":email}},201)
        self.send(s,ct,b)

    def _login(self):
        # Support both JSON body and form-encoded
        ct_in = self.headers.get("Content-Type","")
        if "application/x-www-form-urlencoded" in ct_in:
            length = int(self.headers.get("Content-Length",0))
            raw    = self.rfile.read(length).decode()
            params = parse_qs_flat(raw)
            email  = params.get("username","").lower()
            pw     = params.get("password","")
        else:
            data  = read_body(self)
            email = data.get("email","").strip().lower()
            pw    = data.get("password","")

        user = find_user_by_email(email)
        if not user or not verify_password(pw, user["password"]):
            s,ct,b = error("Invalid email or password", 401); self.send(s,ct,b); return
        token = make_token(user["id"])
        s,ct,b = json_response({"access_token":token,"token_type":"bearer","user":{"id":user["id"],"name":user["name"],"email":user["email"]}})
        self.send(s,ct,b)

    def _me(self):
        user = auth_user(self)
        if not user:
            s,ct,b = error("Unauthorized",401); self.send(s,ct,b); return
        s,ct,b = json_response({"id":user["id"],"name":user["name"],"email":user["email"]})
        self.send(s,ct,b)

    # ====================================================
    #  SETTINGS HANDLERS
    # ====================================================

    def _get_settings(self):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        s,ct,b = json_response(get_settings(user["id"])); self.send(s,ct,b)

    def _put_settings(self):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        data = read_body(self)
        curr = get_settings(user["id"])
        curr.update({k:v for k,v in data.items() if k != "bill_counter"})
        save_settings(user["id"], curr)
        rebuild_excel(user["id"])
        s,ct,b = json_response(curr); self.send(s,ct,b)

    # ====================================================
    #  PRODUCTS HANDLERS
    # ====================================================

    def _list_products(self, qs):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        search = qs.get("search","").lower()
        status = qs.get("status","")
        prods  = get_products(user["id"])
        if search:
            prods = [p for p in prods if search in p.get("name","").lower() or search in p.get("code","").lower()]
        if status == "low_stock":
            prods = [p for p in prods if 0 < p.get("stock",0) <= p.get("min_stock",5)]
        if status == "out_of_stock":
            prods = [p for p in prods if p.get("stock",0) <= 0]
        prods.sort(key=lambda x: x.get("name",""))
        s,ct,b = json_response(prods); self.send(s,ct,b)

    def _get_product(self, pid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        p = next((p for p in get_products(user["id"]) if p["id"]==pid), None)
        if not p: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        s,ct,b = json_response(p); self.send(s,ct,b)

    def _create_product(self):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        data = read_body(self)
        if not data.get("name") or not data.get("sale_price"):
            s,ct,b=error("name and sale_price required"); self.send(s,ct,b); return
        uid = user["id"]
        all_prods = _read("products")
        user_prods = get_products(uid)
        if not data.get("code"):
            data["code"] = f"P{str(len(user_prods)+1).zfill(4)}"
        if any(p.get("code")==data["code"] for p in user_prods):
            s,ct,b=error("Product code already exists"); self.send(s,ct,b); return
        prod = {
            "id": new_id(), "user_id": uid, "is_active": True,
            "code": data.get("code",""), "name": data["name"],
            "description": data.get("description",""), "category": data.get("category","General"),
            "unit": data.get("unit","Pcs"), "mrp": float(data.get("mrp",0)),
            "sale_price": float(data["sale_price"]), "purchase_price": float(data.get("purchase_price",0)),
            "vat_rate": float(data.get("vat_rate",VAT_RATE)), "stock": float(data.get("stock",0)),
            "min_stock": float(data.get("min_stock",5)), "supplier": data.get("supplier",""),
            "barcode": data.get("barcode",""), "created_at": now_str(),
        }
        all_prods.append(prod)
        save_all_products(all_prods)
        rebuild_excel(uid)
        s,ct,b = json_response(prod, 201); self.send(s,ct,b)

    def _update_product(self, pid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        data = read_body(self)
        uid  = user["id"]
        all_prods = _read("products")
        idx  = next((i for i,p in enumerate(all_prods) if p["id"]==pid and p["user_id"]==uid), None)
        if idx is None: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        old = all_prods[idx]
        old.update({k:v for k,v in data.items() if k not in ("id","user_id","created_at","is_active")})
        all_prods[idx] = old
        save_all_products(all_prods)
        rebuild_excel(uid)
        s,ct,b = json_response(old); self.send(s,ct,b)

    def _delete_product(self, pid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        uid = user["id"]
        all_prods = _read("products")
        idx = next((i for i,p in enumerate(all_prods) if p["id"]==pid and p["user_id"]==uid), None)
        if idx is None: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        all_prods[idx]["is_active"] = False
        save_all_products(all_prods)
        rebuild_excel(uid)
        s,ct,b = json_response({"message":"Deleted"}); self.send(s,ct,b)

    # ====================================================
    #  CUSTOMERS HANDLERS
    # ====================================================

    def _list_customers(self, qs):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        search = qs.get("search","").lower()
        custs  = get_customers(user["id"])
        if search:
            custs = [c for c in custs if search in c.get("name","").lower() or search in c.get("phone","").lower() or search in c.get("email","").lower()]
        custs.sort(key=lambda x: x.get("name",""))
        s,ct,b = json_response(custs); self.send(s,ct,b)

    def _get_customer(self, cid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        c = next((c for c in get_customers(user["id"]) if c["id"]==cid), None)
        if not c: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        s,ct,b = json_response(c); self.send(s,ct,b)

    def _create_customer(self):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        data = read_body(self)
        if not data.get("name"): s,ct,b=error("name required"); self.send(s,ct,b); return
        uid  = user["id"]
        cust = {
            "id":new_id(),"user_id":uid,"is_active":True,
            "name":data["name"],"phone":data.get("phone",""),
            "alt_phone":data.get("alt_phone",""),"email":data.get("email",""),
            "address":data.get("address",""),"city":data.get("city",""),
            "state":data.get("state",""),"pin_code":data.get("pin_code",""),
            "pan_number":data.get("pan_number",""),"vat_reg_no":data.get("vat_reg_no",""),
            "notes":data.get("notes",""),"created_at":now_str(),
        }
        all_c = _read("customers"); all_c.append(cust); save_all_customers(all_c)
        rebuild_excel(uid)
        s,ct,b = json_response(cust,201); self.send(s,ct,b)

    def _update_customer(self, cid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        data = read_body(self); uid = user["id"]
        all_c = _read("customers")
        idx = next((i for i,c in enumerate(all_c) if c["id"]==cid and c["user_id"]==uid), None)
        if idx is None: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        all_c[idx].update({k:v for k,v in data.items() if k not in ("id","user_id","created_at","is_active")})
        save_all_customers(all_c)
        rebuild_excel(uid)
        s,ct,b = json_response(all_c[idx]); self.send(s,ct,b)

    def _delete_customer(self, cid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        uid = user["id"]; all_c = _read("customers")
        idx = next((i for i,c in enumerate(all_c) if c["id"]==cid and c["user_id"]==uid), None)
        if idx is None: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        all_c[idx]["is_active"] = False; save_all_customers(all_c)
        rebuild_excel(uid)
        s,ct,b = json_response({"message":"Deleted"}); self.send(s,ct,b)

    # ====================================================
    #  SALES HANDLERS
    # ====================================================

    def _list_sales(self, qs):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        search  = qs.get("search","").lower()
        from_d  = qs.get("from_date","")
        to_d    = qs.get("to_date","")
        payment = qs.get("payment","")
        sales   = get_sales(user["id"])
        if payment: sales = [s for s in sales if s.get("payment_method")==payment]
        if from_d:  sales = [s for s in sales if s.get("bill_date","")[:10] >= from_d]
        if to_d:    sales = [s for s in sales if s.get("bill_date","")[:10] <= to_d]
        if search:  sales = [s for s in sales if search in s.get("bill_no","").lower() or search in s.get("customer_name","").lower()]
        sales.sort(key=lambda x: x.get("bill_date",""), reverse=True)
        total_amount = sum(s.get("grand_total",0) for s in sales)
        total_vat    = sum(s.get("total_vat",0) for s in sales)
        s2,ct,b = json_response({"count":len(sales),"total_amount":total_amount,"total_vat":total_vat,"data":sales})
        self.send(s2,ct,b)

    def _get_sale(self, sid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        sale = next((s for s in get_sales(user["id"]) if s["id"]==sid), None)
        if not sale: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        s,ct,b = json_response(sale); self.send(s,ct,b)

    def _create_sale(self):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        data = read_body(self)
        uid  = user["id"]
        items_in = data.get("items", [])
        if not items_in: s,ct,b=error("No items"); self.send(s,ct,b); return
        disc_pct = float(data.get("discount_pct", 0))
        bill_no  = next_bill_no(uid)
        all_prods = _read("products")

        subtotal    = 0.0
        built_items = []
        for item in items_in:
            pid = item.get("product_id","")
            qty = float(item.get("quantity",1))
            idx = next((i for i,p in enumerate(all_prods) if p["id"]==pid and p["user_id"]==uid and p.get("is_active",True)), None)
            if idx is None: s,ct,b=error(f"Product not found: {pid}"); self.send(s,ct,b); return
            p = all_prods[idx]
            if p.get("stock",0) < qty:
                s,ct,b=error(f"Insufficient stock for '{p['name']}' (available: {p.get('stock',0)})"); self.send(s,ct,b); return
            line_total   = p["sale_price"] * qty
            line_taxable = line_total * (1 - disc_pct / 100)
            vat_amount   = round(line_taxable * (p.get("vat_rate", VAT_RATE) / 100), 2)
            subtotal    += line_total
            built_items.append({
                "product_id": pid, "product_name": p["name"],
                "product_code": p.get("code",""),
                "quantity": qty, "unit": p.get("unit","Pcs"),
                "sale_price": p["sale_price"], "mrp": p.get("mrp", p["sale_price"]),
                "vat_rate": p.get("vat_rate", VAT_RATE),
                "vat_amount": vat_amount, "line_total": round(line_total, 2),
            })
            all_prods[idx]["stock"] = max(0, p.get("stock",0) - qty)

        save_all_products(all_prods)

        discount_amt = round(subtotal * disc_pct / 100, 2)
        taxable_amt  = round(subtotal - discount_amt, 2)
        total_vat    = round(sum(i["vat_amount"] for i in built_items), 2)
        grand_total  = round(taxable_amt + total_vat, 2)
        amt_recv     = float(data.get("amount_received", grand_total))
        change       = round(max(0, amt_recv - grand_total), 2)
        bill_date    = data.get("bill_date", now_date())

        sale = {
            "id": new_id(), "user_id": uid, "bill_no": bill_no,
            "bill_date": bill_date, "status": "completed",
            "customer_id": data.get("customer_id",""),
            "customer_name": data.get("customer_name","Walk-in Customer"),
            "customer_phone": data.get("customer_phone",""),
            "customer_pan": data.get("customer_pan",""),
            "items": built_items,
            "subtotal": subtotal, "discount_pct": disc_pct,
            "discount_amt": discount_amt, "taxable_amt": taxable_amt,
            "total_vat": total_vat, "grand_total": grand_total,
            "payment_method": data.get("payment_method","Cash"),
            "amount_received": amt_recv, "change_returned": change,
            "notes": data.get("notes",""), "created_at": now_str(),
        }
        all_sales = _read("sales"); all_sales.append(sale); save_all_sales(all_sales)
        rebuild_excel(uid)
        s,ct,b = json_response(sale, 201); self.send(s,ct,b)

    def _delete_sale(self, sid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        uid = user["id"]
        all_sales = _read("sales")
        idx = next((i for i,s in enumerate(all_sales) if s["id"]==sid and s["user_id"]==uid), None)
        if idx is None: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        sale = all_sales[idx]
        # Restore stock
        all_prods = _read("products")
        for item in sale.get("items",[]):
            pidx = next((i for i,p in enumerate(all_prods) if p["id"]==item["product_id"] and p["user_id"]==uid), None)
            if pidx is not None:
                all_prods[pidx]["stock"] = all_prods[pidx].get("stock",0) + item["quantity"]
        save_all_products(all_prods)
        all_sales.pop(idx)
        save_all_sales(all_sales)
        rebuild_excel(uid)
        s,ct,b = json_response({"message":"Deleted and stock restored"}); self.send(s,ct,b)

    # ====================================================
    #  PURCHASES HANDLERS
    # ====================================================

    def _list_purchases(self, qs):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        search = qs.get("search","").lower()
        from_d = qs.get("from_date",""); to_d = qs.get("to_date","")
        purs   = get_purchases(user["id"])
        if from_d: purs = [p for p in purs if p.get("purchase_date","")[:10] >= from_d]
        if to_d:   purs = [p for p in purs if p.get("purchase_date","")[:10] <= to_d]
        if search: purs = [p for p in purs if search in p.get("supplier","").lower() or search in p.get("product_name","").lower()]
        purs.sort(key=lambda x: x.get("purchase_date",""), reverse=True)
        s,ct,b = json_response({"count":len(purs),"total_amount":sum(p.get("total_amount",0) for p in purs),"data":purs})
        self.send(s,ct,b)

    def _create_purchase(self):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        data = read_body(self); uid = user["id"]
        pid  = data.get("product_id","")
        qty  = float(data.get("quantity",0))
        price= float(data.get("purchase_price",0))
        if not pid or qty<=0 or price<=0:
            s,ct,b=error("product_id, quantity, purchase_price required"); self.send(s,ct,b); return
        all_prods = _read("products")
        pidx = next((i for i,p in enumerate(all_prods) if p["id"]==pid and p["user_id"]==uid and p.get("is_active",True)), None)
        if pidx is None: s,ct,b=error("Product not found",404); self.send(s,ct,b); return
        p = all_prods[pidx]
        vat_rate   = float(data.get("vat_rate", VAT_RATE))
        vat_amount = round(qty * price * (vat_rate / 100), 2)
        total      = round(qty * price + vat_amount, 2)
        pur = {
            "id":new_id(),"user_id":uid,
            "purchase_date":data.get("purchase_date",now_date()),
            "supplier":data.get("supplier",""),"supplier_pan":data.get("supplier_pan",""),
            "product_id":pid,"product_name":p["name"],"unit":p.get("unit","Pcs"),
            "quantity":qty,"purchase_price":price,"vat_rate":vat_rate,
            "vat_amount":vat_amount,"total_amount":total,
            "invoice_no":data.get("invoice_no",""),"payment_method":data.get("payment_method","Cash"),
            "notes":data.get("notes",""),"created_at":now_str(),
        }
        all_prods[pidx]["stock"]          = all_prods[pidx].get("stock",0) + qty
        all_prods[pidx]["purchase_price"] = price
        save_all_products(all_prods)
        all_purs = _read("purchases"); all_purs.append(pur); save_all_purchases(all_purs)
        rebuild_excel(uid)
        s,ct,b = json_response(pur,201); self.send(s,ct,b)

    def _delete_purchase(self, pid):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        uid = user["id"]
        all_purs = _read("purchases")
        idx = next((i for i,p in enumerate(all_purs) if p["id"]==pid and p["user_id"]==uid), None)
        if idx is None: s,ct,b=error("Not found",404); self.send(s,ct,b); return
        pur = all_purs[idx]
        # Reverse stock
        all_prods = _read("products")
        pidx = next((i for i,p in enumerate(all_prods) if p["id"]==pur["product_id"] and p["user_id"]==uid), None)
        if pidx is not None:
            all_prods[pidx]["stock"] = max(0, all_prods[pidx].get("stock",0) - pur["quantity"])
        save_all_products(all_prods)
        all_purs.pop(idx); save_all_purchases(all_purs)
        rebuild_excel(uid)
        s,ct,b = json_response({"message":"Deleted and stock reversed"}); self.send(s,ct,b)

    # ====================================================
    #  REPORTS
    # ====================================================

    def _dashboard(self):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        uid  = user["id"]
        today = now_date()
        month = today[:7]  # "YYYY-MM"

        all_sales = get_sales(uid)
        all_purs  = get_purchases(uid)
        all_prods = get_products(uid)

        today_sales = [s for s in all_sales if s.get("bill_date","")[:10] == today and s.get("status")=="completed"]
        month_sales = [s for s in all_sales if s.get("bill_date","")[:7] == month and s.get("status")=="completed"]

        # Week chart (last 7 days)
        week_chart = []
        from datetime import timedelta
        for i in range(6,-1,-1):
            d = (datetime.now() - timedelta(days=i)).strftime("%Y-%m-%d")
            day_s = [s for s in all_sales if s.get("bill_date","")[:10]==d and s.get("status")=="completed"]
            days  = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"]
            dobj  = datetime.strptime(d,"%Y-%m-%d")
            week_chart.append({"date":d,"day":dobj.strftime("%a"),"total":sum(s.get("grand_total",0) for s in day_s),"count":len(day_s)})

        low  = [p for p in all_prods if 0 < p.get("stock",0) <= p.get("min_stock",5)]
        out  = [p for p in all_prods if p.get("stock",0) <= 0]

        result = {
            "today":    {"total":sum(s.get("grand_total",0) for s in today_sales),"vat":sum(s.get("total_vat",0) for s in today_sales),"count":len(today_sales)},
            "month":    {"total":sum(s.get("grand_total",0) for s in month_sales),"vat":sum(s.get("total_vat",0) for s in month_sales),"count":len(month_sales)},
            "stock":    {"value":sum(p.get("sale_price",0)*p.get("stock",0) for p in all_prods),"total_products":len(all_prods),"low_stock":len(low),"out_of_stock":len(out),"low_stock_items":[{"name":p["name"],"stock":p.get("stock",0),"min":p.get("min_stock",5)} for p in low]},
            "purchases":{"total":sum(p.get("total_amount",0) for p in all_purs),"count":len(all_purs)},
            "week_chart":week_chart,
        }
        s,ct,b = json_response(result); self.send(s,ct,b)

    def _vat_report(self, qs):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        from_d = qs.get("from_date",""); to_d = qs.get("to_date","")
        sales  = [s for s in get_sales(user["id"]) if s.get("status")=="completed"]
        if from_d: sales = [s for s in sales if s.get("bill_date","")[:10] >= from_d]
        if to_d:   sales = [s for s in sales if s.get("bill_date","")[:10] <= to_d]
        sales.sort(key=lambda x: x.get("bill_date",""), reverse=True)
        summary = {
            "total_taxable":  sum(s.get("taxable_amt",0)  for s in sales),
            "total_vat":      sum(s.get("total_vat",0)    for s in sales),
            "total_sales":    sum(s.get("grand_total",0)  for s in sales),
            "total_discount": sum(s.get("discount_amt",0) for s in sales),
            "total_bills":    len(sales), "vat_rate": VAT_RATE,
        }
        s2,ct,b = json_response({"summary":summary,"transactions":sales}); self.send(s2,ct,b)

    def _download_excel(self):
        user = auth_user(self)
        if not user: s,ct,b=error("Unauthorized",401); self.send(s,ct,b); return
        uid = user["id"]
        rebuild_excel(uid)
        path = excel_path(uid)
        shop = get_settings(uid).get("shop_name","Shop").replace(" ","_")
        fname = f"{shop}_Data.xlsx"
        data  = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Access-Control-Allow-Origin","*")
        self.end_headers()
        self.wfile.write(data)


# =============================================================
#  ENTRY POINT
# =============================================================

if __name__ == "__main__":
    print("\n╔═══════════════════════════════════════════╗")
    print("║   ShopMaster Pro  ·  Pure Python          ║")
    print("║   VAT @ 13%  ·  PAN  ·  No database       ║")
    print(f"║   Open: http://localhost:{PORT}              ║")
    print("║   Press Ctrl+C to stop                    ║")
    print("╚═══════════════════════════════════════════╝\n")
    print("  Data saved in: ./data/")
    print("  Excel files:   ./data/excel/\n")

    server = HTTPServer(("0.0.0.0", PORT), ShopHandler)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n  Server stopped.")
        server.server_close()
