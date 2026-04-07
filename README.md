# 🏪 ShopMaster Pro
### Pure Python · VAT @ 13% · PAN · No Database · No MongoDB

Everything runs with just Python. Data is saved as JSON files in the `data/` folder.

---

## 📁 Files

```
app.py           ← Entire backend (pure Python, stdlib + openpyxl)
frontend.html    ← Complete frontend UI
requirements.txt ← Only 1 package: openpyxl
START_WINDOWS.bat
START_MAC_LINUX.sh
data/            ← Auto-created. Your data lives here (JSON files)
  ├── users.json
  ├── settings.json
  ├── products.json
  ├── customers.json
  ├── sales.json
  ├── purchases.json
  └── excel/
      └── shop_<user_id>.xlsx   ← Your auto-synced Excel
```

---

## ▶️ How to Run

**Step 1** — Install Python from https://python.org
*(Windows: tick "Add Python to PATH" during install)*

**Step 2** — Double-click **`START_WINDOWS.bat`**
*(Mac/Linux: run `bash START_MAC_LINUX.sh`)*

**Step 3** — Open browser → **http://localhost:8000**

That's it. No MongoDB. No database. No server setup.

---

## 🔧 Manual Run (if needed)

```bash
pip install openpyxl
python app.py
```

---

## ✅ Features

- 🔑 **Login / Signup** — multi-user, each with own data
- 🧾 **Billing / POS** — with VAT 13% auto-calculated
- 📦 **Stock Management** — low stock alerts
- 👥 **Customers** — PAN Number + VAT Reg No fields
- 🛒 **Purchases** — supplier PAN, stock auto-update
- 📋 **VAT Report** — 13% breakdown, printable
- 📊 **Excel Export** — 6 auto-synced sheets, download anytime
- 🖨️ **Print Bills** — regular bill + VAT Tax Invoice

## 📊 Excel Sheets (auto-synced)

| Sheet | Contents |
|-------|----------|
| Products | Code, Name, Price, VAT%, Stock |
| Customers | Name, Phone, **PAN Number**, VAT Reg No |
| Sales | Bill No, Customer **PAN**, VAT 13% |
| Sale_Items | Line items per bill |
| Purchases | Supplier, **Supplier PAN**, VAT |
| VAT_Report | Taxable, **VAT 13%**, Grand Total |

## 💾 Your Data

All data is saved in the `data/` folder as plain JSON files.
You can back up your data by copying the `data/` folder.
To move to a new PC, just copy the entire `ShopMaster` folder.
