import os
import sqlite3
from datetime import datetime
from pathlib import Path
from io import BytesIO
from nicegui import ui, app
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

DB_FILE = "motostock_records.db"
BILL_PHOTOS_DIR = Path("bill_photos")
BILL_PHOTOS_DIR.mkdir(exist_ok=True)

# Set your shop login password here (or via APP_PASSWORD environment variable on Render)
APP_PASSWORD = os.environ.get("APP_PASSWORD", "motostock123")


def get_conn():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_conn() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                sku TEXT UNIQUE NOT NULL,
                name TEXT NOT NULL,
                bike_model TEXT DEFAULT 'Universal',
                unit_price REAL DEFAULT 0,
                stock_qty INTEGER DEFAULT 0
            )
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                entry_date TEXT NOT NULL,
                tx_type TEXT NOT NULL,
                item_id INTEGER,
                sku TEXT NOT NULL,
                item_name TEXT NOT NULL,
                qty INTEGER NOT NULL,
                unit_price REAL DEFAULT 0,
                total_amount REAL DEFAULT 0,
                party_name TEXT DEFAULT '',
                ref_no TEXT DEFAULT '',
                photo_path TEXT DEFAULT '',
                created_at TEXT NOT NULL
            )
        """)
        count = conn.execute("SELECT COUNT(*) FROM items").fetchone()[0]
        if count == 0:
            sample_items = [
                ("ACC-101", "Full-Face Helmet (ISI)", "Universal", 1850.0, 12),
                ("ACC-102", "Heavy Crash Guard", "Royal Enfield Classic 350", 2400.0, 6),
                ("ACC-103", "LED Auxiliary Fog Lights", "Universal", 1600.0, 8),
                ("ACC-104", "Front Disc Brake Pads", "Bajaj Pulsar 150 / NS200", 450.0, 20),
                ("ACC-105", "3D Floor Mat", "Honda Activa 6G", 350.0, 15),
            ]
            conn.executemany(
                "INSERT INTO items (sku, name, bike_model, unit_price, stock_qty) VALUES (?, ?, ?, ?, ?)",
                sample_items,
            )


def fmt_inr(amount: float) -> str:
    neg = amount < 0
    amount = abs(amount)
    whole, dec = f"{amount:.2f}".split(".")
    if len(whole) > 3:
        last3 = whole[-3:]
        rest = whole[:-3]
        parts = []
        while len(rest) > 2:
            parts.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            parts.append(rest)
        whole = ",".join(reversed(parts)) + "," + last3
    return f"{'-' if neg else ''}₹{whole}.{dec}"


def save_uploaded_photo(filename: str, content_bytes: bytes) -> str:
    ext = Path(filename).suffix.lower()
    if ext not in [".jpg", ".jpeg", ".png", ".webp"]:
        ext = ".jpg"
    safe_name = f"bill_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}{ext}"
    dest = BILL_PHOTOS_DIR / safe_name
    dest.write_bytes(content_bytes)
    return str(dest).replace("\\", "/")


def generate_excel_bytes(date_from: str = "", date_to: str = "") -> bytes:
    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    ws1 = wb.active
    ws1.title = "Date-Wise Records"
    headers1 = [
        "ID", "Date", "Type", "SKU", "Item Name", "Qty",
        "Unit Price (INR)", "Total Amount (INR)", "Customer / Mechanic / Supplier",
        "Bill / Job No.", "Photo Attached"
    ]
    ws1.append(headers1)
    for cell in ws1[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    query = "SELECT * FROM transactions WHERE 1=1"
    params = []
    if date_from:
        query += " AND entry_date >= ?"
        params.append(date_from)
    if date_to:
        query += " AND entry_date <= ?"
        params.append(date_to)
    query += " ORDER BY entry_date DESC, id DESC"

    with get_conn() as conn:
        txs = conn.execute(query, params).fetchall()
        items = conn.execute("SELECT * FROM items ORDER BY name ASC").fetchall()

    for t in txs:
        ws1.append([
            t["id"],
            t["entry_date"],
            t["tx_type"],
            t["sku"],
            t["item_name"],
            t["qty"],
            t["unit_price"],
            t["total_amount"],
            t["party_name"],
            t["ref_no"],
            "Yes" if t["photo_path"] else "No",
        ])

    for row in ws1.iter_rows(min_row=2, max_row=ws1.max_row):
        row[6].number_format = "₹#,##0.00"
        row[7].number_format = "₹#,##0.00"

    ws2 = wb.create_sheet(title="Current Stock")
    headers2 = ["SKU", "Accessory Name", "Bike Model", "Selling Price (INR)", "Available Qty", "Stock Value (INR)"]
    ws2.append(headers2)
    for cell in ws2[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for it in items:
        ws2.append([
            it["sku"],
            it["name"],
            it["bike_model"],
            it["unit_price"],
            it["stock_qty"],
            it["unit_price"] * it["stock_qty"],
        ])

    for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row):
        row[3].number_format = "₹#,##0.00"
        row[5].number_format = "₹#,##0.00"

    for ws in (ws1, ws2):
        ws.freeze_panes = "A2"
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 34)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


@ui.page("/login")
def login_page():
    ui.colors(primary="#1d4ed8", secondary="#0f172a", accent="#16a34a")
    with ui.card().classes("w-full max-w-sm mx-auto mt-24 p-6 shadow-md border border-slate-200"):
        with ui.row().classes("items-center gap-2 mb-2"):
            ui.icon("lock", size="md").classes("text-blue-700")
            ui.label("MotoStock Login").classes("text-xl font-bold text-slate-800")
        ui.label("Enter your shop password to access stock and sales records.").classes("text-xs text-slate-500 mb-4")
        pwd_input = ui.input("Password", password=True, password_toggle_button=True).classes("w-full")

        def try_login():
            if pwd_input.value == APP_PASSWORD:
                app.storage.user["authenticated"] = True
                ui.navigate.to("/")
            else:
                ui.notify("Incorrect password!", type="negative")

        pwd_input.on("keydown.enter", try_login)
        ui.button("Sign In", icon="login", on_click=try_login).classes("w-full mt-4 bg-blue-700 text-white font-semibold")


@ui.page("/")
def main_page():
    if not app.storage.user.get("authenticated", False):
        ui.navigate.to("/login")
        return

    init_db()
    ui.colors(primary="#1d4ed8", secondary="#0f172a", accent="#16a34a")
    today_str = datetime.now().strftime("%Y-%m-%d")

    uploaded_photo_state = {"path": ""}

    def get_item_options():
        with get_conn() as conn:
            rows = conn.execute("SELECT * FROM items ORDER BY name ASC").fetchall()
        return {
            r["id"]: f"{r['name']} ({r['sku']}) — Stock: {r['stock_qty']} | {fmt_inr(r['unit_price'])}"
            for r in rows
        }, {r["id"]: dict(r) for r in rows}

    # Top Header
    with ui.header().classes("bg-slate-900 text-white px-6 py-3 flex items-center justify-between shadow"):
        with ui.row().classes("items-center gap-3"):
            ui.icon("two_wheeler", size="md").classes("text-blue-400")
            with ui.column().classes("gap-0"):
                ui.label("MotoStock — Two-Wheeler Stock, Issue & Sales").classes("text-lg font-bold")
                ui.label("Date-Wise Entry • Manual & Photo Sales Recording • Excel (.xlsx)").classes("text-xs text-slate-300")

        def trigger_excel_download():
            d_from = filter_from.value or ""
            d_to = filter_to.value or ""
            data = generate_excel_bytes(d_from, d_to)
            tag = f"{d_from}_to_{d_to}" if (d_from or d_to) else datetime.now().strftime("%Y%m%d")
            ui.download(data, filename=f"MotoStock_Report_{tag}.xlsx")
            ui.notify("Excel (.xlsx) report downloaded!", type="positive")

        def logout():
            app.storage.user["authenticated"] = False
            ui.navigate.to("/login")

        with ui.row().classes("items-center gap-2"):
            ui.button("Download Excel (.xlsx)", icon="download", on_click=trigger_excel_download).classes(
                "bg-emerald-600 hover:bg-emerald-700 text-white font-semibold"
            )
            ui.button("Logout", icon="logout", on_click=logout).props("flat color=white")

    # Summary KPI Row
    kpi_container = ui.row().classes("w-full max-w-6xl mx-auto px-4 pt-4 grid grid-cols-1 sm:grid-cols-4 gap-3")

    def render_kpis():
        kpi_container.clear()
        with get_conn() as conn:
            total_units = conn.execute("SELECT COALESCE(SUM(stock_qty), 0) FROM items").fetchone()[0]
            today_sales = conn.execute(
                "SELECT COALESCE(SUM(total_amount), 0) FROM transactions WHERE tx_type = 'SALE' AND entry_date = ?",
                (today_str,),
            ).fetchone()[0]
            today_issues = conn.execute(
                "SELECT COALESCE(SUM(qty), 0) FROM transactions WHERE tx_type = 'ISSUE' AND entry_date = ?",
                (today_str,),
            ).fetchone()[0]
            today_entries = conn.execute(
                "SELECT COALESCE(SUM(qty), 0) FROM transactions WHERE tx_type = 'STOCK IN' AND entry_date = ?",
                (today_str,),
            ).fetchone()[0]

        cards = [
            ("Available Stock Units", str(total_units), "inventory_2", "text-blue-700"),
            (f"Sales Today ({today_str})", fmt_inr(today_sales), "payments", "text-emerald-700"),
            ("Workshop Issues Today", f"{today_issues} pcs", "build", "text-amber-700"),
            ("Stock Added Today", f"{today_entries} pcs", "add_box", "text-indigo-700"),
        ]
        with kpi_container:
            for title, val, icon_name, color_cls in cards:
                with ui.card().classes("p-3 border border-slate-200 shadow-sm"):
                    with ui.row().classes("items-center justify-between w-full"):
                        with ui.column().classes("gap-0"):
                            ui.label(title).classes("text-xs text-slate-500 font-medium")
                            ui.label(val).classes(f"text-xl font-bold {color_cls}")
                        ui.icon(icon_name, size="md").classes(color_cls)

    with ui.column().classes("w-full max-w-6xl mx-auto p-4 gap-4"):
        with ui.tabs().classes("w-full bg-white rounded-lg shadow-sm border border-slate-200") as tabs:
            tab_sales = ui.tab("1. Sales & Issue (Manual / Photo)", icon="point_of_sale")
            tab_entry = ui.tab("2. Stock Entry (In)", icon="add_circle")
            tab_records = ui.tab("3. Date-Wise Records", icon="calendar_month")
            tab_stock = ui.tab("4. Current Stock", icon="inventory")

        with ui.tab_panels(tabs, value=tab_sales).classes("w-full bg-transparent p-0"):
            # =========================================================
            # TAB 1: SALES & ISSUE (BOTH MANUAL & PHOTO UPLOAD)
            # =========================================================
            with ui.tab_panel(tab_sales).classes("p-0"):
                with ui.card().classes("w-full p-5 shadow-sm border border-slate-200"):
                    ui.label("Record Sale or Workshop Issue (Manual or Bill Photo)").classes("text-lg font-bold text-slate-800")
                    ui.label("Select a date, enter manually or upload a bill/slip photo, and save.").classes("text-xs text-slate-500 mb-3")

                    with ui.row().classes("w-full gap-4 flex-wrap items-center"):
                        sale_date = ui.input("Entry Date (YYYY-MM-DD)", value=today_str).props("type=date").classes("w-48")
                        tx_mode = ui.radio(["SALE", "ISSUE"], value="SALE").props("inline")
                        entry_method = ui.radio(
                            {"MANUAL": "Manual Entry", "PHOTO": "Photo Bill Upload"},
                            value="MANUAL",
                        ).props("inline")

                    with ui.row().classes("w-full gap-4 mt-3 flex-wrap"):
                        opts, items_map = get_item_options()
                        first_id = next(iter(opts.keys()), None)
                        sale_item = ui.select(opts, value=first_id, label="Select Accessory (Optional for Quick Photo Bill)").props("clearable").classes("min-w-[320px] flex-1")
                        sale_qty = ui.number("Quantity", value=1, min=1, format="%.0f").classes("w-32")
                        sale_price = ui.number(
                            "Unit Price / Bill Total (₹)",
                            value=items_map[first_id]["unit_price"] if first_id else 0.0,
                            min=0,
                            format="%.2f",
                        ).classes("w-48")

                    def on_sale_item_change():
                        _, latest_map = get_item_options()
                        if sale_item.value and sale_item.value in latest_map:
                            sale_price.value = latest_map[sale_item.value]["unit_price"]

                    sale_item.on_value_change(on_sale_item_change)

                    with ui.row().classes("w-full gap-4 mt-2 flex-wrap"):
                        party_input = ui.input("Customer / Mechanic Name").classes("flex-1 min-w-[220px]")
                        ref_input = ui.input("Bill No. / Job Card / Bike Reg No.").classes("flex-1 min-w-[220px]")

                    with ui.column().classes("w-full mt-3 p-3 bg-slate-50 rounded border border-dashed border-slate-300"):
                        ui.label("Upload Bill / Slip Photo (Required for Photo Mode, Optional for Manual)").classes("text-sm font-semibold text-slate-700")
                        photo_status_lbl = ui.label("No photo uploaded yet.").classes("text-xs text-slate-500")

                        async def handle_bill_upload(e):
                            content = await e.file.read()
                            saved_path = save_uploaded_photo(e.file.name, content)
                            uploaded_photo_state["path"] = saved_path
                            photo_status_lbl.text = f"Photo attached: {e.file.name}"
                            photo_status_lbl.classes(replace="text-xs text-emerald-700 font-semibold")
                            ui.notify("Photo uploaded!", type="positive")

                        uploader = ui.upload(
                            label="Choose or Drop Bill Photo (.jpg, .png)",
                            auto_upload=True,
                            on_upload=handle_bill_upload,
                        ).props("accept=image/* flat bordered").classes("w-full max-w-md")

                    def submit_sale_or_issue():
                        d_val = (sale_date.value or "").strip() or today_str
                        t_type = tx_mode.value
                        method = entry_method.value
                        qty = int(sale_qty.value or 1)
                        price = float(sale_price.value or 0)
                        party = (party_input.value or "").strip()
                        ref = (ref_input.value or "").strip()
                        photo_p = uploaded_photo_state["path"]

                        if method == "PHOTO" and not photo_p:
                            ui.notify("Please upload a photo for Photo Bill mode (or switch to Manual Entry).", type="negative")
                            return

                        with get_conn() as conn:
                            if sale_item.value:
                                row = conn.execute("SELECT * FROM items WHERE id = ?", (sale_item.value,)).fetchone()
                                if not row:
                                    ui.notify("Selected item not found.", type="negative")
                                    return
                                if row["stock_qty"] < qty:
                                    ui.notify(f"Not enough stock! Only {row['stock_qty']} available.", type="negative")
                                    return
                                sku = row["sku"]
                                item_name = row["name"]
                                item_id = row["id"]
                                total_amt = (qty * price) if t_type == "SALE" else 0.0
                                conn.execute("UPDATE items SET stock_qty = stock_qty - ? WHERE id = ?", (qty, item_id))
                            else:
                                sku = "PHOTO-BILL"
                                item_name = "Photo Bill Entry"
                                item_id = None
                                total_amt = price if t_type == "SALE" else 0.0

                            conn.execute(
                                """INSERT INTO transactions
                                   (entry_date, tx_type, item_id, sku, item_name, qty, unit_price, total_amount, party_name, ref_no, photo_path, created_at)
                                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                                (
                                    d_val,
                                    t_type,
                                    item_id,
                                    sku,
                                    item_name,
                                    qty,
                                    price,
                                    total_amt,
                                    party,
                                    ref,
                                    photo_p,
                                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                ),
                            )

                        party_input.value = ""
                        ref_input.value = ""
                        uploaded_photo_state["path"] = ""
                        photo_status_lbl.text = "No photo uploaded yet."
                        photo_status_lbl.classes(replace="text-xs text-slate-500")
                        uploader.reset()
                        refresh_all()
                        ui.notify(f"{t_type} recorded for {d_val}!", type="positive")

                    ui.button("Save Sale / Issue Record", icon="check_circle", on_click=submit_sale_or_issue).classes(
                        "mt-4 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold px-6"
                    )

            # =========================================================
            # TAB 2: STOCK ENTRY (IN)
            # =========================================================
            with ui.tab_panel(tab_entry).classes("p-0"):
                with ui.row().classes("w-full gap-4 flex-wrap items-start"):
                    with ui.card().classes("flex-1 min-w-[320px] p-5 shadow-sm border border-slate-200"):
                        ui.label("Add Stock to Existing Accessory").classes("text-lg font-bold text-slate-800 mb-2")
                        in_date = ui.input("Entry Date", value=today_str).props("type=date").classes("w-full")
                        opts2, _ = get_item_options()
                        in_item = ui.select(opts2, value=next(iter(opts2.keys()), None), label="Select Accessory").classes("w-full")
                        in_qty = ui.number("Quantity Received", value=10, min=1, format="%.0f").classes("w-full")
                        in_supplier = ui.input("Supplier Name").classes("w-full")
                        in_invoice = ui.input("Supplier Invoice / Challan No.").classes("w-full")

                        def add_existing_stock():
                            if not in_item.value:
                                ui.notify("Select an item first.", type="negative")
                                return
                            qty = int(in_qty.value or 0)
                            if qty <= 0:
                                ui.notify("Quantity must be greater than 0.", type="negative")
                                return
                            d_val = (in_date.value or "").strip() or today_str
                            with get_conn() as conn:
                                row = conn.execute("SELECT * FROM items WHERE id = ?", (in_item.value,)).fetchone()
                                conn.execute("UPDATE items SET stock_qty = stock_qty + ? WHERE id = ?", (qty, row["id"]))
                                conn.execute(
                                    """INSERT INTO transactions
                                       (entry_date, tx_type, item_id, sku, item_name, qty, unit_price, total_amount, party_name, ref_no, photo_path, created_at)
                                       VALUES (?, 'STOCK IN', ?, ?, ?, ?, ?, ?, ?, ?, '', ?)""",
                                    (
                                        d_val,
                                        row["id"],
                                        row["sku"],
                                        row["name"],
                                        qty,
                                        row["unit_price"],
                                        qty * row["unit_price"],
                                        (in_supplier.value or "").strip(),
                                        (in_invoice.value or "").strip(),
                                        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                    ),
                                )
                            in_supplier.value = ""
                            in_invoice.value = ""
                            refresh_all()
                            ui.notify(f"Added +{qty} units on {d_val}!", type="positive")

                        ui.button("Record Stock In", icon="add", on_click=add_existing_stock).classes(
                            "mt-3 bg-blue-700 text-white font-semibold"
                        )

                    with ui.card().classes("flex-1 min-w-[320px] p-5 shadow-sm border border-slate-200"):
                        ui.label("Add Brand-New Accessory").classes("text-lg font-bold text-slate-800 mb-2")
                        new_date = ui.input("Entry Date", value=today_str).props("type=date").classes("w-full")
                        new_sku = ui.input("Part Code / SKU (e.g. ACC-106)").classes("w-full")
                        new_name = ui.input("Accessory Name (e.g. Side Mirror Set)").classes("w-full")
                        new_bike = ui.input("Compatible Bike Model", value="Universal").classes("w-full")
                        with ui.row().classes("w-full gap-3"):
                            new_price = ui.number("Selling Price (₹)", value=500.0, min=0, format="%.2f").classes("flex-1")
                            new_qty = ui.number("Opening Stock Qty", value=5, min=0, format="%.0f").classes("flex-1")

                        def create_new_item():
                            sku = (new_sku.value or "").strip().upper()
                            name = (new_name.value or "").strip()
                            if not sku or not name:
                                ui.notify("SKU and Accessory Name are required.", type="negative")
                                return
                            qty = int(new_qty.value or 0)
                            price = float(new_price.value or 0)
                            d_val = (new_date.value or "").strip() or today_str
                            try:
                                with get_conn() as conn:
                                    cur = conn.execute(
                                        "INSERT INTO items (sku, name, bike_model, unit_price, stock_qty) VALUES (?, ?, ?, ?, ?)",
                                        (sku, name, (new_bike.value or "Universal").strip(), price, qty),
                                    )
                                    if qty > 0:
                                        conn.execute(
                                            """INSERT INTO transactions
                                               (entry_date, tx_type, item_id, sku, item_name, qty, unit_price, total_amount, party_name, ref_no, photo_path, created_at)
                                               VALUES (?, 'STOCK IN', ?, ?, ?, ?, ?, ?, 'Opening Stock', '', '', ?)""",
                                            (
                                                d_val,
                                                cur.lastrowid,
                                                sku,
                                                name,
                                                qty,
                                                price,
                                                qty * price,
                                                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                            ),
                                        )
                            except sqlite3.IntegrityError:
                                ui.notify("That SKU already exists! Use the left box to add stock to it.", type="negative")
                                return

                            new_sku.value = ""
                            new_name.value = ""
                            refresh_all()
                            ui.notify(f"Created {name} ({sku})!", type="positive")

                        ui.button("Save New Accessory", icon="save", on_click=create_new_item).classes(
                            "mt-3 bg-indigo-700 text-white font-semibold"
                        )

            # =========================================================
            # TAB 3: DATE-WISE RECORDS (WITH DELETE BUTTON)
            # =========================================================
            with ui.tab_panel(tab_records).classes("p-0"):
                with ui.card().classes("w-full p-5 shadow-sm border border-slate-200"):
                    with ui.row().classes("w-full items-end justify-between gap-3 flex-wrap mb-3"):
                        with ui.row().classes("items-end gap-3 flex-wrap"):
                            filter_from = ui.input("From Date", value="").props("type=date clearable").classes("w-44")
                            filter_to = ui.input("To Date", value="").props("type=date clearable").classes("w-44")
                            filter_type = ui.select(
                                ["ALL", "SALE", "ISSUE", "STOCK IN"],
                                value="ALL",
                                label="Record Type",
                            ).classes("w-40")
                            ui.button("Today Only", on_click=lambda: set_today_filter()).props("outline")
                            ui.button("Show All Dates", on_click=lambda: clear_date_filter()).props("flat")

                    records_summary_lbl = ui.label("").classes("text-sm font-semibold text-slate-700 mb-2")
                    records_container = ui.column().classes("w-full")

                    def set_today_filter():
                        filter_from.value = today_str
                        filter_to.value = today_str
                        render_records_table()

                    def clear_date_filter():
                        filter_from.value = ""
                        filter_to.value = ""
                        filter_type.value = "ALL"
                        render_records_table()

                    photo_dialog = ui.dialog()
                    with photo_dialog, ui.card().classes("p-4 max-w-2xl"):
                        dialog_title = ui.label("Uploaded Bill Photo").classes("text-base font-bold mb-2")
                        dialog_img = ui.image("").classes("w-full max-h-[70vh] object-contain rounded")
                        ui.button("Close", on_click=photo_dialog.close).classes("mt-3")

                    def open_photo_preview(path_str: str, label_text: str):
                        if path_str and os.path.exists(path_str):
                            dialog_title.text = label_text
                            dialog_img.set_source(path_str)
                            photo_dialog.open()
                        else:
                            ui.notify("Photo file not found on disk.", type="warning")

                    del_tx_dialog = ui.dialog()
                    del_tx_state = {"id": None}
                    with del_tx_dialog, ui.card().classes("p-5 max-w-md"):
                        ui.label("Delete Record?").classes("text-lg font-bold text-red-700")
                        del_tx_msg = ui.label("").classes("text-sm text-slate-600 mt-1")
                        restore_stock_chk = ui.checkbox("Adjust stock quantity back automatically", value=True).classes("mt-2")

                        def confirm_delete_tx():
                            tx_id = del_tx_state["id"]
                            if not tx_id:
                                return
                            with get_conn() as conn:
                                tx = conn.execute("SELECT * FROM transactions WHERE id = ?", (tx_id,)).fetchone()
                                if tx:
                                    if restore_stock_chk.value and tx["item_id"]:
                                        if tx["tx_type"] in ("SALE", "ISSUE"):
                                            conn.execute("UPDATE items SET stock_qty = stock_qty + ? WHERE id = ?", (tx["qty"], tx["item_id"]))
                                        elif tx["tx_type"] == "STOCK IN":
                                            conn.execute("UPDATE items SET stock_qty = MAX(0, stock_qty - ?) WHERE id = ?", (tx["qty"], tx["item_id"]))
                                    conn.execute("DELETE FROM transactions WHERE id = ?", (tx_id,))
                            del_tx_dialog.close()
                            refresh_all()
                            ui.notify("Record deleted!", type="positive")

                        with ui.row().classes("w-full justify-end gap-2 mt-4"):
                            ui.button("Cancel", on_click=del_tx_dialog.close).props("flat")
                            ui.button("Delete Record", icon="delete", on_click=confirm_delete_tx).classes("bg-red-600 text-white")

                    def ask_delete_tx(tx_row):
                        del_tx_state["id"] = tx_row["id"]
                        del_tx_msg.text = f"Delete {tx_row['tx_type']} for {tx_row['item_name']} (Qty: {tx_row['qty']}) on {tx_row['entry_date']}?"
                        restore_stock_chk.value = True
                        del_tx_dialog.open()

                    def render_records_table():
                        records_container.clear()
                        q = "SELECT * FROM transactions WHERE 1=1"
                        params = []
                        if filter_from.value:
                            q += " AND entry_date >= ?"
                            params.append(filter_from.value)
                        if filter_to.value:
                            q += " AND entry_date <= ?"
                            params.append(filter_to.value)
                        if filter_type.value and filter_type.value != "ALL":
                            q += " AND tx_type = ?"
                            params.append(filter_type.value)
                        q += " ORDER BY entry_date DESC, id DESC"

                        with get_conn() as conn:
                            rows = conn.execute(q, params).fetchall()

                        total_sales_amt = sum(r["total_amount"] for r in rows if r["tx_type"] == "SALE")
                        records_summary_lbl.text = f"Showing {len(rows)} records | Filtered Sales Total: {fmt_inr(total_sales_amt)}"

                        with records_container:
                            if not rows:
                                ui.label("No records found for the selected dates.").classes("text-slate-500 py-4")
                                return

                            with ui.element("table").classes("w-full text-left border-collapse text-sm"):
                                with ui.element("thead").classes("bg-slate-100 text-slate-700 border-b"):
                                    with ui.element("tr"):
                                        for h in ["Date", "Type", "SKU / Item", "Qty", "Amount (₹)", "Party / Ref", "Bill Photo", "Action"]:
                                            ui.element("th").classes("py-2 px-3 font-semibold").add_slot("default", h)
                                with ui.element("tbody"):
                                    for r in rows:
                                        r_dict = dict(r)
                                        badge_cls = (
                                            "bg-emerald-100 text-emerald-800"
                                            if r["tx_type"] == "SALE"
                                            else ("bg-amber-100 text-amber-800" if r["tx_type"] == "ISSUE" else "bg-blue-100 text-blue-800")
                                        )
                                        with ui.element("tr").classes("border-b hover:bg-slate-50"):
                                            with ui.element("td").classes("py-2 px-3 font-medium"):
                                                ui.label(r["entry_date"])
                                            with ui.element("td").classes("py-2 px-3"):
                                                ui.label(r["tx_type"]).classes(f"px-2 py-0.5 rounded text-xs font-bold inline-block {badge_cls}")
                                            with ui.element("td").classes("py-2 px-3"):
                                                ui.label(f"{r['item_name']} ({r['sku']})")
                                            with ui.element("td").classes("py-2 px-3 font-semibold"):
                                                ui.label(str(r["qty"]))
                                            with ui.element("td").classes("py-2 px-3 font-semibold"):
                                                ui.label(fmt_inr(r["total_amount"]) if r["tx_type"] == "SALE" else "—")
                                            with ui.element("td").classes("py-2 px-3 text-slate-600"):
                                                party_txt = " | ".join(x for x in [r["party_name"], r["ref_no"]] if x) or "—"
                                                ui.label(party_txt)
                                            with ui.element("td").classes("py-2 px-3"):
                                                if r["photo_path"]:
                                                    p_path = r["photo_path"]
                                                    p_lbl = f"{r['entry_date']} — {r['item_name']} ({r['ref_no'] or 'Bill'})"
                                                    ui.button(
                                                        "View Photo",
                                                        icon="image",
                                                        on_click=lambda _, p=p_path, l=p_lbl: open_photo_preview(p, l),
                                                    ).props("dense flat color=primary")
                                                else:
                                                    ui.label("Manual").classes("text-xs text-slate-400")
                                            with ui.element("td").classes("py-2 px-3"):
                                                ui.button(
                                                    "Delete",
                                                    icon="delete",
                                                    on_click=lambda _, row_data=r_dict: ask_delete_tx(row_data),
                                                ).props("dense flat color=negative")

                    filter_from.on_value_change(render_records_table)
                    filter_to.on_value_change(render_records_table)
                    filter_type.on_value_change(render_records_table)

            # =========================================================
            # TAB 4: CURRENT STOCK BALANCE (WITH DELETE ITEM BUTTON)
            # =========================================================
            with ui.tab_panel(tab_stock).classes("p-0"):
                with ui.card().classes("w-full p-5 shadow-sm border border-slate-200"):
                    ui.label("Current Available Stock").classes("text-lg font-bold text-slate-800 mb-3")
                    stock_table_container = ui.column().classes("w-full")

                    del_item_dialog = ui.dialog()
                    del_item_state = {"id": None}
                    with del_item_dialog, ui.card().classes("p-5 max-w-md"):
                        ui.label("Delete Accessory from Stock?").classes("text-lg font-bold text-red-700")
                        del_item_msg = ui.label("").classes("text-sm text-slate-600 mt-1")

                        def confirm_delete_item():
                            item_id = del_item_state["id"]
                            if not item_id:
                                return
                            with get_conn() as conn:
                                conn.execute("DELETE FROM items WHERE id = ?", (item_id,))
                            del_item_dialog.close()
                            refresh_all()
                            ui.notify("Accessory deleted from stock!", type="positive")

                        with ui.row().classes("w-full justify-end gap-2 mt-4"):
                            ui.button("Cancel", on_click=del_item_dialog.close).props("flat")
                            ui.button("Delete Item", icon="delete", on_click=confirm_delete_item).classes("bg-red-600 text-white")

                    def ask_delete_item(item_dict):
                        del_item_state["id"] = item_dict["id"]
                        del_item_msg.text = f"Are you sure you want to delete '{item_dict['name']} ({item_dict['sku']})'? Past sales records will stay in your log."
                        del_item_dialog.open()

                    def render_stock_table():
                        stock_table_container.clear()
                        with get_conn() as conn:
                            items = conn.execute("SELECT * FROM items ORDER BY name ASC").fetchall()

                        with stock_table_container:
                            if not items:
                                ui.label("No items in stock. Add items in Tab 2.").classes("text-slate-500 py-4")
                                return

                            with ui.element("table").classes("w-full text-left border-collapse text-sm"):
                                with ui.element("thead").classes("bg-slate-100 text-slate-700 border-b"):
                                    with ui.element("tr"):
                                        for h in ["SKU", "Accessory Name", "Bike Model", "Price (₹)", "Available Qty", "Total Value (₹)", "Action"]:
                                            ui.element("th").classes("py-2 px-3 font-semibold").add_slot("default", h)
                                with ui.element("tbody"):
                                    for it in items:
                                        it_dict = dict(it)
                                        with ui.element("tr").classes("border-b hover:bg-slate-50"):
                                            with ui.element("td").classes("py-2 px-3 font-medium"):
                                                ui.label(it["sku"])
                                            with ui.element("td").classes("py-2 px-3 font-semibold"):
                                                ui.label(it["name"])
                                            with ui.element("td").classes("py-2 px-3 text-slate-600"):
                                                ui.label(it["bike_model"])
                                            with ui.element("td").classes("py-2 px-3"):
                                                ui.label(fmt_inr(it["unit_price"]))
                                            with ui.element("td").classes("py-2 px-3 font-bold"):
                                                ui.label(str(it["stock_qty"]))
                                            with ui.element("td").classes("py-2 px-3"):
                                                ui.label(fmt_inr(it["unit_price"] * it["stock_qty"]))
                                            with ui.element("td").classes("py-2 px-3"):
                                                ui.button(
                                                    "Delete",
                                                    icon="delete",
                                                    on_click=lambda _, item_data=it_dict: ask_delete_item(item_data),
                                                ).props("dense flat color=negative")

    def refresh_all():
        opts, _ = get_item_options()
        sale_item.options = opts
        sale_item.update()
        in_item.options = opts
        in_item.update()
        render_kpis()
        render_records_table()
        render_stock_table()

    refresh_all()


ui.run(
    title="MotoStock — Date-Wise Stock, Issue & Sales",
    host="0.0.0.0",
    port=int(os.environ.get("PORT", 8080)),
    storage_secret="motostock-secret-key-2026",
    reload=False,
)
