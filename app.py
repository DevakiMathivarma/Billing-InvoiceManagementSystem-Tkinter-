import os
import sys
import sqlite3
import subprocess
import shutil
from datetime import datetime, date
from decimal import Decimal, ROUND_HALF_UP

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# External dependency
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle, Paragraph
from reportlab.lib.styles import getSampleStyleSheet

DB_FILE = "billing.db"
INVOICE_DIR = "invoices"

def money(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

def ensure_db():
    con = sqlite3.connect(DB_FILE)
    cur = con.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS invoices(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            inv_number TEXT UNIQUE,
            inv_date TEXT,
            customer_name TEXT,
            customer_phone TEXT,
            subtotal TEXT,
            gst_rate TEXT,
            gst_amount TEXT,
            total TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS invoice_items(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            invoice_id INTEGER,
            description TEXT,
            qty TEXT,
            price TEXT,
            amount TEXT,
            FOREIGN KEY(invoice_id) REFERENCES invoices(id)
        )
    """)
    con.commit()
    con.close()

def next_invoice_number():
    # Simple: INV-YYYYMMDD-### sequence per day
    con = sqlite3.connect(DB_FILE)
    cur = con.cursor()
    today = datetime.now().strftime("%Y%m%d")
    prefix = f"INV-{today}-"
    cur.execute("SELECT inv_number FROM invoices WHERE inv_number LIKE ? ORDER BY inv_number DESC LIMIT 1", (prefix+'%',))
    row = cur.fetchone()
    con.close()
    if not row:
        return f"{prefix}001"
    last = int(row[0].split('-')[-1])
    return f"{prefix}{last+1:03d}"

def generate_pdf(inv, items, out_path):
    """
    inv: dict keys [inv_number, inv_date, customer_name, customer_phone, subtotal, gst_rate, gst_amount, total]
    items: list of dicts [description, qty, price, amount]
    """
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    c = canvas.Canvas(out_path, pagesize=A4)
    W, H = A4

    # Margins
    left = 20*mm
    right = W - 20*mm
    top = H - 20*mm
    y = top

    styles = getSampleStyleSheet()
    title = f"Tax Invoice"
    c.setFont("Helvetica-Bold", 16)
    c.drawString(left, y, title)
    c.setFont("Helvetica", 9)
    y -= 6*mm
    c.drawString(left, y, "Your Shop/Institute Name")
    y -= 5*mm
    c.drawString(left, y, "Address line 1, City, State - PIN")
    y -= 5*mm
    c.drawString(left, y, "Phone: 99999 99999  |  GSTIN: 22AAAAA0000A1Z5")

    # Invoice meta
    y = top - 2*mm
    c.setFont("Helvetica-Bold", 11)
    c.drawRightString(right, y, f"Invoice No: {inv['inv_number']}")
    y -= 5*mm
    c.setFont("Helvetica", 10)
    c.drawRightString(right, y, f"Date: {inv['inv_date']}")

    # Customer box
    y -= 10*mm
    c.setFont("Helvetica-Bold", 11)
    c.drawString(left, y, "Bill To:")
    c.setFont("Helvetica", 10)
    y -= 5*mm
    c.drawString(left, y, f"Name: {inv['customer_name'] or '-'}")
    y -= 5*mm
    c.drawString(left, y, f"Phone: {inv['customer_phone'] or '-'}")
    y -= 8*mm

    # Items table
    data = [["S.No", "Item Description", "Qty", "Price", "Amount"]]
    for i, it in enumerate(items, start=1):
        data.append([
            str(i),
            it["description"],
            str(it["qty"]),
            f"{money(it['price'])}",
            f"{money(it['amount'])}",
        ])

    table = Table(data, colWidths=[15*mm, 85*mm, 20*mm, 25*mm, 25*mm])
    table.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.3, colors.grey),
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#f0f0f0")),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("ALIGN", (2,1), (-1,-1), "RIGHT"),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("FONTSIZE", (0,0), (-1,-1), 9),
    ]))

    tw, th = table.wrapOn(c, right-left, y-40*mm)
    table.drawOn(c, left, y-th)
    y = y - th - 8*mm

    # Totals
    c.setFont("Helvetica", 10)
    c.drawRightString(right-50*mm, y, "Subtotal:")
    c.drawRightString(right, y, f"₹ {money(inv['subtotal'])}")
    y -= 6*mm
    c.drawRightString(right-50*mm, y, f"GST ({inv['gst_rate']}%):")
    c.drawRightString(right, y, f"₹ {money(inv['gst_amount'])}")
    y -= 6*mm
    c.setFont("Helvetica-Bold", 11)
    c.drawRightString(right-50*mm, y, "Grand Total:")
    c.drawRightString(right, y, f"₹ {money(inv['total'])}")

    # Footer
    c.setFont("Helvetica", 8)
    c.drawString(left, 15*mm, "Thank you for your business!")
    c.drawRightString(right, 15*mm, "This is a system-generated invoice.")
    c.showPage()
    c.save()

def open_file(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}"')
    except Exception:
        pass

# ---- Updated printing (reliable on Windows using SumatraPDF; graceful fallbacks) ----
def _find_sumatra():
    """
    Try to locate SumatraPDF.exe in common places or alongside this script.
    Returns the full path if found, else None.
    """
    exe = shutil.which("SumatraPDF.exe") or shutil.which("SumatraPDF")
    if exe:
        return exe

    here = os.path.dirname(os.path.abspath(__file__))
    portable = os.path.join(here, "SumatraPDF.exe")
    if os.path.exists(portable):
        return portable

    candidates = [
        r"C:\Program Files\SumatraPDF\SumatraPDF.exe",
        r"C:\Program Files (x86)\SumatraPDF\SumatraPDF.exe",
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None

def print_file_windows(path):
    """
    Best-effort printing on Windows:
    - Prefer SumatraPDF (silent, reliable)
    - Fallback to os.startfile(..., 'print') if available
    - Else open viewer and ask user to print manually
    """
    if not os.path.exists(path):
        messagebox.showwarning("Print", "PDF not found to print.")
        return

    if sys.platform.startswith("win"):
        sumatra = _find_sumatra()
        if sumatra:
            try:
                subprocess.Popen([sumatra, "-silent", "-print-to-default", path])
                return
            except Exception as e:
                print("Sumatra print failed:", e)

        try:
            os.startfile(path, "print")  # type: ignore[attr-defined]
            return
        except Exception:
            pass

        open_file(path)
        messagebox.showinfo("Print", "Opened PDF. Press Ctrl+P to print.")
    else:
        open_file(path)
        messagebox.showinfo("Print", "Opened PDF. Please print from the viewer.")
# -------------------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Billing & Invoice Management (GST) - Simple")
        self.geometry("980x640")
        self.minsize(950, 620)

        ensure_db()
        os.makedirs(INVOICE_DIR, exist_ok=True)

        self.gst_var = tk.StringVar(value="18")  # default GST%
        self.date_var = tk.StringVar(value=date.today().strftime("%Y-%m-%d"))
        self.cust_name_var = tk.StringVar()
        self.cust_phone_var = tk.StringVar()

        self.item_desc_var = tk.StringVar()
        self.item_qty_var = tk.StringVar(value="1")
        self.item_price_var = tk.StringVar(value="0.00")

        self.subtotal_var = tk.StringVar(value="0.00")
        self.gst_amount_var = tk.StringVar(value="0.00")
        self.total_var = tk.StringVar(value="0.00")

        self._build_ui()
        self._recalc_totals()

    # ---------------- UI ---------------- #
    def _build_ui(self):
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")

        # Invoice Header
        ttk.Label(top, text="Date").grid(row=0, column=0, sticky="w")
        ttk.Entry(top, textvariable=self.date_var, width=12).grid(row=0, column=1, padx=(5, 20))

        ttk.Label(top, text="GST %").grid(row=0, column=2, sticky="w")
        gst_entry = ttk.Entry(top, textvariable=self.gst_var, width=8)
        gst_entry.grid(row=0, column=3, padx=(5, 20))
        gst_entry.bind("<KeyRelease>", lambda e: self._recalc_totals())

        ttk.Label(top, text="Customer Name").grid(row=1, column=0, sticky="w", pady=(6,0))
        ttk.Entry(top, textvariable=self.cust_name_var, width=25).grid(row=1, column=1, padx=(5,20), pady=(6,0))

        ttk.Label(top, text="Customer Phone").grid(row=1, column=2, sticky="w", pady=(6,0))
        ttk.Entry(top, textvariable=self.cust_phone_var, width=20).grid(row=1, column=3, padx=(5,20), pady=(6,0))

        # Items
        mid = ttk.LabelFrame(self, text="Items", padding=10)
        mid.pack(fill="both", expand=True, padx=10, pady=10)

        row = 0
        ttk.Label(mid, text="Description").grid(row=row, column=0, sticky="w")
        ttk.Entry(mid, textvariable=self.item_desc_var, width=40).grid(row=row, column=1, padx=5)
        ttk.Label(mid, text="Qty").grid(row=row, column=2, sticky="w")
        qty_e = ttk.Entry(mid, textvariable=self.item_qty_var, width=8)
        qty_e.grid(row=row, column=3, padx=5)
        qty_e.bind("<KeyRelease>", lambda e: self._recalc_totals())
        ttk.Label(mid, text="Price").grid(row=row, column=4, sticky="w")
        price_e = ttk.Entry(mid, textvariable=self.item_price_var, width=12)
        price_e.grid(row=row, column=5, padx=5)
        price_e.bind("<KeyRelease>", lambda e: self._recalc_totals())

        ttk.Button(mid, text="Add Item", command=self.add_item).grid(row=row, column=6, padx=8)
        ttk.Button(mid, text="Remove Selected", command=self.remove_selected).grid(row=row, column=7, padx=2)

        # Tree
        columns = ("desc","qty","price","amount")
        self.tree = ttk.Treeview(mid, columns=columns, show="headings", height=12)
        for col, w, anchor in (("desc",440,"w"), ("qty",80,"e"), ("price",110,"e"), ("amount",120,"e")):
            self.tree.heading(col, text=col.capitalize())
            self.tree.column(col, width=w, anchor=anchor)
        self.tree.grid(row=row+1, column=0, columnspan=8, sticky="nsew", pady=8)
        mid.rowconfigure(row+1, weight=1)
        mid.columnconfigure(1, weight=1)

        # Totals
        bottom = ttk.Frame(self, padding=(10,0,10,10))
        bottom.pack(fill="x")
        ttk.Label(bottom, text="Subtotal:").grid(row=0, column=0, sticky="e")
        ttk.Label(bottom, textvariable=self.subtotal_var, width=12, anchor="e").grid(row=0, column=1, padx=(5,20))
        ttk.Label(bottom, text="GST Amount:").grid(row=0, column=2, sticky="e")
        ttk.Label(bottom, textvariable=self.gst_amount_var, width=12, anchor="e").grid(row=0, column=3, padx=(5,20))
        ttk.Label(bottom, text="Grand Total:").grid(row=0, column=4, sticky="e")
        ttk.Label(bottom, textvariable=self.total_var, width=12, anchor="e").grid(row=0, column=5, padx=(5,20))

        ttk.Button(bottom, text="Save + PDF", command=self.save_and_pdf).grid(row=0, column=6, padx=6)
        ttk.Button(bottom, text="Print PDF", command=self.print_pdf_last).grid(row=0, column=7, padx=6)
        ttk.Button(bottom, text="Daily Report", command=self.daily_report_window).grid(row=0, column=8, padx=6)
        ttk.Button(bottom, text="Monthly Report", command=self.monthly_report_window).grid(row=0, column=9, padx=6)

    # --------------- Logic --------------- #
    def _recalc_totals(self):
        subtotal = Decimal("0.00")
        # include the "current" typed item in quick calc (optional)
        try:
            qi = Decimal(self.item_qty_var.get() or "0")
            pi = Decimal(self.item_price_var.get() or "0")
            _ = qi * pi  # not added to subtotal; only tree items are counted
        except Exception:
            pass

        # tree items
        for iid in self.tree.get_children():
            amt = Decimal(self.tree.item(iid, "values")[3])
            subtotal += amt

        try:
            gst_rate = Decimal(self.gst_var.get() or "0")
        except Exception:
            gst_rate = Decimal("0")

        gst_amount = (subtotal * gst_rate / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        total = (subtotal + gst_amount).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        self.subtotal_var.set(f"{subtotal:.2f}")
        self.gst_amount_var.set(f"{gst_amount:.2f}")
        self.total_var.set(f"{total:.2f}")

    def add_item(self):
        desc = self.item_desc_var.get().strip()
        if not desc:
            messagebox.showwarning("Item", "Enter item description.")
            return
        try:
            qty = Decimal(self.item_qty_var.get())
            price = Decimal(self.item_price_var.get())
        except Exception:
            messagebox.showwarning("Item", "Enter valid Qty and Price.")
            return
        if qty <= 0 or price < 0:
            messagebox.showwarning("Item", "Qty must be > 0 and Price ≥ 0.")
            return

        amount = (qty * price).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        self.tree.insert("", "end", values=(desc, f"{qty}", f"{price:.2f}", f"{amount:.2f}"))

        # reset quick fields
        self.item_desc_var.set("")
        self.item_qty_var.set("1")
        self.item_price_var.set("0.00")
        self._recalc_totals()

    def remove_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Remove", "Select a row to remove.")
            return
        for iid in sel:
            self.tree.delete(iid)
        self._recalc_totals()

    def _collect_items(self):
        items = []
        for iid in self.tree.get_children():
            desc, qty, price, amount = self.tree.item(iid, "values")
            items.append({
                "description": desc,
                "qty": Decimal(qty),
                "price": Decimal(price),
                "amount": Decimal(amount)
            })
        return items

    def save_and_pdf(self):
        items = self._collect_items()
        if not items:
            messagebox.showwarning("Invoice", "Add at least one item.")
            return

        try:
            gst_rate = Decimal(self.gst_var.get() or "0")
        except Exception:
            messagebox.showwarning("GST", "Enter a valid GST%.")
            return

        inv_number = next_invoice_number()
        inv_date = self.date_var.get().strip() or date.today().strftime("%Y-%m-%d")
        subtotal = Decimal(self.subtotal_var.get())
        gst_amount = Decimal(self.gst_amount_var.get())
        total = Decimal(self.total_var.get())

        # Save to DB
        con = sqlite3.connect(DB_FILE)
        cur = con.cursor()
        cur.execute("""
            INSERT INTO invoices(inv_number, inv_date, customer_name, customer_phone,
                                 subtotal, gst_rate, gst_amount, total)
            VALUES(?,?,?,?,?,?,?,?)
        """, (inv_number, inv_date, self.cust_name_var.get().strip(),
              self.cust_phone_var.get().strip(),
              f"{subtotal:.2f}", f"{gst_rate}", f"{gst_amount:.2f}", f"{total:.2f}"))
        invoice_id = cur.lastrowid
        for it in items:
            cur.execute("""
                INSERT INTO invoice_items(invoice_id, description, qty, price, amount)
                VALUES(?,?,?,?,?)
            """, (invoice_id, it["description"], f"{it['qty']}", f"{it['price']:.2f}", f"{it['amount']:.2f}"))
        con.commit()
        con.close()

        # PDF
        inv = {
            "inv_number": inv_number, "inv_date": inv_date,
            "customer_name": self.cust_name_var.get().strip(),
            "customer_phone": self.cust_phone_var.get().strip(),
            "subtotal": subtotal, "gst_rate": gst_rate,
            "gst_amount": gst_amount, "total": total
        }
        pdf_path = os.path.join(INVOICE_DIR, f"{inv_number}.pdf")
        generate_pdf(inv, items, pdf_path)

        # open for preview
        open_file(pdf_path)
        messagebox.showinfo("Saved", f"Invoice saved & PDF generated:\n{pdf_path}")

        # remember last path for print action
        self._last_pdf_path = pdf_path

        # clear items for next invoice
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        self._recalc_totals()

    def print_pdf_last(self):
        path = getattr(self, "_last_pdf_path", None)
        if not path or not os.path.exists(path):
            messagebox.showinfo("Print", "No recent PDF found. Please Save + PDF first.")
            return
        print_file_windows(path)

    # ---------------- Reports ---------------- #
    def daily_report_window(self):
        win = tk.Toplevel(self)
        win.title("Daily Sales Report")
        win.geometry("560x420")
        frm = ttk.Frame(win, padding=10)
        frm.pack(fill="both", expand=True)

        date_var = tk.StringVar(value=date.today().strftime("%Y-%m-%d"))
        ttk.Label(frm, text="Date (YYYY-MM-DD):").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=date_var, width=14).grid(row=0, column=1, padx=6)
        ttk.Button(frm, text="Load", command=lambda: self._load_daily(frm, date_var.get())).grid(row=0, column=2, padx=6)

        cols = ("inv_number","customer_name","total")
        tree = ttk.Treeview(frm, columns=cols, show="headings", height=12)
        for c, w in (("inv_number",160),("customer_name",220),("total",120)):
            tree.heading(c, text=c.replace("_"," ").title())
            tree.column(c, width=w, anchor="e" if c=="total" else "w")
        tree.grid(row=1, column=0, columnspan=3, sticky="nsew", pady=8)
        frm.rowconfigure(1, weight=1)
        frm.columnconfigure(1, weight=1)

        sum_var = tk.StringVar(value="Total: ₹0.00 | Invoices: 0")
        ttk.Label(frm, textvariable=sum_var).grid(row=2, column=0, columnspan=3, sticky="w")

        # store widgets to update
        win._daily_tree = tree
        win._sum_var = sum_var
        win._date_var = date_var
        self._load_daily(frm, date_var.get())

    def _load_daily(self, frm, d):
        try:
            # validate date
            datetime.strptime(d, "%Y-%m-%d")
        except ValueError:
            messagebox.showwarning("Date", "Enter date as YYYY-MM-DD")
            return

        con = sqlite3.connect(DB_FILE)
        cur = con.cursor()
        cur.execute("SELECT inv_number, customer_name, total FROM invoices WHERE inv_date = ? ORDER BY inv_number", (d,))
        rows = cur.fetchall()
        cur.execute("SELECT IFNULL(SUM(CAST(total as REAL)),0), COUNT(*) FROM invoices WHERE inv_date = ?", (d,))
        s, c = cur.fetchone()
        con.close()

        tree = frm.master._daily_tree
        for i in tree.get_children():
            tree.delete(i)
        for r in rows:
            tree.insert("", "end", values=(r[0], r[1] or "-", f"{Decimal(str(r[2])):.2f}"))

        frm.master._sum_var.set(f"Total: ₹{Decimal(str(s)):.2f} | Invoices: {c}")

    def monthly_report_window(self):
        win = tk.Toplevel(self)
        win.title("Monthly Sales Report")
        win.geometry("560x420")
        frm = ttk.Frame(win, padding=10)
        frm.pack(fill="both", expand=True)

        month_var = tk.StringVar(value=datetime.now().strftime("%m"))
        year_var = tk.StringVar(value=datetime.now().strftime("%Y"))

        ttk.Label(frm, text="Month (01-12):").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=month_var, width=6).grid(row=0, column=1, padx=6, sticky="w")
        ttk.Label(frm, text="Year (YYYY):").grid(row=0, column=2, sticky="w")
        ttk.Entry(frm, textvariable=year_var, width=8).grid(row=0, column=3, padx=6, sticky="w")
        ttk.Button(frm, text="Load", command=lambda: self._load_monthly(frm, month_var.get(), year_var.get())).grid(row=0, column=4, padx=6)

        cols = ("date","inv_count","total")
        tree = ttk.Treeview(frm, columns=cols, show="headings", height=12)
        for c, w in (("date",120),("inv_count",120),("total",160)):
            tree.heading(c, text=c.replace("_"," ").title())
            tree.column(c, width=w, anchor="e" if c!="date" else "w")
        tree.grid(row=1, column=0, columnspan=5, sticky="nsew", pady=8)
        frm.rowconfigure(1, weight=1)
        frm.columnconfigure(2, weight=1)

        sum_var = tk.StringVar(value="Total: ₹0.00 | Invoices: 0 days aggregated")
        ttk.Label(frm, textvariable=sum_var).grid(row=2, column=0, columnspan=5, sticky="w")

        win._monthly_tree = tree
        win._sum_var = sum_var
        self._load_monthly(frm, month_var.get(), year_var.get())

    def _load_monthly(self, frm, m, y):
        try:
            m_int = int(m)
            y_int = int(y)
            if not (1 <= m_int <= 12 and 2000 <= y_int <= 9999):
                raise ValueError
        except Exception:
            messagebox.showwarning("Month/Year", "Enter valid month (01-12) and year (YYYY).")
            return

        # Query by LIKE 'YYYY-MM-%'
        prefix = f"{y_int:04d}-{m_int:02d}-"
        con = sqlite3.connect(DB_FILE)
        cur = con.cursor()
        cur.execute("""
            SELECT inv_date, COUNT(*), IFNULL(SUM(CAST(total as REAL)),0)
            FROM invoices
            WHERE inv_date LIKE ?
            GROUP BY inv_date
            ORDER BY inv_date
        """, (prefix+'%',))
        rows = cur.fetchall()
        con.close()

        tree = frm.master._monthly_tree
        for i in tree.get_children():
            tree.delete(i)
        sum_total = Decimal("0.00")
        for r in rows:
            day_total = Decimal(str(r[2]))
            sum_total += day_total
            tree.insert("", "end", values=(r[0], r[1], f"{day_total:.2f}"))
        frm.master._sum_var.set(f"Total: ₹{sum_total:.2f} | Days: {len(rows)}")

if __name__ == "__main__":
    App().mainloop()
