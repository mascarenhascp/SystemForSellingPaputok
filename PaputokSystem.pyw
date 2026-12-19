"""PAPUTOKS - stock, price & order calculator (tkinter).

Run:  python PaputokSystem.py
Data is saved automatically to paputoks_data.json next to this script.
"""
import json
import os
import shutil
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "paputoks_data.json")
IMG_DIR = os.path.join(BASE_DIR, "images")  # product pictures are copied here
THUMB_SIZE = 64  # product list pictures are THUMB_SIZE x THUMB_SIZE pixels (change this one number)

SEED = {
    "products": [
        ["WHISKEY FOUNTAIN", 1425, "", 185, ""],
        ["TUBE FOUNTAIN", 900, "SOLD OUT", 355, ""],
        ["PRINGLE FOUNTAIN", 1200, "", 245, ""],
        ["BATTERY FOUNTAIN", 1100, "", 255, ""],
        ["BATIBOT SMALL", 300, "", 25, ""],
        ["BATIBOT MEDIUM", 0, "", 65, ""],
        ["HAPPY FLOWER", 500, "", 150, "BUNDLE"],
        ["ROMAN C LUSIS", 0, "", 165, "BUNDLE"],
        ["5 COLOR LUSIS", 400, "", 100, ""],
        ["HIGAD", 600, "", 235, ""],
        ["PICCOLO", 0, "", 95, ""],
        ["SINTURON 300 ROUNDS", 300, "", 550, ""],
        ["3 STAR", 600, "", 225, ""],
        ["WHISTLE BOMB 1", 0, "", 35, ""],
        ["WHISTLE BOMB 10", 0, "", 300, ""],
        ["KWITIS", 0, "SOLD OUT", 1500, ""],
    ],
    "orders": [
        {"group": "DASMA", "customer": "BOSS DENNIS", "paid": False,
         "items": {"WHISKEY FOUNTAIN": 1, "PRINGLE FOUNTAIN": 1, "BATTERY FOUNTAIN": 1}},
        {"group": "DASMA", "customer": "KUYA DAR", "paid": False,
         "items": {"PRINGLE FOUNTAIN": 2}},
        {"group": "BACOOR", "customer": "DADAY", "paid": False,
         "items": {"TUBE FOUNTAIN": 2, "BATTERY FOUNTAIN": 1, "ROMAN C LUSIS": 1, "5 COLOR LUSIS": 1}},
        {"group": "BACOOR", "customer": "idol 1", "paid": False,
         "items": {"KWITIS": 1, "TUBE FOUNTAIN": 3, "PRINGLE FOUNTAIN": 1,
                   "BATTERY FOUNTAIN": 2, "BATIBOT MEDIUM": 5}},
        {"group": "BACOOR", "customer": "idol 2", "paid": False,
         "items": {"ROMAN C LUSIS": 3, "5 COLOR LUSIS": 3, "BATTERY FOUNTAIN": 1}},
    ],
}


def num(text, default=0.0):
    try:
        return float(str(text).replace(",", "").strip())
    except ValueError:
        return default


def money(v):
    return f"{v:,.2f}".rstrip("0").rstrip(".") if v != int(v) else f"{int(v):,}"


def load_thumb(filename, size):
    """Return a PhotoImage fitted into size x size, or None. Uses Pillow if installed (needed for JPG)."""
    if not filename:
        return None
    path = filename if os.path.isabs(filename) else os.path.join(IMG_DIR, filename)
    if not os.path.exists(path):
        return None
    try:
        from PIL import Image, ImageOps, ImageTk
        img = ImageOps.exif_transpose(Image.open(path)).convert("RGBA")
        img = ImageOps.fit(img, (size, size), Image.LANCZOS)  # scale + centre-crop to fill the square
        return ImageTk.PhotoImage(img)
    except ImportError:
        try:  # no Pillow: tkinter alone can only read PNG / GIF
            img = tk.PhotoImage(file=path)
            f = max(1, -(-max(img.width(), img.height()) // size))
            return img.subsample(f, f)
        except tk.TclError:
            return None
    except Exception:
        return None


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PAPUTOKS - Stock & Orders")
        self.geometry("1000x640")
        self.load()
        self.build_ui()
        self.refresh_all()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------- data ----------
    def load(self):
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, encoding="utf-8") as f:
                    d = json.load(f)
                self.products = [list(p) + [""] * (6 - len(p)) for p in d["products"]]
                self.orders = d["orders"]
                return
            except Exception:
                messagebox.showwarning("Load", "Could not read saved data; starting from the spreadsheet values.")
        self.products = [list(p) + [""] for p in SEED["products"]]
        self.orders = json.loads(json.dumps(SEED["orders"]))

    def save(self):
        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump({"products": self.products, "orders": self.orders}, f, indent=2)

    def on_close(self):
        self.save()
        self.destroy()

    def price_of(self, name):
        for p in self.products:
            if p[0] == name:
                return num(p[3])
        return 0.0  # unknown product counts as 0, like the spreadsheet's IFERROR

    def order_total(self, o):
        return sum(self.price_of(n) * q for n, q in o["items"].items())

    # ---------- UI ----------
    def build_ui(self):
        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        self.lbl_stock = ttk.Label(top, font=("TkDefaultFont", 10, "bold"))
        self.lbl_rev = ttk.Label(top, font=("TkDefaultFont", 10, "bold"))
        self.lbl_paid = ttk.Label(top, font=("TkDefaultFont", 10, "bold"), foreground="#1a7f37")
        self.lbl_unpaid = ttk.Label(top, font=("TkDefaultFont", 10, "bold"), foreground="#c62828")
        for l in (self.lbl_stock, self.lbl_rev, self.lbl_paid, self.lbl_unpaid):
            l.pack(side="left", padx=12)
        ttk.Button(top, text="Export to Excel", command=self.export_xlsx).pack(side="right")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.tab_prod = ttk.Frame(nb)
        self.tab_ord = ttk.Frame(nb)
        nb.add(self.tab_prod, text="Products")
        nb.add(self.tab_ord, text="Orders")
        self.build_products()
        self.build_orders()

    def build_products(self):
        cols = ("name", "orig", "stock", "price", "note")
        heads = ("NAME", "ORIGINAL STOCK PRICE", "STOCK (CURRENT)", "PRICE", "NOTE")
        ttk.Style().configure("Prod.Treeview", rowheight=THUMB_SIZE + 8)
        self.thumbs = {}
        self.tp = ttk.Treeview(self.tab_prod, columns=cols, show="tree headings", selectmode="browse",
                               style="Prod.Treeview")
        self.tp.heading("#0", text="IMAGE")
        self.tp.column("#0", width=THUMB_SIZE + 22, stretch=False, anchor="center")
        for c, h, w in zip(cols, heads, (280, 160, 140, 100, 120)):
            self.tp.heading(c, text=h)
            self.tp.column(c, width=w, anchor="w" if c in ("name", "note") else "e")
        self.tp.tag_configure("sold", foreground="#c62828")
        self.tp.pack(fill="both", expand=True, padx=4, pady=4)
        self.tp.bind("<Double-1>", lambda e: self.edit_product())
        bar = ttk.Frame(self.tab_prod)
        bar.pack(fill="x", pady=4)
        ttk.Button(bar, text="Add product", command=lambda: self.edit_product(new=True)).pack(side="left", padx=4)
        ttk.Button(bar, text="Edit selected", command=self.edit_product).pack(side="left", padx=4)
        ttk.Button(bar, text="Delete selected", command=self.del_product).pack(side="left", padx=4)
        ttk.Label(bar, text="(double-click a row to edit; order totals update automatically)").pack(side="left", padx=10)

    def build_orders(self):
        f = ttk.Frame(self.tab_ord)
        f.pack(fill="x", pady=4)
        ttk.Label(f, text="Show group:").pack(side="left", padx=4)
        self.group_filter = tk.StringVar(value="ALL")
        self.cb_group = ttk.Combobox(f, textvariable=self.group_filter, state="readonly", width=18)
        self.cb_group.pack(side="left")
        self.cb_group.bind("<<ComboboxSelected>>", lambda e: self.refresh_orders())

        cols = ("group", "customer", "items", "total", "status")
        heads = ("GROUP", "CUSTOMER", "ORDERS", "TOTAL", "STATUS")
        self.to = ttk.Treeview(self.tab_ord, columns=cols, show="headings", selectmode="browse")
        for c, h, w in zip(cols, heads, (100, 150, 480, 100, 90)):
            self.to.heading(c, text=h)
            self.to.column(c, width=w, anchor="e" if c == "total" else "w")
        self.to.tag_configure("paid", background="#c8e6c9")
        self.to.tag_configure("unpaid", background="#ffcdd2")
        self.to.pack(fill="both", expand=True, padx=4, pady=4)
        self.to.bind("<Double-1>", lambda e: self.edit_order())
        bar = ttk.Frame(self.tab_ord)
        bar.pack(fill="x", pady=4)
        ttk.Button(bar, text="Add order", command=lambda: self.edit_order(new=True)).pack(side="left", padx=4)
        ttk.Button(bar, text="Edit selected", command=self.edit_order).pack(side="left", padx=4)
        ttk.Button(bar, text="Toggle PAID / UNPAID", command=self.toggle_paid).pack(side="left", padx=4)
        ttk.Button(bar, text="Delete selected", command=self.del_order).pack(side="left", padx=4)

    # ---------- refresh ----------
    def refresh_all(self):
        self.refresh_products()
        self.refresh_orders()
        self.save()

    def refresh_products(self):
        self.tp.delete(*self.tp.get_children())
        self.thumbs = {}
        for i, (n, orig, stock, price, note, img) in enumerate(self.products):
            tag = ("sold",) if str(stock).upper() == "SOLD OUT" else ()
            thumb = load_thumb(img, THUMB_SIZE)
            kw = {}
            if thumb:
                self.thumbs[i] = thumb  # keep a reference or tkinter drops the picture
                kw["image"] = thumb
            self.tp.insert("", "end", iid=str(i), tags=tag, **kw,
                           values=(n, money(num(orig)) if orig != "" else "", stock,
                                   money(num(price)), note))

    def refresh_orders(self):
        groups = sorted({o["group"] for o in self.orders})
        self.cb_group["values"] = ["ALL"] + groups
        if self.group_filter.get() not in ["ALL"] + groups:
            self.group_filter.set("ALL")
        sel = self.group_filter.get()
        self.to.delete(*self.to.get_children())
        for i, o in enumerate(self.orders):
            if sel != "ALL" and o["group"] != sel:
                continue
            summary = ", ".join(f"{q}x {n}" if q > 1 else n for n, q in o["items"].items())
            self.to.insert("", "end", iid=str(i), tags=("paid" if o["paid"] else "unpaid",),
                           values=(o["group"], o["customer"], summary,
                                   money(self.order_total(o)), "PAID" if o["paid"] else "UNPAID"))
        total = sum(self.order_total(o) for o in self.orders)
        paid = sum(self.order_total(o) for o in self.orders if o["paid"])
        stock = sum(num(p[1]) for p in self.products)
        self.lbl_stock.config(text=f"Original stock cost: {money(stock)}")
        self.lbl_rev.config(text=f"TOTAL REVENUE: {money(total)}")
        self.lbl_paid.config(text=f"Paid: {money(paid)}")
        self.lbl_unpaid.config(text=f"Unpaid: {money(total - paid)}")

    # ---------- products ----------
    def selected(self, tree):
        s = tree.selection()
        return int(s[0]) if s else None

    def edit_product(self, new=False):
        idx = None if new else self.selected(self.tp)
        if not new and idx is None:
            messagebox.showinfo("Edit", "Select a product first.")
            return
        cur = ["", 0, "", 0, "", ""] if new else list(self.products[idx])
        dlg = Dialog(self, "Add product" if new else "Edit product")
        e_name = dlg.entry("Name", cur[0])
        e_orig = dlg.entry("Original stock price", cur[1])
        e_stock = dlg.entry("Stock (current) - number or SOLD OUT", cur[2])
        e_price = dlg.entry("Price", cur[3])
        e_note = dlg.entry("Note (e.g. BUNDLE)", cur[4])

        # --- image picker ---
        img_name = {"v": cur[5]}  # filename inside the images folder ("" = none)
        ttk.Label(dlg, text="Image").pack(anchor="w", padx=10, pady=(8, 0))
        irow = ttk.Frame(dlg)
        irow.pack(fill="x", padx=10)
        preview = ttk.Label(irow, text="(no image)", width=14, anchor="center")
        preview.pack(side="left")

        def show_preview():
            t = load_thumb(img_name["v"], 90)
            dlg._thumb = t  # keep reference
            preview.config(image=t or "", text="" if t else "(no image)")

        def browse():
            path = filedialog.askopenfilename(parent=dlg, title="Choose product image",
                                              filetypes=[("Images", "*.png *.jpg *.jpeg *.gif *.webp *.bmp"),
                                                         ("All files", "*.*")])
            if not path:
                return
            os.makedirs(IMG_DIR, exist_ok=True)
            fname = os.path.basename(path)
            dest = os.path.join(IMG_DIR, fname)
            if os.path.abspath(path) != os.path.abspath(dest):
                base, ext = os.path.splitext(fname)
                n = 1
                while os.path.exists(dest):  # never overwrite another product's picture
                    dest = os.path.join(IMG_DIR, f"{base}_{n}{ext}")
                    n += 1
                shutil.copy2(path, dest)
            img_name["v"] = os.path.basename(dest)
            show_preview()

        def clear_img():
            img_name["v"] = ""
            show_preview()

        ttk.Button(irow, text="Browse...", command=browse).pack(side="left", padx=6)
        ttk.Button(irow, text="Remove", command=clear_img).pack(side="left")
        show_preview()

        def ok():
            name = e_name.get().strip()
            if not name:
                messagebox.showerror("Error", "Name is required.", parent=dlg)
                return
            if any(p[0].lower() == name.lower() for i, p in enumerate(self.products) if i != idx):
                messagebox.showerror("Error", "That product already exists.", parent=dlg)
                return
            row = [name, num(e_orig.get()), e_stock.get().strip(), num(e_price.get()), e_note.get().strip(), img_name["v"]]
            if new:
                self.products.append(row)
            else:
                old = self.products[idx][0]
                if old != name:  # keep orders pointing at the renamed product
                    for o in self.orders:
                        if old in o["items"]:
                            o["items"][name] = o["items"].pop(old)
                self.products[idx] = row
            dlg.destroy()
            self.refresh_all()

        dlg.buttons(ok)

    def del_product(self):
        idx = self.selected(self.tp)
        if idx is None:
            return
        name = self.products[idx][0]
        used = [o["customer"] for o in self.orders if name in o["items"]]
        msg = f"Delete '{name}'?"
        if used:
            msg += f"\n\nIt is used in orders by: {', '.join(used)}.\nThose orders will count it as 0."
        if messagebox.askyesno("Delete", msg):
            del self.products[idx]
            self.refresh_all()

    # ---------- orders ----------
    def edit_order(self, new=False):
        idx = None if new else self.selected(self.to)
        if not new and idx is None:
            messagebox.showinfo("Edit", "Select an order first.")
            return
        cur = ({"group": "", "customer": "", "items": {}, "paid": False} if new
               else json.loads(json.dumps(self.orders[idx])))
        dlg = Dialog(self, "Add order" if new else "Edit order")
        groups = sorted({o["group"] for o in self.orders})
        cb_g = dlg.combo("Group", groups, cur["group"] or (self.group_filter.get() if self.group_filter.get() != "ALL" else ""))
        e_cust = dlg.entry("Customer", cur["customer"])

        qty = dict(cur["items"])  # product name -> quantity
        names = [p[0] for p in self.products]
        for n in qty:  # keep items whose product was deleted so nothing is silently lost
            if n not in names:
                names.append(n)

        grid = ttk.Frame(dlg)
        grid.pack(padx=10, pady=8)
        lbl_total = ttk.Label(dlg, font=("TkDefaultFont", 12, "bold"))
        vars_ = {}

        def recalc():
            t = sum(self.price_of(n) * v.get() for n, v in vars_.items())
            lbl_total.config(text="Total: " + money(t))

        def bump(n, d):
            vars_[n].set(max(0, vars_[n].get() + d))
            recalc()

        cols = 2  # two columns of products so the window stays short
        per_col = (len(names) + cols - 1) // cols
        for i, n in enumerate(names):
            vars_[n] = tk.IntVar(value=qty.get(n, 0))
            r, c = i % per_col, (i // per_col) * 5
            sold = any(p[0] == n and str(p[2]).upper() == "SOLD OUT" for p in self.products)
            ttk.Label(grid, text=f"{n} ({money(self.price_of(n))})" + (" - SOLD OUT" if sold else ""),
                      width=34, foreground="#c62828" if sold else "").grid(row=r, column=c, sticky="w", padx=(0, 4), pady=1)
            ttk.Button(grid, text="-", width=3, command=lambda n=n: bump(n, -1)).grid(row=r, column=c + 1)
            ttk.Label(grid, textvariable=vars_[n], width=4, anchor="center").grid(row=r, column=c + 2)
            ttk.Button(grid, text="+", width=3, command=lambda n=n: bump(n, 1)).grid(row=r, column=c + 3)
            ttk.Label(grid, text="", width=3).grid(row=r, column=c + 4)

        lbl_total.pack(pady=2)
        paid = tk.BooleanVar(value=cur["paid"])
        ttk.Checkbutton(dlg, text="PAID", variable=paid).pack()
        recalc()

        def ok():
            if not cb_g.get().strip() or not e_cust.get().strip():
                messagebox.showerror("Error", "Group and customer are required.", parent=dlg)
                return
            o = {"group": cb_g.get().strip().upper(), "customer": e_cust.get().strip(),
                 "items": {n: v.get() for n, v in vars_.items() if v.get() > 0}, "paid": paid.get()}
            if new:
                self.orders.append(o)
            else:
                self.orders[idx] = o
            dlg.destroy()
            self.refresh_all()

        dlg.buttons(ok)

    def toggle_paid(self):
        idx = self.selected(self.to)
        if idx is not None:
            self.orders[idx]["paid"] = not self.orders[idx]["paid"]
            self.refresh_all()
            self.to.selection_set(str(idx))

    def del_order(self):
        idx = self.selected(self.to)
        if idx is not None and messagebox.askyesno("Delete", f"Delete order of {self.orders[idx]['customer']}?"):
            del self.orders[idx]
            self.refresh_all()

    # ---------- export ----------
    def export_xlsx(self):
        try:
            from openpyxl import Workbook
            from openpyxl.styles import PatternFill, Font
        except ImportError:
            messagebox.showerror("Export", "Install openpyxl first:  pip install openpyxl")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="PAPUTOKS_export.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Products"
        ws.append(["NAME", "ORIGINAL STOCK PRICE", "STOCK (CURRENT)", "PRICE", "NOTE"])
        for p in self.products:
            ws.append(p[:5])
        ws2 = wb.create_sheet("Orders")
        ws2.append(["GROUP", "CUSTOMER", "ORDERS", "TOTAL", "STATUS"])
        for o in self.orders:
            summary = ", ".join(f"{q}x {n}" for n, q in o["items"].items())
            ws2.append([o["group"], o["customer"], summary, self.order_total(o),
                        "PAID" if o["paid"] else "UNPAID"])
            color = "C8E6C9" if o["paid"] else "FFCDD2"
            ws2.cell(ws2.max_row, 5).fill = PatternFill("solid", fgColor=color)
        ws2.append([])
        ws2.append(["", "TOTAL REVENUE", "", sum(self.order_total(o) for o in self.orders)])
        ws2.cell(ws2.max_row, 2).font = Font(bold=True)
        for sh in (ws, ws2):
            for col in sh.columns:
                sh.column_dimensions[col[0].column_letter].width = 28
        wb.save(path)
        messagebox.showinfo("Export", f"Saved to {path}")


class Dialog(tk.Toplevel):
    def __init__(self, parent, title):
        super().__init__(parent)
        self.title(title)
        self.transient(parent)
        self.grab_set()
        self.resizable(False, False)

    def entry(self, label, value):
        ttk.Label(self, text=label).pack(anchor="w", padx=10, pady=(8, 0))
        e = ttk.Entry(self, width=40)
        e.insert(0, value)
        e.pack(padx=10)
        return e

    def combo(self, label, values, value):
        ttk.Label(self, text=label + " (pick or type a new one)").pack(anchor="w", padx=10, pady=(8, 0))
        c = ttk.Combobox(self, values=values, width=37)
        c.set(value)
        c.pack(padx=10)
        return c

    def buttons(self, ok):
        f = ttk.Frame(self)
        f.pack(pady=10)
        ttk.Button(f, text="Save", command=ok).pack(side="left", padx=6)
        ttk.Button(f, text="Cancel", command=self.destroy).pack(side="left", padx=6)


if __name__ == "__main__":
    App().mainloop()
