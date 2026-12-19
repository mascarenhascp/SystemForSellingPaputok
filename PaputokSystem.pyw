"""PAPUTOKS - stock, orders & accounting (tkinter).

Double-click to run (use PaputokSystem.pyw so no black console window shows).
Everything is saved automatically to paputoks_data.json next to this file.
Product pictures live in the "images" folder, automatic backups in "backups".
Optional: pip install pillow (JPG pictures + cropped thumbnails), openpyxl (Excel export).
"""
import datetime
import glob
import json
import os
import shutil
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "paputoks_data.json")
IMG_DIR = os.path.join(BASE_DIR, "images")        # product pictures are copied here
BACKUP_DIR = os.path.join(BASE_DIR, "backups")    # automatic backups (newest 20 kept)
THUMB_SIZE = 64        # product list pictures are THUMB_SIZE x THUMB_SIZE pixels
LOW_STOCK = 3          # numeric stock at or below this many left shows orange

SEED = {
    "products": [
        ["WHISKEY FOUNTAIN", 1425, "", 185, "", ""],
        ["TUBE FOUNTAIN", 900, "SOLD OUT", 355, "", ""],
        ["PRINGLE FOUNTAIN", 1200, "", 245, "", ""],
        ["BATTERY FOUNTAIN", 1100, "", 255, "", ""],
        ["BATIBOT SMALL", 300, "", 25, "", ""],
        ["BATIBOT MEDIUM", 0, "", 65, "", ""],
        ["HAPPY FLOWER", 500, "", 150, "BUNDLE", ""],
        ["ROMAN C LUSIS", 0, "", 165, "BUNDLE", ""],
        ["5 COLOR LUSIS", 400, "", 100, "", ""],
        ["HIGAD", 600, "", 235, "", ""],
        ["PICCOLO", 0, "", 95, "", ""],
        ["SINTURON 300 ROUNDS", 300, "", 550, "", ""],
        ["3 STAR", 600, "", 225, "", ""],
        ["WHISTLE BOMB 1", 0, "", 35, "", ""],
        ["WHISTLE BOMB 10", 0, "", 300, "", ""],
        ["KWITIS", 0, "SOLD OUT", 1500, "", ""],
    ],
    "orders": [],
    "accounting": {
        "expenses": [["PRODUCT COST", 10085], ["GAS", 1500]],
        "projected": 24700,
        "shareholders": 4,
    },
}


# ---------------------------------------------------------------- helpers
def num(text, default=0.0):
    try:
        return float(str(text).replace(",", "").replace("\u20b1", "").strip())
    except ValueError:
        return default


def stock_num(text):
    """Numeric stock or None (blank / SOLD OUT / words)."""
    try:
        return float(str(text).replace(",", "").strip())
    except ValueError:
        return None


def money(v):
    if v == int(v):
        return f"{int(v):,}"
    return f"{v:,.2f}"


def today():
    return datetime.date.today().isoformat()


def load_thumb(filename, size):
    """PhotoImage of size x size (picture scaled + centre-cropped to fill), or None.
    Pillow gives JPG support and cropping; without it only small PNG/GIF work."""
    if not filename:
        return None
    path = filename if os.path.isabs(filename) else os.path.join(IMG_DIR, filename)
    if not os.path.exists(path):
        return None
    try:
        from PIL import Image, ImageOps, ImageTk
        img = ImageOps.exif_transpose(Image.open(path)).convert("RGBA")
        img = ImageOps.fit(img, (size, size), Image.LANCZOS)
        return ImageTk.PhotoImage(img)
    except ImportError:
        try:
            img = tk.PhotoImage(file=path)
            f = max(1, -(-max(img.width(), img.height()) // size))
            return img.subsample(f, f)
        except tk.TclError:
            return None
    except Exception:
        return None


def sort_key(v):
    if v is None:
        return (1, 0, "")
    if isinstance(v, (int, float)):
        return (0, v, "")
    return (0, 0, str(v).lower())


# ---------------------------------------------------------------- main app
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PAPUTOKS - Stock, Orders & Accounting")
        self.geometry("1150x700")
        self.minsize(900, 520)
        self._loading = True
        self.sort = {"p": ("name", False), "o": ("date", True)}
        self.load()
        self.backup(auto=True)
        self.build_menu()
        self.build_ui()
        self.refresh_all()
        self._loading = False
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.bind("<Control-n>", lambda e: self.edit_order(new=True))
        self.bind("<Control-f>", self.focus_search)

    # ------------------------------------------------------------ data
    def load(self):
        data = None
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                messagebox.showwarning(
                    "Load", "paputoks_data.json could not be read.\n"
                    "Use File > Restore from backup... to get your data back.\nStarting with sample data for now.")
        if data is None:
            data = json.loads(json.dumps(SEED))
        self.apply_data(data)

    def apply_data(self, d):
        self.products = [list(p) + [""] * (6 - len(p)) for p in d["products"]]
        self.orders = d["orders"]
        for o in self.orders:
            o.setdefault("paid", False)
            o.setdefault("date", "")
            o.setdefault("note", "")
        acct = d.get("accounting") or SEED["accounting"]
        self.acct = {
            "expenses": [list(e) for e in acct.get("expenses", [])],
            "projected": acct.get("projected", 0),
            "shareholders": acct.get("shareholders", 1),
        }

    def data(self):
        return {"products": self.products, "orders": self.orders, "accounting": self.acct}

    def save(self):
        tmp = DATA_FILE + ".tmp"           # write-then-replace so a crash can't corrupt the file
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(self.data(), f, indent=2)
        os.replace(tmp, DATA_FILE)

    def backup(self, auto=False):
        if not os.path.exists(DATA_FILE):
            return None
        os.makedirs(BACKUP_DIR, exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = os.path.join(BACKUP_DIR, f"paputoks_{stamp}.json")
        shutil.copy2(DATA_FILE, dest)
        old = sorted(glob.glob(os.path.join(BACKUP_DIR, "paputoks_*.json")))
        for f in old[:-20]:
            try:
                os.remove(f)
            except OSError:
                pass
        return dest

    def restore(self):
        path = filedialog.askopenfilename(initialdir=BACKUP_DIR if os.path.isdir(BACKUP_DIR) else BASE_DIR,
                                          title="Choose a backup to restore",
                                          filetypes=[("Data files", "*.json")])
        if not path:
            return
        try:
            with open(path, encoding="utf-8") as f:
                d = json.load(f)
            d["products"], d["orders"]
        except Exception:
            messagebox.showerror("Restore", "That file isn't a valid PAPUTOKS data file.")
            return
        if not messagebox.askyesno("Restore", "Replace the current data with this backup?\n"
                                   "(Your current data is backed up first.)"):
            return
        self.backup()
        self._loading = True
        self.apply_data(d)
        self.var_proj.set(money(num(self.acct["projected"])))
        self.var_sh.set(str(self.acct["shareholders"]))
        self._loading = False
        self.refresh_all()
        self.flash("Backup restored")

    def on_close(self):
        self.save()
        self.destroy()

    # ------------------------------------------------------------ calculations
    def price_of(self, name):
        for p in self.products:
            if p[0] == name:
                return num(p[3])
        return 0.0  # unknown product counts as 0 (same as the spreadsheet's IFERROR)

    def order_total(self, o):
        return sum(self.price_of(n) * q for n, q in o["items"].items())

    def ordered_qty(self, skip=None):
        """product name -> total quantity across all orders (optionally ignoring one order index)."""
        t = {}
        for i, o in enumerate(self.orders):
            if i == skip:
                continue
            for n, q in o["items"].items():
                t[n] = t.get(n, 0) + q
        return t

    def totals(self):
        total = sum(self.order_total(o) for o in self.orders)
        paid = sum(self.order_total(o) for o in self.orders if o["paid"])
        return total, paid

    # ------------------------------------------------------------ UI skeleton
    def build_menu(self):
        m = tk.Menu(self)
        f = tk.Menu(m, tearoff=0)
        f.add_command(label="Export to Excel...", command=self.export_xlsx)
        f.add_separator()
        f.add_command(label="Backup now", command=lambda: self.flash("Backup saved: " + os.path.basename(self.backup() or "")))
        f.add_command(label="Restore from backup...", command=self.restore)
        f.add_separator()
        f.add_command(label="Quit", command=self.on_close)
        m.add_cascade(label="File", menu=f)
        self.config(menu=m)

    def build_ui(self):
        top = ttk.Frame(self, padding=(8, 8, 8, 0))
        top.pack(fill="x")
        bold = ("TkDefaultFont", 10, "bold")
        self.lbl_orders = ttk.Label(top, font=bold)
        self.lbl_rev = ttk.Label(top, font=bold)
        self.lbl_paid = ttk.Label(top, font=bold, foreground="#1a7f37")
        self.lbl_unpaid = ttk.Label(top, font=bold, foreground="#c62828")
        for l in (self.lbl_orders, self.lbl_rev, self.lbl_paid, self.lbl_unpaid):
            l.pack(side="left", padx=12)
        ttk.Button(top, text="Export to Excel", command=self.export_xlsx).pack(side="right")

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=8)
        self.tab_prod, self.tab_ord = ttk.Frame(self.nb), ttk.Frame(self.nb)
        self.tab_sum, self.tab_acc = ttk.Frame(self.nb), ttk.Frame(self.nb)
        for t, name in ((self.tab_prod, "Products"), (self.tab_ord, "Orders"),
                        (self.tab_sum, "Summary"), (self.tab_acc, "Accounting")):
            self.nb.add(t, text=name)
        self.build_products()
        self.build_orders()
        self.build_summary()
        self.build_accounting()

        self.status = ttk.Label(self, anchor="w", padding=(10, 0, 0, 6), foreground="#555")
        self.status.pack(fill="x")

    def flash(self, msg):
        self.status.config(text=msg)
        self.after(4500, lambda: self.status.config(text=""))

    def focus_search(self, _e=None):
        cur = self.nb.index(self.nb.select())
        e = {0: getattr(self, "e_psearch", None), 1: getattr(self, "e_osearch", None)}.get(cur)
        if e:
            e.focus_set()
            e.select_range(0, "end")

    # ------------------------------------------------------------ sorting helpers
    def set_sort(self, which, col):
        c, rev = self.sort[which]
        self.sort[which] = (col, (not rev) if c == col else False)
        self.refresh_products() if which == "p" else self.refresh_orders()

    def mark_headings(self, tree, which, heads):
        col, rev = self.sort[which]
        for c, h in heads.items():
            tree.heading(c, text=h + ((" \u25bc" if rev else " \u25b2") if c == col else ""))

    # ------------------------------------------------------------ PRODUCTS tab
    P_COLS = ("name", "orig", "stock", "price", "ordered", "left", "note")
    P_HEADS = {"name": "NAME", "orig": "ORIGINAL STOCK PRICE", "stock": "STOCK (CURRENT)",
               "price": "PRICE", "ordered": "ORDERED", "left": "LEFT", "note": "NOTE"}

    def build_products(self):
        bar0 = ttk.Frame(self.tab_prod)
        bar0.pack(fill="x", pady=(6, 0))
        ttk.Label(bar0, text="Search:").pack(side="left", padx=4)
        self.var_psearch = tk.StringVar()
        self.e_psearch = ttk.Entry(bar0, textvariable=self.var_psearch, width=28)
        self.e_psearch.pack(side="left")
        self.var_psearch.trace_add("write", lambda *a: self.refresh_products())
        ttk.Button(bar0, text="x", width=3, command=lambda: self.var_psearch.set("")).pack(side="left", padx=2)
        ttk.Label(bar0, text="LEFT = numeric stock minus ordered (type a number in Stock to track it)",
                  foreground="#666").pack(side="left", padx=12)

        ttk.Style().configure("Prod.Treeview", rowheight=THUMB_SIZE + 8)
        self.thumbs = {}
        self.tp = ttk.Treeview(self.tab_prod, columns=self.P_COLS, show="tree headings",
                               selectmode="browse", style="Prod.Treeview")
        self.tp.heading("#0", text="IMAGE")
        self.tp.column("#0", width=THUMB_SIZE + 22, stretch=False, anchor="center")
        widths = {"name": 240, "orig": 150, "stock": 120, "price": 90, "ordered": 80, "left": 80, "note": 110}
        for c in self.P_COLS:
            self.tp.heading(c, text=self.P_HEADS[c], command=lambda c=c: self.set_sort("p", c))
            self.tp.column(c, width=widths[c], anchor="w" if c in ("name", "note") else "e")
        self.tp.tag_configure("sold", foreground="#c62828")
        self.tp.tag_configure("over", foreground="#c62828")
        self.tp.tag_configure("low", foreground="#e65100")
        self.tp.pack(fill="both", expand=True, padx=4, pady=4)
        self.tp.bind("<Double-1>", lambda e: self.edit_product())
        self.tp.bind("<Return>", lambda e: self.edit_product())
        self.tp.bind("<Delete>", lambda e: self.del_product())
        menu = tk.Menu(self, tearoff=0)
        for label, cmd in (("Edit", self.edit_product), ("Duplicate", self.dup_product),
                           ("Toggle SOLD OUT", self.toggle_soldout), ("Delete", self.del_product)):
            menu.add_command(label=label, command=cmd)
        self.bind_context(self.tp, menu)

        bar = ttk.Frame(self.tab_prod)
        bar.pack(fill="x", pady=4)
        for label, cmd in (("Add product", lambda: self.edit_product(new=True)), ("Edit selected", self.edit_product),
                           ("Duplicate", self.dup_product), ("Toggle SOLD OUT", self.toggle_soldout),
                           ("Delete selected", self.del_product)):
            ttk.Button(bar, text=label, command=cmd).pack(side="left", padx=4)

    def bind_context(self, tree, menu):
        def pop(e):
            row = tree.identify_row(e.y)
            if row:
                tree.selection_set(row)
                menu.tk_popup(e.x_root, e.y_root)
        tree.bind("<Button-3>", pop)
        tree.bind("<Button-2>", pop)

    def refresh_products(self):
        if not hasattr(self, "tp"):
            return
        ordered = self.ordered_qty()
        q = self.var_psearch.get().strip().lower()
        rows = []
        for i, (n, orig, stock, price, note, img) in enumerate(self.products):
            if q and q not in n.lower() and q not in str(note).lower():
                continue
            sn = stock_num(stock)
            left = (sn - ordered.get(n, 0)) if sn is not None else None
            rows.append({"i": i, "name": n, "orig": num(orig), "stock": stock, "price": num(price),
                         "ordered": ordered.get(n, 0), "left": left, "note": note, "img": img})
        col, rev = self.sort["p"]
        rows.sort(key=lambda r: sort_key(r[col]), reverse=rev)
        self.mark_headings(self.tp, "p", self.P_HEADS)
        self.tp.delete(*self.tp.get_children())
        self.thumbs = {}
        for r in rows:
            tags = []
            if str(r["stock"]).strip().upper() == "SOLD OUT":
                tags.append("sold")
            elif r["left"] is not None:
                tags.append("over" if r["left"] < 0 else "low" if r["left"] <= LOW_STOCK else "")
            kw = {}
            t = load_thumb(r["img"], THUMB_SIZE)
            if t:
                self.thumbs[r["i"]] = t   # keep a reference or tkinter drops the picture
                kw["image"] = t
            self.tp.insert("", "end", iid=str(r["i"]), tags=tuple(x for x in tags if x), **kw, values=(
                r["name"], money(r["orig"]) if r["orig"] else "", r["stock"], money(r["price"]),
                money(r["ordered"]) if r["ordered"] else "",
                money(r["left"]) if r["left"] is not None else "", r["note"]))

    def selected(self, tree):
        s = tree.selection()
        return int(s[0]) if s else None

    def edit_product(self, new=False, template=None):
        idx = None if new else self.selected(self.tp)
        if not new and idx is None:
            messagebox.showinfo("Edit", "Select a product first.")
            return
        cur = (list(template) if template else ["", 0, "", 0, "", ""]) if new else list(self.products[idx])
        dlg = Dialog(self, "Add product" if new else "Edit product")
        e_name = dlg.entry("Name", cur[0])
        e_orig = dlg.entry("Original stock price (what you paid)", cur[1])
        e_stock = dlg.entry("Stock (current) - a number to track it, or SOLD OUT", cur[2])
        e_price = dlg.entry("Price", cur[3])
        e_note = dlg.entry("Note (e.g. BUNDLE)", cur[4])

        img_name = {"v": cur[5]}
        ttk.Label(dlg, text="Image").pack(anchor="w", padx=10, pady=(8, 0))
        irow = ttk.Frame(dlg)
        irow.pack(fill="x", padx=10)
        preview = ttk.Label(irow, text="(no image)", width=14, anchor="center")
        preview.pack(side="left")

        def show_preview():
            t = load_thumb(img_name["v"], 90)
            dlg._thumb = t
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
                while os.path.exists(dest):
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
            row = [name, num(e_orig.get()), e_stock.get().strip(), num(e_price.get()),
                   e_note.get().strip(), img_name["v"]]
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

    def dup_product(self):
        idx = self.selected(self.tp)
        if idx is None:
            return
        row = list(self.products[idx])
        names = {p[0].lower() for p in self.products}
        base, n = row[0] + " COPY", 1
        row[0] = base
        while row[0].lower() in names:
            n += 1
            row[0] = f"{base} {n}"
        row[2] = ""
        self.products.append(row)
        self.refresh_all()
        self.flash(f"Duplicated as '{row[0]}' - double-click it to edit")

    def toggle_soldout(self):
        idx = self.selected(self.tp)
        if idx is None:
            return
        p = self.products[idx]
        p[2] = "" if str(p[2]).strip().upper() == "SOLD OUT" else "SOLD OUT"
        self.refresh_all()
        self.tp.selection_set(str(idx))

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

    # ------------------------------------------------------------ ORDERS tab
    O_COLS = ("date", "group", "customer", "items", "total", "status")
    O_HEADS = {"date": "DATE", "group": "GROUP", "customer": "CUSTOMER", "items": "ORDERS",
               "total": "TOTAL", "status": "STATUS"}

    def build_orders(self):
        f = ttk.Frame(self.tab_ord)
        f.pack(fill="x", pady=(6, 0))
        ttk.Label(f, text="Group:").pack(side="left", padx=(4, 2))
        self.group_filter = tk.StringVar(value="ALL")
        self.cb_group = ttk.Combobox(f, textvariable=self.group_filter, state="readonly", width=14)
        self.cb_group.pack(side="left")
        self.cb_group.bind("<<ComboboxSelected>>", lambda e: self.refresh_orders())
        ttk.Label(f, text="Status:").pack(side="left", padx=(10, 2))
        self.status_filter = tk.StringVar(value="ALL")
        cb = ttk.Combobox(f, textvariable=self.status_filter, state="readonly", width=9,
                          values=["ALL", "PAID", "UNPAID"])
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_orders())
        ttk.Label(f, text="Search:").pack(side="left", padx=(10, 2))
        self.var_osearch = tk.StringVar()
        self.e_osearch = ttk.Entry(f, textvariable=self.var_osearch, width=24)
        self.e_osearch.pack(side="left")
        self.var_osearch.trace_add("write", lambda *a: self.refresh_orders())
        ttk.Button(f, text="x", width=3, command=lambda: self.var_osearch.set("")).pack(side="left", padx=2)

        self.to = ttk.Treeview(self.tab_ord, columns=self.O_COLS, show="headings", selectmode="browse")
        widths = {"date": 90, "group": 90, "customer": 150, "items": 480, "total": 90, "status": 80}
        for c in self.O_COLS:
            self.to.heading(c, text=self.O_HEADS[c], command=lambda c=c: self.set_sort("o", c))
            self.to.column(c, width=widths[c], anchor="e" if c == "total" else "w", stretch=(c == "items"))
        self.to.tag_configure("paid", background="#c8e6c9")
        self.to.tag_configure("unpaid", background="#ffcdd2")
        self.to.pack(fill="both", expand=True, padx=4, pady=4)
        self.to.bind("<Double-1>", lambda e: self.edit_order())
        self.to.bind("<Return>", lambda e: self.edit_order())
        self.to.bind("<Delete>", lambda e: self.del_order())
        menu = tk.Menu(self, tearoff=0)
        for label, cmd in (("Edit", self.edit_order), ("Toggle PAID / UNPAID", self.toggle_paid),
                           ("Duplicate", self.dup_order), ("Copy receipt", self.copy_receipt),
                           ("Delete", self.del_order)):
            menu.add_command(label=label, command=cmd)
        self.bind_context(self.to, menu)

        self.lbl_shown = ttk.Label(self.tab_ord, font=("TkDefaultFont", 10, "bold"))
        self.lbl_shown.pack(anchor="w", padx=8)
        bar = ttk.Frame(self.tab_ord)
        bar.pack(fill="x", pady=4)
        for label, cmd in (("Add order (Ctrl+N)", lambda: self.edit_order(new=True)), ("Edit selected", self.edit_order),
                           ("Toggle PAID / UNPAID", self.toggle_paid), ("Duplicate", self.dup_order),
                           ("Copy receipt", self.copy_receipt), ("Delete selected", self.del_order)):
            ttk.Button(bar, text=label, command=cmd).pack(side="left", padx=4)

    def item_summary(self, o):
        return ", ".join(f"{q}x {n}" if q > 1 else n for n, q in o["items"].items())

    def refresh_orders(self):
        if not hasattr(self, "to"):
            return
        groups = sorted({o["group"] for o in self.orders})
        self.cb_group["values"] = ["ALL"] + groups
        if self.group_filter.get() not in ["ALL"] + groups:
            self.group_filter.set("ALL")
        g, st = self.group_filter.get(), self.status_filter.get()
        q = self.var_osearch.get().strip().lower()
        rows = []
        for i, o in enumerate(self.orders):
            summary = self.item_summary(o)
            if g != "ALL" and o["group"] != g:
                continue
            if st != "ALL" and (o["paid"] != (st == "PAID")):
                continue
            if q and q not in o["customer"].lower() and q not in summary.lower() and q not in o.get("note", "").lower():
                continue
            rows.append({"i": i, "date": o["date"], "group": o["group"], "customer": o["customer"],
                         "items": summary, "total": self.order_total(o),
                         "status": "PAID" if o["paid"] else "UNPAID", "paid": o["paid"]})
        col, rev = self.sort["o"]
        rows.sort(key=lambda r: sort_key(r[col]), reverse=rev)
        self.mark_headings(self.to, "o", self.O_HEADS)
        self.to.delete(*self.to.get_children())
        for r in rows:
            self.to.insert("", "end", iid=str(r["i"]), tags=("paid" if r["paid"] else "unpaid",),
                           values=(r["date"], r["group"], r["customer"], r["items"], money(r["total"]), r["status"]))
        shown = sum(r["total"] for r in rows)
        shown_paid = sum(r["total"] for r in rows if r["paid"])
        self.lbl_shown.config(text=f"Showing {len(rows)} order(s):  total {money(shown)}   |   "
                                   f"paid {money(shown_paid)}   |   unpaid {money(shown - shown_paid)}")

    def edit_order(self, new=False, template=None):
        idx = None if new else self.selected(self.to)
        if not new and idx is None:
            messagebox.showinfo("Edit", "Select an order first.")
            return
        base = template if template is not None else (self.orders[idx] if not new else
               {"group": "", "customer": "", "items": {}, "paid": False, "date": today(), "note": ""})
        cur = json.loads(json.dumps(base))
        if new and template is None and self.group_filter.get() != "ALL":
            cur["group"] = self.group_filter.get()
        dlg = Dialog(self, "Add order" if new else "Edit order")
        groups = sorted({o["group"] for o in self.orders})
        cb_g = dlg.combo("Group", groups, cur["group"])
        e_cust = dlg.entry("Customer", cur["customer"])

        r1 = ttk.Frame(dlg)
        r1.pack(fill="x", padx=10, pady=(8, 0))
        ttk.Label(r1, text="Date (YYYY-MM-DD)").pack(side="left")
        e_date = ttk.Entry(r1, width=12)
        e_date.insert(0, cur.get("date") or today())
        e_date.pack(side="left", padx=(4, 12))
        ttk.Label(r1, text="Note").pack(side="left")
        e_note = ttk.Entry(r1, width=34)
        e_note.insert(0, cur.get("note", ""))
        e_note.pack(side="left", padx=4, fill="x", expand=True)

        r2 = ttk.Frame(dlg)
        r2.pack(fill="x", padx=10, pady=(10, 2))
        ttk.Label(r2, text="Find product:").pack(side="left")
        var_find = tk.StringVar()
        e_find = ttk.Entry(r2, textvariable=var_find, width=24)
        e_find.pack(side="left", padx=4)
        ttk.Label(r2, text="use  -  and  +  to set quantities", foreground="#666").pack(side="left", padx=10)

        # scrollable product list
        wrap = ttk.Frame(dlg)
        wrap.pack(fill="both", expand=True, padx=10, pady=4)
        canvas = tk.Canvas(wrap, width=640, height=360, highlightthickness=0)
        sb = ttk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        inner = ttk.Frame(canvas)
        canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        def wheel(e):
            canvas.yview_scroll(-1 if (getattr(e, "delta", 0) > 0 or getattr(e, "num", 0) == 4) else 1, "units")
        canvas.bind("<Enter>", lambda e: [dlg.bind_all(x, wheel) for x in ("<MouseWheel>", "<Button-4>", "<Button-5>")])
        canvas.bind("<Leave>", lambda e: [dlg.unbind_all(x) for x in ("<MouseWheel>", "<Button-4>", "<Button-5>")])
        dlg.bind("<Destroy>", lambda e: [dlg.unbind_all(x) for x in ("<MouseWheel>", "<Button-4>", "<Button-5>")]
                 if e.widget is dlg else None)

        names = [p[0] for p in self.products]
        for n in cur["items"]:     # keep items whose product was deleted so nothing is silently lost
            if n not in names:
                names.append(n)
        others = self.ordered_qty(skip=idx)
        vars_, frames, line_lbls, qty_lbls, left_of, thumbs = {}, {}, {}, {}, {}, []
        lbl_total = ttk.Label(dlg, font=("TkDefaultFont", 12, "bold"))

        def refresh_line(n):
            q = vars_[n].get()
            line_lbls[n].config(text=money(self.price_of(n) * q) if q else "")
            left = left_of[n]
            qty_lbls[n].config(foreground="#c62828" if (left is not None and q > 0 and q > left) else "")
            lbl_total.config(text="Total: " + money(sum(self.price_of(k) * v.get() for k, v in vars_.items())))

        def bump(n, d):
            vars_[n].set(max(0, vars_[n].get() + d))
            refresh_line(n)

        for n in names:
            prod = next((p for p in self.products if p[0] == n), None)
            sold = bool(prod) and str(prod[2]).strip().upper() == "SOLD OUT"
            sn = stock_num(prod[2]) if prod else None
            left_of[n] = (sn - others.get(n, 0)) if sn is not None else None
            vars_[n] = tk.IntVar(value=cur["items"].get(n, 0))
            f = ttk.Frame(inner)
            frames[n] = f
            t = load_thumb(prod[5], 32) if prod else None
            if t:
                thumbs.append(t)
            holder = tk.Frame(f, width=36, height=34)   # fixed slot so rows line up with or without a picture
            holder.pack_propagate(False)
            holder.pack(side="left", padx=(0, 6))
            ttk.Label(holder, image=t or "").pack(expand=True)
            text = f"{n}  ({money(self.price_of(n))})"
            if sold:
                text += "  - SOLD OUT"
            elif left_of[n] is not None:
                text += f"   ({money(left_of[n])} left)"
            ttk.Label(f, text=text, width=46, foreground="#c62828" if sold else "").pack(side="left")
            ttk.Button(f, text="-", width=3, command=lambda n=n: bump(n, -1)).pack(side="left")
            qty_lbls[n] = ttk.Label(f, textvariable=vars_[n], width=4, anchor="center", font=("TkDefaultFont", 10, "bold"))
            qty_lbls[n].pack(side="left")
            ttk.Button(f, text="+", width=3, command=lambda n=n: bump(n, 1)).pack(side="left")
            line_lbls[n] = ttk.Label(f, width=10, anchor="e")
            line_lbls[n].pack(side="left", padx=6)
            f.pack(fill="x", pady=1)
        dlg._thumbs = thumbs   # keep references

        def apply_find(*_):
            q = var_find.get().strip().lower()
            for n in names:
                frames[n].pack_forget()
            for n in names:
                if not q or q in n.lower():
                    frames[n].pack(fill="x", pady=1)
            canvas.yview_moveto(0)
        var_find.trace_add("write", apply_find)

        lbl_total.pack(pady=2)
        paid = tk.BooleanVar(value=cur["paid"])
        ttk.Checkbutton(dlg, text="PAID", variable=paid).pack()
        for n in names:
            refresh_line(n)

        def ok():
            if not cb_g.get().strip() or not e_cust.get().strip():
                messagebox.showerror("Error", "Group and customer are required.", parent=dlg)
                return
            items = {n: v.get() for n, v in vars_.items() if v.get() > 0}
            if not items:
                messagebox.showerror("Error", "Add at least one item (use the + buttons).", parent=dlg)
                return
            d = e_date.get().strip()
            try:
                datetime.date.fromisoformat(d)
            except ValueError:
                messagebox.showerror("Error", "Date must look like 2026-12-19.", parent=dlg)
                return
            over = [n for n in items if left_of[n] is not None and items[n] > left_of[n]]
            if over and not messagebox.askyesno(
                    "Stock", "More than the stock you have left for:\n  " + "\n  ".join(over) + "\n\nSave anyway?", parent=dlg):
                return
            o = {"group": cb_g.get().strip().upper(), "customer": e_cust.get().strip(), "items": items,
                 "paid": paid.get(), "date": d, "note": e_note.get().strip()}
            if new:
                self.orders.append(o)
            else:
                self.orders[idx] = o
            dlg.destroy()
            self.refresh_all()

        dlg.buttons(ok)
        e_find.focus_set()

    def dup_order(self):
        idx = self.selected(self.to)
        if idx is None:
            messagebox.showinfo("Duplicate", "Select an order first.")
            return
        t = json.loads(json.dumps(self.orders[idx]))
        t.update(customer="", paid=False, date=today())
        self.edit_order(new=True, template=t)

    def toggle_paid(self):
        idx = self.selected(self.to)
        if idx is not None:
            self.orders[idx]["paid"] = not self.orders[idx]["paid"]
            self.refresh_all()
            if self.to.exists(str(idx)):
                self.to.selection_set(str(idx))

    def del_order(self):
        idx = self.selected(self.to)
        if idx is not None and messagebox.askyesno("Delete", f"Delete order of {self.orders[idx]['customer']}?"):
            del self.orders[idx]
            self.refresh_all()

    def receipt_text(self, o):
        lines = [f"PAPUTOKS ORDER - {o['customer']} ({o['group']})"]
        if o.get("date"):
            lines.append(f"Date: {o['date']}")
        lines.append("")
        for n, q in o["items"].items():
            lines.append(f"{q} x {n} @ {money(self.price_of(n))} = {money(self.price_of(n) * q)}")
        lines += ["", f"TOTAL: {money(self.order_total(o))}", "STATUS: " + ("PAID" if o["paid"] else "UNPAID")]
        if o.get("note"):
            lines.append("Note: " + o["note"])
        return "\n".join(lines)

    def copy_receipt(self):
        idx = self.selected(self.to)
        if idx is None:
            messagebox.showinfo("Receipt", "Select an order first.")
            return
        self.clipboard_clear()
        self.clipboard_append(self.receipt_text(self.orders[idx]))
        self.update()
        self.flash(f"Receipt for {self.orders[idx]['customer']} copied - paste it into Messenger / Viber")

    # ------------------------------------------------------------ SUMMARY tab
    def build_summary(self):
        f = ttk.Frame(self.tab_sum)
        f.pack(fill="x", pady=(6, 0))
        ttk.Label(f, text="Count orders:").pack(side="left", padx=4)
        self.sum_status = tk.StringVar(value="ALL")
        cb = ttk.Combobox(f, textvariable=self.sum_status, state="readonly", width=9, values=["ALL", "PAID", "UNPAID"])
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_summary())
        ttk.Label(f, text="How many of each product to prepare, split by group.", foreground="#666").pack(side="left", padx=12)
        self.ts = ttk.Treeview(self.tab_sum, show="headings", selectmode="browse")
        self.ts.tag_configure("total", font=("TkDefaultFont", 10, "bold"), background="#eeeeee")
        self.ts.pack(fill="both", expand=True, padx=4, pady=4)

    def summary_data(self, status="ALL"):
        groups = sorted({o["group"] for o in self.orders})
        qty = {}
        for o in self.orders:
            if status != "ALL" and o["paid"] != (status == "PAID"):
                continue
            for n, q in o["items"].items():
                qty.setdefault(n, {}).setdefault(o["group"], 0)
                qty[n][o["group"]] += q
        names = [p[0] for p in self.products] + [n for n in qty if n not in {p[0] for p in self.products}]
        rows = [(n, [qty[n].get(g, 0) for g in groups]) for n in names if n in qty]
        return groups, rows

    def refresh_summary(self):
        if not hasattr(self, "ts"):
            return
        groups, rows = self.summary_data(self.sum_status.get())
        cols = ["name"] + [f"g{i}" for i in range(len(groups))] + ["qty", "rev"]
        self.ts["columns"] = cols
        self.ts.heading("name", text="PRODUCT")
        self.ts.column("name", width=260, anchor="w")
        for i, g in enumerate(groups):
            self.ts.heading(f"g{i}", text=g)
            self.ts.column(f"g{i}", width=90, anchor="e")
        self.ts.heading("qty", text="TOTAL QTY")
        self.ts.column("qty", width=100, anchor="e")
        self.ts.heading("rev", text="REVENUE")
        self.ts.column("rev", width=110, anchor="e")
        self.ts.delete(*self.ts.get_children())
        col_tot = [0] * len(groups)
        tq = tr = 0
        for n, qs in rows:
            q, r = sum(qs), sum(qs) * self.price_of(n)
            tq, tr = tq + q, tr + r
            col_tot = [a + b for a, b in zip(col_tot, qs)]
            self.ts.insert("", "end", values=[n] + [money(x) if x else "" for x in qs] + [money(q), money(r)])
        self.ts.insert("", "end", tags=("total",), values=["TOTAL"] + [money(x) for x in col_tot] + [money(tq), money(tr)])

    # ------------------------------------------------------------ ACCOUNTING tab
    def build_accounting(self):
        t = self.tab_acc
        left = ttk.LabelFrame(t, text=" Expenses ", padding=8)
        left.pack(side="left", fill="both", padx=8, pady=8)
        self.te = ttk.Treeview(left, columns=("name", "amt"), show="headings", height=10, selectmode="browse")
        self.te.heading("name", text="EXPENSE")
        self.te.heading("amt", text="AMOUNT")
        self.te.column("name", width=220)
        self.te.column("amt", width=110, anchor="e")
        self.te.pack(fill="both", expand=True)
        self.te.bind("<Double-1>", lambda e: self.edit_expense())
        self.te.bind("<Delete>", lambda e: self.del_expense())
        b = ttk.Frame(left)
        b.pack(fill="x", pady=(6, 0))
        for label, cmd in (("Add", lambda: self.edit_expense(new=True)), ("Edit", self.edit_expense),
                           ("Delete", self.del_expense)):
            ttk.Button(b, text=label, command=cmd).pack(side="left", padx=2)
        self.lbl_netcost = ttk.Label(left, font=("TkDefaultFont", 11, "bold"))
        self.lbl_netcost.pack(anchor="e", pady=(8, 2))
        self.lbl_stockcost = ttk.Label(left, foreground="#666", wraplength=330, justify="left")
        self.lbl_stockcost.pack(anchor="w", pady=(6, 0))
        ttk.Button(left, text="Set PRODUCT COST from Products list", command=self.set_product_cost).pack(anchor="w", pady=4)

        right = ttk.Frame(t)
        right.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=8)
        inp = ttk.LabelFrame(right, text=" Inputs ", padding=8)
        inp.pack(fill="x")
        ttk.Label(inp, text="Projected net income").grid(row=0, column=0, sticky="w", pady=2)
        self.var_proj = tk.StringVar(value=money(num(self.acct["projected"])))
        ttk.Entry(inp, textvariable=self.var_proj, width=14, justify="right").grid(row=0, column=1, padx=8)
        ttk.Label(inp, text="Number of shareholders").grid(row=1, column=0, sticky="w", pady=2)
        self.var_sh = tk.StringVar(value=str(self.acct["shareholders"]))
        ttk.Spinbox(inp, from_=1, to=99, textvariable=self.var_sh, width=6).grid(row=1, column=1, sticky="w", padx=8)
        self.var_proj.trace_add("write", self.acct_changed)
        self.var_sh.trace_add("write", self.acct_changed)

        res = ttk.LabelFrame(right, text=" Results ", padding=8)
        res.pack(fill="x", pady=10)
        heads = ["", "PROJECTED", "ACTUAL (all orders)", "COLLECTED (paid only)"]
        for c, h in enumerate(heads):
            ttk.Label(res, text=h, font=("TkDefaultFont", 9, "bold")).grid(row=0, column=c, padx=10, pady=2, sticky="e" if c else "w")
        self.acc_rows = ["INCOME", "NET COST", "NET PROFIT", "PROFIT MARGIN", "NET PROFIT PER SHAREHOLDER"]
        self.acc_lbls = {}
        for r, name in enumerate(self.acc_rows, start=1):
            strong = name.startswith("NET PROFIT")
            ttk.Label(res, text=name, font=("TkDefaultFont", 10, "bold" if strong else "normal")).grid(row=r, column=0, sticky="w", padx=10, pady=3)
            for c in (1, 2, 3):
                l = ttk.Label(res, anchor="e", width=18, font=("TkDefaultFont", 10, "bold" if strong else "normal"))
                l.grid(row=r, column=c, padx=10, sticky="e")
                self.acc_lbls[(r, c)] = l
        ttk.Label(right, foreground="#666", wraplength=560, justify="left", text=(
            "Net profit = income - net cost (what your spreadsheet called 'net profit margin'). "
            "PROJECTED uses the figure you type above, ACTUAL uses every order in the Orders tab, "
            "COLLECTED only counts orders marked PAID.")).pack(anchor="w")

    def acct_changed(self, *_):
        if self._loading:
            return
        self.acct["projected"] = num(self.var_proj.get())
        self.acct["shareholders"] = max(1, int(num(self.var_sh.get(), 1)))
        self.refresh_accounting()
        self.save()

    def net_cost(self):
        return sum(num(a) for _, a in self.acct["expenses"])

    def acct_results(self):
        total, paid = self.totals()
        cost = self.net_cost()
        sh = max(1, int(self.acct["shareholders"]))
        out = []
        for income in (num(self.acct["projected"]), total, paid):
            profit = income - cost
            out.append({"income": income, "cost": cost, "profit": profit,
                        "margin": (profit / income * 100) if income else 0, "per": profit / sh})
        return out

    def refresh_accounting(self):
        if not hasattr(self, "te"):
            return
        self.te.delete(*self.te.get_children())
        for i, (n, a) in enumerate(self.acct["expenses"]):
            self.te.insert("", "end", iid=str(i), values=(n, money(num(a))))
        self.lbl_netcost.config(text=f"NET COST:  {money(self.net_cost())}")
        stock = sum(num(p[1]) for p in self.products)
        self.lbl_stockcost.config(text=f"For reference, the 'original stock price' column in Products adds up to {money(stock)}.")
        for c, res in enumerate(self.acct_results(), start=1):
            vals = [money(res["income"]), money(res["cost"]), money(res["profit"]),
                    f"{res['margin']:.1f}%", money(res["per"])]
            for r, v in enumerate(vals, start=1):
                lbl = self.acc_lbls[(r, c)]
                lbl.config(text=v)
                if r in (3, 5):
                    lbl.config(foreground="#c62828" if (res["profit"] < 0) else "#1a7f37")

    def edit_expense(self, new=False):
        idx = None if new else self.selected(self.te)
        if not new and idx is None:
            messagebox.showinfo("Edit", "Select an expense first.")
            return
        cur = ["", 0] if new else self.acct["expenses"][idx]
        dlg = Dialog(self, "Add expense" if new else "Edit expense")
        e_n = dlg.entry("Expense name (e.g. GAS, FOOD, PACKAGING)", cur[0])
        e_a = dlg.entry("Amount", cur[1])

        def ok():
            if not e_n.get().strip():
                messagebox.showerror("Error", "Name is required.", parent=dlg)
                return
            row = [e_n.get().strip().upper(), num(e_a.get())]
            if new:
                self.acct["expenses"].append(row)
            else:
                self.acct["expenses"][idx] = row
            dlg.destroy()
            self.refresh_all()
        dlg.buttons(ok)

    def del_expense(self):
        idx = self.selected(self.te)
        if idx is not None and messagebox.askyesno("Delete", f"Delete expense '{self.acct['expenses'][idx][0]}'?"):
            del self.acct["expenses"][idx]
            self.refresh_all()

    def set_product_cost(self):
        stock = sum(num(p[1]) for p in self.products)
        for e in self.acct["expenses"]:
            if e[0] == "PRODUCT COST":
                if not messagebox.askyesno("Product cost", f"Change PRODUCT COST from {money(num(e[1]))} to {money(stock)}?"):
                    return
                e[1] = stock
                break
        else:
            self.acct["expenses"].insert(0, ["PRODUCT COST", stock])
        self.refresh_all()

    # ------------------------------------------------------------ refresh all
    def refresh_all(self):
        self.refresh_products()
        self.refresh_orders()
        self.refresh_summary()
        self.refresh_accounting()
        total, paid = self.totals()
        self.lbl_orders.config(text=f"Orders: {len(self.orders)}")
        self.lbl_rev.config(text=f"TOTAL REVENUE: {money(total)}")
        self.lbl_paid.config(text=f"Paid: {money(paid)}")
        self.lbl_unpaid.config(text=f"Unpaid: {money(total - paid)}")
        self.save()

    # ------------------------------------------------------------ export
    def export_xlsx(self):
        try:
            from openpyxl import Workbook
            from openpyxl.styles import PatternFill, Font
            from openpyxl.utils import get_column_letter
        except ImportError:
            messagebox.showerror("Export", "Install openpyxl first:  pip install openpyxl")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="PAPUTOKS_export.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        bold = Font(bold=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "Products"
        ws.append(["NAME", "ORIGINAL STOCK PRICE", "STOCK (CURRENT)", "PRICE", "ORDERED", "LEFT", "NOTE"])
        ordered = self.ordered_qty()
        for n, orig, stock, price, note, _img in self.products:
            sn = stock_num(stock)
            ws.append([n, num(orig), stock, num(price), ordered.get(n, 0),
                       (sn - ordered.get(n, 0)) if sn is not None else "", note])

        ws2 = wb.create_sheet("Orders")
        ws2.append(["DATE", "GROUP", "CUSTOMER", "ORDERS", "TOTAL", "STATUS", "NOTE"])
        for o in self.orders:
            ws2.append([o["date"], o["group"], o["customer"], self.item_summary(o), self.order_total(o),
                        "PAID" if o["paid"] else "UNPAID", o.get("note", "")])
            ws2.cell(ws2.max_row, 6).fill = PatternFill("solid", fgColor="C8E6C9" if o["paid"] else "FFCDD2")
        last = ws2.max_row
        ws2.append([])
        ws2.append(["", "", "TOTAL REVENUE", "", f"=SUM(E2:E{last})" if last > 1 else 0])
        ws2.cell(ws2.max_row, 3).font = bold
        ws2.cell(ws2.max_row, 5).font = bold

        ws3 = wb.create_sheet("Summary")
        groups, rows = self.summary_data("ALL")
        ws3.append(["PRODUCT"] + groups + ["TOTAL QTY", "REVENUE"])
        for n, qs in rows:
            ws3.append([n] + qs + [sum(qs), sum(qs) * self.price_of(n)])
        ws3.append(["TOTAL"] + [sum(r[1][i] for r in rows) for i in range(len(groups))] +
                   [sum(sum(r[1]) for r in rows), sum(sum(r[1]) * self.price_of(r[0]) for r in rows)])
        for c in ws3[ws3.max_row]:
            c.font = bold

        ws4 = wb.create_sheet("Accounting")
        total, paid = self.totals()
        n_exp = len(self.acct["expenses"])
        ws4.cell(1, 1, "EXPENSES")
        ws4.cell(1, 2, "AMOUNT")
        for i, (n, a) in enumerate(self.acct["expenses"], start=2):
            ws4.cell(i, 1, n)
            ws4.cell(i, 2, num(a))
        r_cost = 2 + n_exp                      # NET COST row
        ws4.cell(r_cost, 1, "NET COST")
        ws4.cell(r_cost, 2, f"=SUM(B2:B{r_cost - 1})" if n_exp else 0)
        r0 = r_cost + 2                         # header row of the results block (explicit row numbers)
        for c, h in enumerate(["", "PROJECTED", "ACTUAL (all orders)", "COLLECTED (paid only)"], start=1):
            ws4.cell(r0, c, h)
        ws4.cell(r0 + 1, 1, "INCOME")
        for c, v in enumerate([num(self.acct["projected"]), total, paid], start=2):
            ws4.cell(r0 + 1, c, v)
        ws4.cell(r0 + 2, 1, "NET COST")
        ws4.cell(r0 + 3, 1, "NET PROFIT")
        ws4.cell(r0 + 4, 1, "PROFIT MARGIN")
        ws4.cell(r0 + 5, 1, "SHAREHOLDERS")
        ws4.cell(r0 + 5, 2, int(self.acct["shareholders"]))
        ws4.cell(r0 + 6, 1, "NET PROFIT PER SHAREHOLDER")
        for c, L in enumerate("BCD", start=2):
            ws4.cell(r0 + 2, c, f"=$B${r_cost}")
            ws4.cell(r0 + 3, c, f"={L}{r0 + 1}-{L}{r0 + 2}")
            ws4.cell(r0 + 4, c, f"=IF({L}{r0 + 1}=0,0,{L}{r0 + 3}/{L}{r0 + 1})").number_format = "0.0%"
            ws4.cell(r0 + 6, c, f"={L}{r0 + 3}/$B${r0 + 5}")
        for r in (r_cost, r0 + 3, r0 + 6):
            for c in range(1, 5):
                ws4.cell(r, c).font = bold

        for sh in wb.worksheets:
            for col in range(1, sh.max_column + 1):
                sh.column_dimensions[get_column_letter(col)].width = 24
            for c in sh[1]:
                c.font = bold
        ws2.column_dimensions["D"].width = 60
        try:
            wb.save(path)
        except PermissionError:
            messagebox.showerror("Export", "Couldn't save - is that Excel file open? Close it and try again.")
            return
        messagebox.showinfo("Export", f"Saved to {path}")


# ---------------------------------------------------------------- dialog base
class Dialog(tk.Toplevel):
    def __init__(self, parent, title):
        super().__init__(parent)
        self.parent = parent
        self.title(title)
        self.transient(parent)
        self.resizable(False, False)
        self.bind("<Escape>", lambda e: self.destroy())

    def entry(self, label, value):
        ttk.Label(self, text=label).pack(anchor="w", padx=10, pady=(8, 0))
        e = ttk.Entry(self, width=40)
        e.insert(0, value)
        e.pack(padx=10, fill="x")
        return e

    def combo(self, label, values, value):
        ttk.Label(self, text=label + " (pick or type a new one)").pack(anchor="w", padx=10, pady=(8, 0))
        c = ttk.Combobox(self, values=values, width=37)
        c.set(value)
        c.pack(padx=10, fill="x")
        return c

    def buttons(self, ok):
        f = ttk.Frame(self)
        f.pack(pady=10)
        ttk.Button(f, text="Save", command=ok).pack(side="left", padx=6)
        ttk.Button(f, text="Cancel", command=self.destroy).pack(side="left", padx=6)
        self.update_idletasks()          # centre over the main window
        p = self.parent
        x = p.winfo_rootx() + max(0, (p.winfo_width() - self.winfo_width()) // 2)
        y = p.winfo_rooty() + max(0, (p.winfo_height() - self.winfo_height()) // 3)
        self.geometry(f"+{x}+{y}")
        try:
            self.grab_set()
        except tk.TclError:
            self.after(100, self.grab_set)
        self.focus_set()


if __name__ == "__main__":
    App().mainloop()
