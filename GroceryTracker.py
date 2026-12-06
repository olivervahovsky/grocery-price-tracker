"""Offline desktop application for recording grocery purchases."""

import calendar
import os
import sqlite3
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException
from xml.etree.ElementTree import ParseError

from autocomplete import SuggestionEntry
from storage import (Database, EXPORT_HEADERS, PRICE_TYPES, Purchase, export_excel, number,
                     purchase_from_row, read_excel)

RECORD_FIELDS = ("name", "price", "price_type", "amount",
                 "shop_name", "purchase_date")
RECORD_HEADERS = ("Product", "Price", "Price Type", *EXPORT_HEADERS[3:])


BACKGROUND = "#181b21"
SURFACE = "#232831"
BORDER = "#434c5a"
TEXT = "#eef1f6"
MUTED = "#9da8b7"
ACCENT = "#345b8c"
HOVER = "#303a49"


def apply_dark_theme(root):
    root.configure(background=BACKGROUND)
    root.option_add("*Listbox.background", SURFACE)
    root.option_add("*Listbox.foreground", TEXT)
    root.option_add("*Listbox.selectBackground", ACCENT)
    root.option_add("*Listbox.selectForeground", TEXT)
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", background=BACKGROUND, foreground=TEXT, bordercolor=BORDER,
                    lightcolor=BORDER, darkcolor=BORDER, troughcolor=SURFACE,
                    focuscolor=MUTED, selectbackground=ACCENT, selectforeground=TEXT)
    style.configure("TButton", background=SURFACE, padding=(8, 5))
    style.map("TButton", background=[("pressed", ACCENT), ("active", HOVER)],
              foreground=[("disabled", MUTED)])
    for widget in ("TEntry", "TCombobox"):
        style.configure(widget, fieldbackground=SURFACE, foreground=TEXT,
                        insertcolor=TEXT, arrowcolor=TEXT, padding=4)
        style.map(widget, fieldbackground=[("disabled", BACKGROUND), ("readonly", SURFACE)],
                  foreground=[("disabled", MUTED), ("readonly", TEXT)])
    style.configure("Treeview", background=SURFACE, fieldbackground=SURFACE,
                    foreground=TEXT, rowheight=28)
    style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", TEXT)])
    style.configure("Treeview.Heading", background=BACKGROUND, padding=(6, 5))
    style.map("Treeview.Heading", background=[("active", HOVER)])
    style.configure("TScrollbar", background=BORDER, arrowcolor=TEXT)
    style.map("TScrollbar", background=[("active", ACCENT)])



PRICE_CODES = {label: code for code, label in PRICE_TYPES.items()}


def suggested_entry(parent, db, field, variable, *, shop=None, **kwargs):
    def lookup(text):
        return db.suggestions(field, text, shop=shop() if shop is not None else None)

    return SuggestionEntry(parent, variable, lookup,
                           (SURFACE, TEXT, ACCENT, BORDER), **kwargs)


def parse_purchase_date(value):
    raw_date = value.strip()
    try:
        purchase_date = date.fromisoformat(raw_date)
        if purchase_date.isoformat() == raw_date:
            return purchase_date
    except ValueError:
        pass
    raise ValueError("Enter a valid date in YYYY-MM-DD format.")


def amount_for_type(kind, amount):
    if kind != "specific amount":
        return None
    if not amount.strip():
        raise ValueError("Enter an amount.")
    return amount


def date_input(parent, dialog, db, variable):
    frame = ttk.Frame(parent)
    suggested_entry(frame, db, "date", variable, width=14).pack(side="left")
    ttk.Button(frame, text="Calendar…", command=lambda: CalendarPicker(
        dialog, variable)).pack(side="left", padx=(6, 0))
    return frame



def database_path():
    folder = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".local" / "share")
    folder = folder / "GroceryTracker"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / "GroceryTracker.sqlite3"


class CalendarPicker(tk.Toplevel):
    def __init__(self, parent, variable):
        super().__init__(parent)
        self.configure(background=BACKGROUND)
        self.title("Choose purchase date")
        self.transient(parent)
        self.resizable(False, False)
        self.variable = variable
        try:
            initial = date.fromisoformat(variable.get())
        except ValueError:
            initial = date.today()
        self.month = initial.replace(day=1)
        self.body = ttk.Frame(self, padding=12)
        self.body.grid()
        self.bind("<Escape>", lambda event: self.dismiss())
        self.render()
        self.grab_set()

    def dismiss(self):
        self.destroy()
        self.master.grab_set()

    def move(self, offset):
        year, month = divmod(self.month.year * 12 + self.month.month - 1 + offset, 12)
        self.month = date(year, month + 1, 1)
        self.render()

    def select(self, selected):
        self.variable.set(selected.isoformat())
        self.dismiss()

    def render(self):
        for child in self.body.winfo_children():
            child.destroy()
        self.protocol("WM_DELETE_WINDOW", self.dismiss)
        previous = ttk.Button(self.body, text="‹", width=4, command=lambda: self.move(-1))
        previous.grid(row=0, column=0)
        following = ttk.Button(self.body, text="›", width=4, command=lambda: self.move(1))
        following.grid(row=0, column=6)
        if self.month == date.min:
            previous.state(["disabled"])
        if self.month == date(9999, 12, 1):
            following.state(["disabled"])
        ttk.Label(self.body, text=self.month.strftime("%B %Y")).grid(row=0, column=1,
                                                                      columnspan=5)
        for column, day in enumerate(calendar.day_abbr):
            ttk.Label(self.body, text=day).grid(row=1, column=column, pady=4)
        for row, week in enumerate(calendar.Calendar().monthdayscalendar(
                self.month.year, self.month.month), start=2):
            for column, day in enumerate(week):
                if day:
                    selected = self.month.replace(day=day)
                    ttk.Button(self.body, text=str(day), width=4,
                               command=lambda value=selected: self.select(value)).grid(
                                   row=row, column=column, padx=1, pady=1)
        ttk.Button(self.body, text="Today", command=lambda: self.select(date.today())).grid(
            row=8, column=0, columnspan=7, pady=(8, 0))


class PurchaseItem:
    def __init__(self, parent, db, index, remove, shop):
        self.db = db
        self.frame = ttk.Frame(parent)
        self.frame.pack(fill="x", pady=(0, 5))
        self.frame.columnconfigure(1, weight=2)
        self.frame.columnconfigure(4, weight=1)
        self.product = tk.StringVar()
        self.price = tk.StringVar()
        self.kind = tk.StringVar(value=PRICE_TYPES["1kg"])
        self.amount = tk.StringVar()

        self.label = ttk.Label(self.frame, text=str(index), width=3)
        self.label.grid(row=0, column=0, sticky="w")
        self.product_field = suggested_entry(
            self.frame, db, "product", self.product, width=24, placeholder="Product",
            on_select=self.fill_from_history, shop=shop,
        )
        price_field = suggested_entry(self.frame, db, "price", self.price, width=11,
                                      placeholder="Price")
        kinds = ttk.Combobox(self.frame, textvariable=self.kind, values=tuple(PRICE_CODES),
                             state="readonly", width=24)
        self.amount_field = suggested_entry(self.frame, db, "amount", self.amount, width=14,
                                            state="disabled", placeholder="Amount")
        self.remove_button = ttk.Button(self.frame, text="Remove", command=lambda: remove(self))
        for column, field in enumerate(
            (self.product_field, price_field, kinds, self.amount_field, self.remove_button), 1
        ):
            field.grid(row=0, column=column, sticky="ew", padx=(0, 6))
        kinds.bind("<<ComboboxSelected>>", self.toggle_amount)

    def fill_from_history(self, product_name):
        purchase = self.db.preferred_purchase(product_name)
        if purchase:
            price, kind, amount = purchase
            self.price.set(str(price))
            self.kind.set(PRICE_TYPES[kind])
            self.amount.set(amount or "")
            self.toggle_amount()

    def toggle_amount(self, event=None):
        if self.kind.get() == PRICE_TYPES["specific amount"]:
            self.amount_field.state(["!disabled"])
        else:
            self.amount_field.state(["disabled"])
        self.amount_field.update_hint()

    def purchase(self, shop, purchase_date):
        product, price = self.product.get().strip(), self.price.get().strip()
        kind = PRICE_CODES[self.kind.get()]
        if not product and not price and kind == "1kg" and not self.amount.get().strip():
            return None
        if not product:
            raise ValueError("Enter a product name.")
        return Purchase(product, number(price, "Price"), kind,
                        amount_for_type(kind, self.amount.get()), shop, purchase_date)


class NewPurchase(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root, background=BACKGROUND)
        self.app = app
        self.items = []
        self.title("New Purchase")
        self.transient(app.root)
        self.geometry("900x475")
        self.minsize(800, 320)
        self.bind("<Escape>", lambda event: self.destroy())
        self.shop = tk.StringVar()
        self.date = tk.StringVar(value=date.today().isoformat())

        body = ttk.Frame(self, padding=16)
        body.pack(fill="both", expand=True)
        details = ttk.Frame(body)
        details.pack(fill="x", pady=(0, 14))
        ttk.Label(details, text="Shop").pack(side="left", padx=(0, 8))
        shop = suggested_entry(details, app.db, "shop", self.shop, width=26)
        shop.pack(side="left", padx=(0, 22))
        ttk.Label(details, text="Date (YYYY-MM-DD)").pack(side="left", padx=(0, 8))
        date_input(details, self, app.db, self.date).pack(side="left")

        actions = ttk.Frame(body)
        actions.pack(side="bottom", fill="x", pady=(10, 0))
        ttk.Button(actions, text="+ Add Item", command=self.add_item).pack(side="left")
        ttk.Button(actions, text="Done", command=self.done).pack(side="right")
        ttk.Button(actions, text="Cancel", command=self.destroy).pack(side="right", padx=8)

        ttk.Label(body, text="For each item, enter its product, price, price type, and amount if applicable.").pack(
            anchor="w", pady=(0, 6)
        )
        area = ttk.Frame(body)
        area.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(area, background=BACKGROUND, highlightthickness=0)
        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(area, orient="vertical", command=self.scroll)
        scrollbar.pack(side="right", fill="y")
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.rows = ttk.Frame(self.canvas)
        self.rows_window = self.canvas.create_window(0, 0, window=self.rows, anchor="nw")
        self.canvas.bind("<Configure>", self.resize_items)
        self.bind("<MouseWheel>", self.wheel)
        self.bind("<Button-4>", self.wheel)
        self.bind("<Button-5>", self.wheel)
        self.add_item(focus=False)
        self.grab_set()
        shop.focus_set()

    def resize_items(self, event):
        self.canvas.itemconfigure(self.rows_window, width=event.width)
        self.update_scroll_region()

    def update_scroll_region(self):
        viewport = self.canvas.winfo_height()
        rows_height = self.rows.winfo_reqheight()
        self.canvas.itemconfigure(self.rows_window, height=rows_height)
        self.canvas.configure(scrollregion=(0, 0, self.canvas.winfo_width(),
                                             max(viewport, rows_height)))
        if rows_height <= viewport:
            self.canvas.yview_moveto(0)

    def scroll(self, *args):
        if self.rows.winfo_height() <= self.canvas.winfo_height():
            return
        focused = self.focus_get()
        if isinstance(focused, SuggestionEntry):
            focused.hide()
        self.canvas.yview(*args)

    def wheel(self, event):
        if event.num in (4, 5):
            steps = -1 if event.num == 4 else 1
        else:
            steps = -max(1, abs(event.delta) // 120) if event.delta > 0 else max(1, abs(event.delta) // 120)
        self.scroll("scroll", steps, "units")

    def add_item(self, focus=True):
        item = PurchaseItem(self.rows, self.app.db, len(self.items) + 1, self.remove_item,
                            self.shop.get)
        self.items.append(item)
        for field in item.frame.winfo_children():
            field.bind("<FocusIn>", lambda event, row=item.frame: self.reveal(row), add=True)
        self.update_remove_buttons()
        self.update_idletasks()
        self.update_scroll_region()
        if focus:
            item.product_field.focus_set()
            self.reveal(item.frame)

    def reveal(self, row):
        height = self.rows.winfo_height()
        if height <= 1:
            return
        top = self.canvas.canvasy(0)
        viewport = self.canvas.winfo_height()
        start, end = row.winfo_y(), row.winfo_y() + row.winfo_height()
        if start < top:
            self.scroll("moveto", start / height)
        elif end > top + viewport:
            self.scroll("moveto", (end - viewport + 5) / height)

    def remove_item(self, item):
        self.items.remove(item)
        item.frame.destroy()
        for index, remaining in enumerate(self.items, 1):
            remaining.label.configure(text=str(index))
        self.update_remove_buttons()
        self.update_idletasks()
        self.update_scroll_region()

    def update_remove_buttons(self):
        state = "normal" if len(self.items) > 1 else "disabled"
        for item in self.items:
            item.remove_button.configure(state=state)

    def done(self):
        try:
            shop = self.shop.get().strip()
            if not shop:
                raise ValueError("Enter a shop.")
            purchase_date = parse_purchase_date(self.date.get())
            purchases = []
            for index, item in enumerate(self.items, 1):
                try:
                    purchase = item.purchase(shop, purchase_date)
                except ValueError as error:
                    raise ValueError(f"Item {index}: {error}") from error
                if purchase is not None:
                    purchases.append((index, purchase))
            if not purchases:
                raise ValueError("Enter at least one item.")

            known = self.app.db.duplicate_keys()
            accepted = []
            for index, purchase in purchases:
                key = purchase.duplicate_key
                if key in known and not messagebox.askyesno(
                    "Possible duplicate detected",
                    f"Item {index}: {purchase.product} · {purchase.price:.2f}\n"
                    "Possible duplicate detected. Save anyway?",
                    parent=self, default="no",
                ):
                    continue
                accepted.append(purchase)
                known.add(key)
            if not accepted:
                return
            self.app.db.save(accepted)
        except (ValueError, sqlite3.Error) as error:
            messagebox.showerror("Could not save purchase", str(error), parent=self)
            return

        self.destroy()
        self.app.refresh()
        self.app.status.set(f"Saved {len(accepted):,} of {len(purchases):,} item(s).")


KEEP_PRICE_TYPE = "Keep existing price type"


class PurchaseForm(tk.Toplevel):
    def __init__(self, app, original=None, *, mode, product_id=None, product_name=""):
        super().__init__(app.root)
        self.configure(background=BACKGROUND)
        self.app = app
        self.original = original
        self.mode = mode
        self.product_id = product_id
        self.title({"update": "Update Purchase", "edit": "Edit Purchase",
                    "bulk": "Edit Product Purchases"}[mode])
        self.transient(app.root)
        self.resizable(False, False)
        self.bind("<Escape>", lambda event: self.destroy())
        body = ttk.Frame(self, padding=20)
        body.grid(sticky="nsew")
        edit = mode == "edit"
        bulk = mode == "bulk"
        if bulk:
            ttk.Label(body, text="Changes apply to all purchases for this product.\n"
                                 "Leave price, date, and shop blank to keep their values.",
                      padding=(0, 0, 0, 8)).grid(row=0, column=0, columnspan=2, sticky="w")
        self.product = tk.StringVar(value=original["name"] if original else product_name)
        self.price = tk.StringVar(value=str(original["price"]) if edit else "")
        kind = PRICE_TYPES[original["price_type"]] if edit else PRICE_TYPES["1kg"]
        self.kind = tk.StringVar(value=KEEP_PRICE_TYPE if bulk else kind)
        self.amount = tk.StringVar(value=(original["amount"] or "") if edit else "")
        default_date = original["purchase_date"] if edit else date.today().isoformat()
        self.date = tk.StringVar(value="" if bulk else default_date)
        self.shop = tk.StringVar(value=original["shop_name"] if original else "")

        product_field = suggested_entry(body, app.db, "product", self.product, width=32)
        self.field(body, 1, "Product", product_field)
        if mode == "update":
            product_field.state(["readonly"])
        price_field = suggested_entry(body, app.db, "price", self.price)
        self.field(body, 2, "New Price" if mode == "update" else "Price", price_field)
        if mode != "update":
            kinds = tuple(PRICE_TYPES.values())
            if bulk:
                kinds = (KEEP_PRICE_TYPE, *kinds)
            kinds = ttk.Combobox(body, textvariable=self.kind, values=kinds, state="readonly")
            self.field(body, 3, "Price Type", kinds)
            self.amount_field = suggested_entry(body, app.db, "amount", self.amount)
            self.field(body, 4, "Amount", self.amount_field)
            kinds.bind("<<ComboboxSelected>>", self.toggle_amount)
            self.toggle_amount()
        self.field(body, 5, "Date (YYYY-MM-DD)", date_input(body, self, app.db, self.date))
        self.field(body, 6, "Shop", suggested_entry(body, app.db, "shop", self.shop))

        actions = ttk.Frame(body)
        actions.grid(row=7, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(actions, text="Cancel", command=self.destroy).pack(side="left", padx=6)
        ttk.Button(actions, text="Save", command=self.save).pack(side="left")
        self.bind("<Return>", lambda event: self.save())
        self.grab_set()
        (price_field if mode == "update" else product_field).focus_set()

    @staticmethod
    def field(parent, row, label, widget):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=(0, 16), pady=5)
        widget.grid(row=row, column=1, sticky="ew", pady=5)

    def toggle_amount(self, event=None):
        enabled = self.kind.get() == PRICE_TYPES["specific amount"]
        self.amount_field.configure(state="normal" if enabled else "disabled")

    def type_and_amount(self):
        kind = PRICE_CODES[self.kind.get()]
        amount = self.amount.get()
        if (kind == "specific amount" and not amount.strip() and self.mode == "edit"
                and self.original["price_type"] == kind and self.original["amount"] is None):
            return kind, None
        return kind, amount_for_type(kind, amount)

    def purchase(self):
        product, shop = self.product.get().strip(), self.shop.get().strip()
        if not product or not shop:
            raise ValueError("Enter both a product and a shop.")
        if self.mode == "update":
            kind, amount = self.original["price_type"], self.original["amount"]
        else:
            kind, amount = self.type_and_amount()
        return Purchase(product, number(self.price.get(), "Price"), kind, amount,
                        shop, parse_purchase_date(self.date.get()))

    def bulk_changes(self):
        product = self.product.get().strip()
        if not product:
            raise ValueError("Enter a product name.")
        changes = {"product": product}
        if self.price.get().strip():
            changes["price"] = number(self.price.get(), "Price")
        if self.date.get().strip():
            changes["date"] = parse_purchase_date(self.date.get())
        if self.shop.get().strip():
            changes["shop"] = self.shop.get().strip()
        if self.kind.get() != KEEP_PRICE_TYPE:
            changes["price_type"], changes["amount"] = self.type_and_amount()
        return changes

    def save(self):
        try:
            if self.mode == "bulk":
                changes = self.bulk_changes()
                if not messagebox.askyesno(
                    "Edit Product Purchases", "Apply these changes to all purchases of this product?",
                    parent=self, default="no",
                ):
                    return
                count = self.app.db.edit_product_purchases(self.product_id, changes)
                status = f"Edited {count:,} purchase record(s)."
            else:
                purchase = self.purchase()
                record_id = self.original["id"] if self.mode == "edit" else None
                check_duplicate = record_id is None or (
                    purchase.duplicate_key != purchase_from_row(self.original).duplicate_key
                )
                if check_duplicate and self.app.db.is_duplicate(purchase, record_id):
                    if not messagebox.askyesno(
                        "Possible duplicate detected", "Possible duplicate detected.\nSave anyway?",
                        parent=self, default="no",
                    ):
                        return
                if record_id is None:
                    self.app.db.save([purchase])
                    status = "Purchase saved."
                else:
                    self.app.db.edit(record_id, purchase)
                    status = "Purchase edited."
        except (ValueError, sqlite3.Error) as error:
            messagebox.showerror("Could not save purchase", str(error), parent=self)
            return
        self.destroy()
        self.app.refresh()
        self.app.status.set(status)


class Tracker:
    def __init__(self, root, db):
        apply_dark_theme(root)
        self.root = root
        self.db = db
        self.status = tk.StringVar()
        self.refresh = lambda: None
        root.title("Grocery Price Tracker")
        root.geometry("1000x600")
        root.minsize(760, 450)
        root.protocol("WM_DELETE_WINDOW", self.close)

        header = ttk.Frame(root, padding=(18, 14))
        header.pack(fill="x")
        ttk.Label(header, text="Grocery Price Tracker", font=("TkDefaultFont", 18, "bold")).pack(
            anchor="w", pady=(0, 10))
        for label, command in (
            ("New Purchase", lambda: NewPurchase(self)),
            ("Search Purchases", self.show_records),
            ("Import Database", self.import_database),
            ("Import Excel", self.import_workbook),
            ("Export Excel", self.export_workbook),
            ("Statistics", self.show_statistics),
            ("Exit", self.close),
        ):
            ttk.Button(header, text=label, command=command).pack(side="left", padx=(0, 5))

        ttk.Separator(root).pack(fill="x", padx=18)
        self.body = ttk.Frame(root, padding=(18, 12))
        self.body.pack(fill="both", expand=True)
        ttk.Label(root, textvariable=self.status, padding=(18, 4)).pack(anchor="w")
        self.show_records()

    def clear(self):
        for child in self.body.winfo_children():
            child.destroy()

    @staticmethod
    def table(parent, headers, widths):
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True, pady=(8, 0))
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tree = ttk.Treeview(frame, columns=headers, show="headings", selectmode="browse")
        tree.grid(row=0, column=0, sticky="nsew")
        for orientation, scroll_option, callback, row, column, sticky in (
            ("vertical", "yscrollcommand", tree.yview, 0, 1, "ns"),
            ("horizontal", "xscrollcommand", tree.xview, 1, 0, "ew"),
        ):
            scrollbar = ttk.Scrollbar(frame, orient=orientation, command=callback)
            scrollbar.grid(row=row, column=column, sticky=sticky)
            tree.configure(**{scroll_option: scrollbar.set})
        for header, width in zip(headers, widths):
            tree.heading(header, text=header)
            tree.column(header, width=width, minwidth=50, anchor="w")
        return tree

    def search_bar(self):
        controls = ttk.Frame(self.body)
        controls.pack(fill="x")
        query = tk.StringVar()
        ttk.Label(controls, text="Product").pack(side="left")
        field = suggested_entry(controls, self.db, "product", query, width=26)
        field.pack(side="left", padx=8)
        return controls, query, field

    def show_records(self):
        self.clear()
        self.status.set("")
        ttk.Label(self.body, text="Search Purchases",
                  font=("TkDefaultFont", 13, "bold")).pack(anchor="w", pady=(0, 8))
        controls, query, field = self.search_bar()
        tree = self.table(self.body, RECORD_HEADERS, (195, 85, 190, 135, 135, 105))
        records = {}
        sort_index = RECORD_FIELDS.index("purchase_date")
        reverse = True

        def sort(index):
            nonlocal sort_index, reverse
            reverse = not reverse if index == sort_index else False
            sort_index = index
            populate()

        def populate():
            selected = tree.selection()
            rows = self.db.records(query.get().strip())
            key = RECORD_FIELDS[sort_index]

            def sort_value(row):
                value = row[key]
                if key == "price_type":
                    value = PRICE_TYPES.get(value, value)
                return value.casefold() if isinstance(value, str) else value

            present = [row for row in rows if row[key] is not None]
            missing = [row for row in rows if row[key] is None]
            ordered = sorted(present, key=sort_value, reverse=reverse) + missing
            for index, header in enumerate(RECORD_HEADERS):
                arrow = (" ▼" if reverse else " ▲") if index == sort_index else ""
                tree.heading(header, text=header + arrow, command=lambda i=index: sort(i))
            tree.delete(*tree.get_children())
            records.clear()
            for row in ordered:
                record_id = str(row["id"])
                records[record_id] = row
                tree.insert("", "end", iid=record_id, values=(
                    row["name"], f'{row["price"]:.2f}',
                    PRICE_TYPES.get(row["price_type"], row["price_type"]),
                    row["amount"] or "", row["shop_name"], row["purchase_date"],
                ))
            if selected and selected[0] in records:
                tree.selection_set(selected[0])
                tree.focus(selected[0])
                tree.see(selected[0])
            self.status.set(f"{len(rows):,} record(s)")

        def open_form(mode):
            selected = tree.selection()
            if selected:
                PurchaseForm(self, records[selected[0]], mode=mode)

        def delete():
            selected = tree.selection()
            if selected and messagebox.askyesno("Delete purchase", "Delete this entry?",
                                                parent=self.root, default="no"):
                try:
                    self.db.delete(int(selected[0]))
                except sqlite3.Error as error:
                    messagebox.showerror("Could not delete purchase", str(error), parent=self.root)
                    return
                populate()

        delete_button = ttk.Button(controls, text="Delete Selected Record", command=delete,
                                   state="disabled")
        delete_button.pack(side="right")
        buttons = [delete_button]
        for label in ("Update", "Edit"):
            button = ttk.Button(controls, text=label, command=lambda mode=label.lower(): open_form(mode),
                                state="disabled")
            button.pack(side="right", padx=6)
            buttons.append(button)

        def selection_changed(event):
            state = "normal" if tree.selection() else "disabled"
            for button in buttons:
                button.configure(state=state)

        tree.bind("<<TreeviewSelect>>", selection_changed)
        ttk.Button(controls, text="Refresh", command=populate).pack(side="left")
        query.trace_add("write", lambda *_: populate())
        self.refresh = populate
        populate()
        field.focus_set()

    def show_statistics(self):
        self.clear()
        ttk.Label(self.body, text="Statistics", font=("TkDefaultFont", 13, "bold")).pack(
            anchor="w")
        ttk.Label(self.body, text="Double-click a product to see its ten most recent prices.").pack(
            anchor="w", pady=(4, 8))
        controls, query, field = self.search_bar()
        tree = self.table(self.body, ("Product", "Lowest Price", "Highest Price",
                                     "Average Price", "Number of Records"),
                          (230, 135, 135, 135, 150))

        def populate():
            tree.delete(*tree.get_children())
            rows = self.db.statistics(query.get().strip())
            for product_id, name, low, high, average, count in rows:
                tree.insert("", "end", iid=str(product_id), values=(
                    name, f"{low:.2f}", f"{high:.2f}", f"{average:.2f}", count,
                ))
            self.status.set(f"{len(rows):,} product(s)")

        def open_recent(event):
            if event.type == tk.EventType.ButtonPress:
                item = tree.identify_row(event.y)
            else:
                item = tree.focus()
            if item:
                self.show_recent_prices(int(item), tree.set(item, "Product"))

        def edit_product():
            selected = tree.selection()
            if selected:
                item = selected[0]
                PurchaseForm(self, mode="bulk", product_id=int(item),
                             product_name=tree.set(item, "Product"))

        edit_button = ttk.Button(controls, text="Edit", command=edit_product, state="disabled")
        edit_button.pack(side="right")
        tree.bind("<<TreeviewSelect>>", lambda event: edit_button.configure(
            state="normal" if tree.selection() else "disabled"
        ))
        tree.bind("<Double-1>", open_recent)
        tree.bind("<Return>", open_recent)
        query.trace_add("write", lambda *_: populate())
        self.refresh = populate
        populate()
        field.focus_set()

    def show_recent_prices(self, product_id, product_name):
        rows = self.db.recent_prices(product_id)
        window = tk.Toplevel(self.root, background=BACKGROUND)
        window.title(f"{product_name} · Recent Prices")
        window.transient(self.root)
        window.minsize(450, 200)
        body = ttk.Frame(window, padding=16)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=f"Recent prices for {product_name}", wraplength=440).pack(anchor="w")
        tree = self.table(body, ("Date", "Price", "Amount"), (125, 85, 200))
        tree.configure(height=max(1, len(rows)))
        standard_amounts = {"1kg": "1 kg", "1ks": "1 piece"}
        for price, purchase_date, kind, amount in rows:
            displayed_amount = standard_amounts.get(kind, amount or "")
            tree.insert("", "end", values=(purchase_date, f"{price:.2f}", displayed_amount))
        ttk.Button(body, text="Close", command=window.destroy).pack(anchor="e", pady=(10, 0))
        window.bind("<Escape>", lambda event: window.destroy())
        window.grab_set()
        tree.focus_set()

    def import_database(self):
        path = filedialog.askopenfilename(
            parent=self.root, title="Import Grocery Price Tracker Database",
            filetypes=[("SQLite databases", ("*.sqlite3", "*.sqlite", "*.db")), ("All files", "*")],
        )
        if not path:
            return
        try:
            imported, skipped = self.db.import_database(path)
        except (OSError, sqlite3.Error, ValueError) as error:
            messagebox.showerror("Database import failed",
                                 f"No purchases were imported.\n\n{error}", parent=self.root)
            return
        self.refresh()
        messagebox.showinfo("Database import complete",
                            f"Imported {imported:,} purchase record(s).\n"
                            f"Already present: {skipped:,}.", parent=self.root)

    def import_workbook(self):
        path = filedialog.askopenfilename(parent=self.root, title="Import Excel",
                                          filetypes=[("Excel workbook", "*.xlsx")])
        if not path:
            return
        try:
            purchases = read_excel(path, date.today())
            known = self.db.duplicate_keys()
            accepted = []
            skipped = 0
            for purchase in purchases:
                key = purchase.duplicate_key
                if key in known and not messagebox.askyesno(
                    "Possible duplicate detected",
                    f"Possible duplicate detected.\n\n{purchase.product} · "
                    f"{purchase.price:.2f} · {purchase.shop} · {purchase.date}\n\nSave anyway?",
                    parent=self.root, default="no",
                ):
                    skipped += 1
                    continue
                accepted.append(purchase)
                known.add(key)
            if accepted:
                self.db.save(accepted)
        except (ValueError, OSError, InvalidFileException, BadZipFile, ParseError,
                KeyError, IndexError, sqlite3.Error) as error:
            messagebox.showerror("Import failed", f"No purchases were imported.\n\n{error}",
                                 parent=self.root)
            return
        self.refresh()
        messagebox.showinfo("Import complete",
                            f"Imported {len(accepted):,} record(s).\n"
                            f"Skipped {skipped:,} duplicate(s).", parent=self.root)

    def export_workbook(self):
        path = filedialog.asksaveasfilename(
            parent=self.root, title="Export Excel", initialfile="PriceHistory.xlsx",
            defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            export_excel(path, self.db.records())
        except (OSError, ValueError, sqlite3.Error) as error:
            messagebox.showerror("Export failed", str(error), parent=self.root)
            return
        self.status.set(f"Exported {Path(path).name}.")

    def close(self):
        self.db.close()
        self.root.destroy()


def main():
    root = tk.Tk()
    try:
        db = Database(database_path())
    except (OSError, sqlite3.Error) as error:
        root.withdraw()
        messagebox.showerror("Could not open database", str(error), parent=root)
        root.destroy()
        return
    Tracker(root, db)
    root.mainloop()


if __name__ == "__main__":
    main()
