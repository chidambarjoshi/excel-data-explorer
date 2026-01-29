import tkinter as tk
from tkinter import ttk, filedialog
from tkcalendar import DateEntry
import pandas as pd
import threading
import math

SORT_UP = " ▲"
SORT_DOWN = " ▼"
FILTER_MARK = " 🔍"


# ============================================================
# Filter Row
# ============================================================

class FilterRow:
    def __init__(self, parent, app, remove_cb):
        self.app = app
        self.remove_cb = remove_cb
        self.column_label = None
        self.filter_type = None
        self.widgets = {}

        self.frame = ttk.Frame(parent)
        self.frame.pack(fill="x", pady=2)

        self.col_cb = ttk.Combobox(
            self.frame,
            values=list(app.column_label_map.keys()),
            state="readonly",
            width=30
        )
        self.col_cb.pack(side="left", padx=5)
        self.col_cb.bind("<<ComboboxSelected>>", self.on_column_change)

        self.value_frame = ttk.Frame(self.frame)
        self.value_frame.pack(side="left", padx=5)

        ttk.Button(self.frame, text="✕", width=2, command=self.remove).pack(side="left")

    def on_column_change(self, _):
        self.column_label = self.col_cb.get()
        self.filter_type = self.app.get_filter_type(self.column_label)
        self.clear_widgets()
        self.app.build_value_widget(self)

    def clear_widgets(self):
        for w in self.value_frame.winfo_children():
            w.destroy()
        self.widgets.clear()

    def remove(self):
        self.frame.destroy()
        self.remove_cb(self)


# ============================================================
# Main App
# ============================================================

class ExcelFilterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Viewer with Filters")
        try:
            self.root.state("zoomed")
        except Exception:
            pass

        self.excel_file = None
        self.df = None
        self.filtered_df = None

        self.current_page = 0
        self.page_size = 300

        self.sort_column = None
        self.sort_ascending = True

        self.filtered_columns = set()
        self.column_order = []

        self.date_columns = set()
        self.unique_values = {}
        self.column_label_map = {}

        self.filter_rows = []
        self.loading_win = None

        self.create_widgets()

    # ========================================================
    # HARD RESET
    # ========================================================

    def reset_app_state_for_new_file(self):
        for r in list(self.filter_rows):
            r.frame.destroy()
        self.filter_rows.clear()

        self.column_label_map.clear()
        self.filtered_columns.clear()
        self.column_order.clear()

        self.sort_column = None
        self.sort_ascending = True
        self.current_page = 0

        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = ()

        self.filtered_count_label.config(text="Filtered Rows: 0")
        self.total_rows_label.config(text="Total Rows: 0")
        self.page_info.config(text="")

    # ========================================================
    # UI
    # ========================================================

    def create_widgets(self):
        top = ttk.Frame(self.root)
        top.pack(fill="x", padx=10, pady=5)

        ttk.Button(top, text="Load Excel", command=self.select_excel).pack(side="left")
        self.file_label = ttk.Label(top, text="No file loaded")
        self.file_label.pack(side="left", padx=10)

        ttk.Label(top, text="Sheet:").pack(side="left", padx=(20, 5))
        self.sheet_combo = ttk.Combobox(top, state="disabled", width=30)
        self.sheet_combo.pack(side="left")
        self.sheet_combo.bind("<<ComboboxSelected>>", self.on_sheet_change)

        self.filter_frame = ttk.LabelFrame(self.root, text="Filters")
        self.filter_frame.pack(fill="x", padx=10)

        self.filter_rows_container = ttk.Frame(self.filter_frame)
        self.filter_rows_container.pack(fill="x")

        ttk.Button(self.filter_frame, text="Add Filter", command=self.add_filter).pack(anchor="w", pady=5)

        actions = ttk.Frame(self.root)
        actions.pack(fill="x", padx=10)

        ttk.Button(actions, text="Apply", command=self.apply_filters).pack(side="left")
        ttk.Button(actions, text="Clear", command=self.clear_filters).pack(side="left")

        self.filtered_count_label = ttk.Label(
            self.root,
            text="Filtered Rows: 0",
            font=("Segoe UI", 12, "bold"),
            anchor="center"
        )
        self.filtered_count_label.pack(fill="x", pady=5)

        ctrl = ttk.Frame(self.root)
        ctrl.pack(fill="x", padx=10)

        ttk.Label(ctrl, text="Rows/Page").pack(side="right", padx=(0, 5))

        self.page_size_combo = ttk.Combobox(
            ctrl,
            values=[50, 100, 200, 300],
            state="readonly",
            width=6
        )
        self.page_size_combo.set(self.page_size)
        self.page_size_combo.pack(side="right", padx=5)
        self.page_size_combo.bind("<<ComboboxSelected>>", self.on_page_size_change)

        ttk.Button(ctrl, text="Manage Columns", command=self.open_column_manager).pack(side="right", padx=10)

        table = ttk.Frame(self.root)
        table.pack(fill="both", expand=True, padx=10)

        self.tree = ttk.Treeview(table, show="headings")
        vsb = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        table.grid_rowconfigure(0, weight=1)
        table.grid_columnconfigure(0, weight=1)

        bottom = ttk.Frame(self.root)
        bottom.pack(fill="x", padx=10, pady=5)

        self.prev_btn = ttk.Button(bottom, text="<< Prev", command=self.prev_page)
        self.prev_btn.pack(side="left")

        self.next_btn = ttk.Button(bottom, text="Next >>", command=self.next_page)
        self.next_btn.pack(side="left", padx=5)

        self.total_rows_label = ttk.Label(
            bottom,
            text="Total Rows: 0",
            font=("Segoe UI", 11, "bold")
        )
        self.total_rows_label.pack(side="left", expand=True)

        self.page_info = ttk.Label(bottom, text="")
        self.page_info.pack(side="right")

    # ========================================================
    # FILTERS
    # ========================================================

    def add_filter(self):
        self.filter_rows.append(FilterRow(self.filter_rows_container, self, self.remove_filter))

    def remove_filter(self, row):
        self.filter_rows.remove(row)

    def clear_filters(self):
        for r in list(self.filter_rows):
            r.remove()
        self.filter_rows.clear()

        self.filtered_columns.clear()
        self.filtered_df = self.df.copy()
        self.current_page = 0

        self.apply_sort()
        self.update_column_headers()
        self.refresh_page()

    def get_filter_type(self, label):
        col = self.column_label_map[label]
        if col in self.date_columns:
            return "date"
        if col in self.unique_values:
            return "list"
        return "text"

    def build_value_widget(self, row):
        col = self.column_label_map[row.column_label]
        if row.filter_type == "date":
            row.widgets["from"] = DateEntry(row.value_frame, width=12)
            row.widgets["to"] = DateEntry(row.value_frame, width=12)
            row.widgets["from"].pack(side="left")
            row.widgets["to"].pack(side="left")
        elif row.filter_type == "list":
            row.widgets["combo"] = ttk.Combobox(
                row.value_frame,
                values=self.unique_values[col],
                state="readonly",
                width=25
            )
            row.widgets["combo"].pack()
        else:
            row.widgets["entry"] = ttk.Entry(row.value_frame, width=25)
            row.widgets["entry"].pack()

    # ========================================================
    # FILTER APPLY (WITH LOADING)
    # ========================================================

    def apply_filters(self):
        self.show_loading("Applying filters...")
        self.root.update_idletasks()

        try:
            df = self.df.copy()
            self.filtered_columns.clear()

            for r in self.filter_rows:
                col = self.column_label_map.get(r.column_label)
                if not col:
                    continue

                self.filtered_columns.add(col)

                if r.filter_type == "date":
                    start = pd.to_datetime(r.widgets["from"].get_date())
                    end = pd.to_datetime(r.widgets["to"].get_date())
                    df = df[(df[col] >= start) & (df[col] <= end)]
                elif r.filter_type == "list":
                    val = r.widgets["combo"].get()
                    if val:
                        df = df[df[col].astype(str) == val]
                else:
                    val = r.widgets["entry"].get().strip()
                    if val:
                        df = df[df[col].astype(str).str.contains(val, case=False, na=False)]

            self.filtered_df = df
            self.current_page = 0
            self.apply_sort()
            self.refresh_page()
            self.update_column_headers()
        finally:
            self.hide_loading()

    # ========================================================
    # SORTING
    # ========================================================

    def sort_by_column(self, col):
        if self.sort_column == col:
            self.sort_ascending = not self.sort_ascending
        else:
            self.sort_column = col
            self.sort_ascending = True

        self.apply_sort()
        self.current_page = 0
        self.refresh_page()
        self.update_column_headers()

    def apply_sort(self):
        if self.sort_column:
            self.filtered_df = self.filtered_df.sort_values(
                by=self.sort_column,
                ascending=self.sort_ascending,
                kind="mergesort"
            )

    # ========================================================
    # PAGINATION
    # ========================================================

    def on_page_size_change(self, _):
        self.page_size = int(self.page_size_combo.get())
        self.current_page = 0
        self.refresh_page()

    def clamp_current_page(self):
        if self.filtered_df is None or self.filtered_df.empty:
            self.current_page = 0
            return
        total_pages = max(1, math.ceil(len(self.filtered_df) / self.page_size))
        self.current_page = max(0, min(self.current_page, total_pages - 1))

    def refresh_page(self):
        self.clamp_current_page()
        self.tree.delete(*self.tree.get_children())

        start = self.current_page * self.page_size
        end = min(start + self.page_size, len(self.filtered_df))
        page_df = self.filtered_df.iloc[start:end]

        for _, row in page_df.iterrows():
            self.tree.insert(
                "",
                "end",
                values=["" if pd.isna(row[c]) else row[c] for c in self.column_order]
            )

        total = len(self.filtered_df)
        pages = max(1, math.ceil(total / self.page_size))

        self.filtered_count_label.config(text=f"Filtered Rows: {total}")
        self.total_rows_label.config(text=f"Total Rows: {len(self.df)}")
        self.page_info.config(text=f"Page {self.current_page + 1} / {pages}")

        self.prev_btn.config(state="normal" if self.current_page > 0 else "disabled")
        self.next_btn.config(state="normal" if self.current_page + 1 < pages else "disabled")

    def next_page(self):
        self.current_page += 1
        self.refresh_page()

    def prev_page(self):
        self.current_page -= 1
        self.refresh_page()

    # ========================================================
    # EXCEL
    # ========================================================

    def select_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if not path:
            return

        self.reset_app_state_for_new_file()
        self.excel_file = path
        self.file_label.config(text=path.split("/")[-1])

        self.show_loading("Loading Excel...")
        threading.Thread(target=self._load_excel, daemon=True).start()

    def _load_excel(self):
        xls = pd.ExcelFile(self.excel_file)
        sheets = xls.sheet_names
        self.root.after(0, self.hide_loading)
        self.root.after(0, lambda: self.sheet_combo.config(values=sheets, state="readonly"))
        self.root.after(0, lambda: self.sheet_combo.set(sheets[0]))
        self.root.after(0, lambda: self.load_sheet(sheets[0]))

    def on_sheet_change(self, _):
        self.load_sheet(self.sheet_combo.get())

    def load_sheet(self, sheet):
        self.show_loading("Loading sheet...")
        self.root.update_idletasks()

        try:
            self.df = pd.read_excel(self.excel_file, sheet_name=sheet)
            self.filtered_df = self.df.copy()
            self.current_page = 0
            self.sort_column = None
            self.sort_ascending = True

            self.analyze_columns()
            self.column_order = list(self.df.columns)

            self.clear_filters()
            self.setup_table()
            self.refresh_page()
        finally:
            self.hide_loading()

    # ========================================================
    # COLUMNS
    # ========================================================

    def analyze_columns(self):
        self.date_columns = {c for c in self.df.columns if pd.api.types.is_datetime64_any_dtype(self.df[c])}
        self.unique_values = {
            c: sorted(map(str, self.df[c].dropna().unique()))
            for c in self.df.columns if self.df[c].nunique() <= 10
        }
        self.column_label_map = {
            (f"{c} (Date)" if c in self.date_columns else f"{c} (List)" if c in self.unique_values else c): c
            for c in self.df.columns
        }

    def setup_table(self):
        self.tree["columns"] = self.column_order
        self.tree.delete(*self.tree.get_children())
        for c in self.column_order:
            self.tree.heading(c, text=c, command=lambda col=c: self.sort_by_column(col))
            self.tree.column(c, width=120)
        self.update_column_headers()

    def update_column_headers(self):
        tree_cols = set(self.tree["columns"])
        for c in self.column_order:
            if c not in tree_cols:
                continue
            text = c
            if c == self.sort_column:
                text += SORT_UP if self.sort_ascending else SORT_DOWN
            if c in self.filtered_columns:
                text += FILTER_MARK
            self.tree.heading(c, text=text)

    # ========================================================
    # COLUMN MANAGER
    # ========================================================

    def open_column_manager(self):
        win = tk.Toplevel(self.root)
        win.title("Column Manager")
        win.transient(self.root)
        win.grab_set()
        win.resizable(False, False)

        lb = tk.Listbox(win, width=40, height=15)
        lb.pack(side="left", padx=10, pady=10)

        for c in self.column_order:
            lb.insert("end", c)

        def move(delta):
            sel = lb.curselection()
            if not sel:
                return
            i = sel[0]
            ni = i + delta
            if 0 <= ni < lb.size():
                v = lb.get(i)
                lb.delete(i)
                lb.insert(ni, v)
                lb.select_set(ni)

        def move_top():
            sel = lb.curselection()
            if not sel:
                return
            v = lb.get(sel[0])
            lb.delete(sel[0])
            lb.insert(0, v)
            lb.select_set(0)

        def move_bottom():
            sel = lb.curselection()
            if not sel:
                return
            v = lb.get(sel[0])
            lb.delete(sel[0])
            lb.insert("end", v)
            lb.select_set(lb.size() - 1)

        btns = ttk.Frame(win)
        btns.pack(side="right", padx=10, pady=10)

        ttk.Button(btns, text="Up", command=lambda: move(-1)).pack(fill="x")
        ttk.Button(btns, text="Down", command=lambda: move(1)).pack(fill="x")
        ttk.Button(btns, text="Top", command=move_top).pack(fill="x", pady=(10, 0))
        ttk.Button(btns, text="Bottom", command=move_bottom).pack(fill="x")
        ttk.Button(btns, text="Apply", command=lambda: self.apply_column_order(lb, win)).pack(fill="x", pady=10)

    def apply_column_order(self, lb, win):
        self.column_order = list(lb.get(0, "end"))
        self.setup_table()
        self.refresh_page()
        win.destroy()

    # ========================================================
    # LOADING POPUP
    # ========================================================

    def show_loading(self, msg):
        if self.loading_win:
            return
        self.loading_win = tk.Toplevel(self.root)
        self.loading_win.transient(self.root)
        self.loading_win.grab_set()
        ttk.Label(self.loading_win, text=msg, padding=20).pack()

        self.root.update_idletasks()
        self.loading_win.update_idletasks()

        x = self.root.winfo_x() + (self.root.winfo_width() - self.loading_win.winfo_width()) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - self.loading_win.winfo_height()) // 2
        self.loading_win.geometry(f"+{x}+{y}")

    def hide_loading(self):
        if self.loading_win:
            self.loading_win.destroy()
            self.loading_win = None


# ============================================================
# MAIN
# ============================================================

if __name__ == "__main__":
    root = tk.Tk()
    ExcelFilterApp(root)
    root.mainloop()
