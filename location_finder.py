import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter import font as tkfont
from pathlib import Path
import pandas as pd
import re
import sys, os, json

# -------- Settings --------
WINDOW_GEOM = "210x210"       # compact single-item window
ICON_FILE   = "location.ico"    # optional; place next to the script/exe
LOW_STOCK_THRESHOLD = 5

# Colors for location fields
COLOR_SHOWROOM_HAS = "#cfe3ff"  # light blue when showroom > 0
COLOR_HOME_HAS     = "#d8ffd8"  # light green when home > 0
COLOR_EMPTY        = "#f2f2f2"  # light gray when zero

# Column name candidates (auto-map)
CANDIDATES = {
    "model": ["model", "partno", "partnumber", "itemcode"],
    "material_description": ["materialdescription", "description", "desc", "itemdesc", "materialdesc"],
    "shrm": ["shrm", "showroom"],
    "home": ["home", "godown", "warehouse"],
    "stock": ["stock", "qty", "quantity", "onhand"],
}

# -------- Config persistence --------
def _config_dir() -> Path:
    appdata = os.getenv("APPDATA")
    if appdata:
        p = Path(appdata) / "MakitaLocator"
    else:
        p = Path.home() / ".makita_locator"
    p.mkdir(parents=True, exist_ok=True)
    return p

CONFIG_PATH = _config_dir() / "config.json"

def load_config() -> dict:
    try:
        if CONFIG_PATH.exists():
            return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception:
        pass
    return {}

def save_config(cfg: dict) -> None:
    try:
        CONFIG_PATH.write_text(json.dumps(cfg, indent=2), encoding="utf-8")
    except Exception:
        pass

# -------- Helpers --------
def resource_path(name: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.abspath("."))
    return str(Path(base) / name)

def _norm(s: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).strip().lower())

def build_column_map(df_columns):
    norm_to_actual = {_norm(c): c for c in df_columns}
    colmap = {}
    for key, options in CANDIDATES.items():
        for opt in options:
            if opt in norm_to_actual:
                colmap[key] = norm_to_actual[opt]
                break
    if "model" not in colmap and "material_description" not in colmap:
        raise ValueError("Sheet must have a Model or Description column.")
    return colmap

def to_int(val):
    try:
        if pd.isna(val):
            return 0
        return int(float(str(val).strip()))
    except Exception:
        return 0

# -------- App --------
class SingleItemFinder(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Makita – Location Viewer")
        self.geometry(WINDOW_GEOM)
        try:
            self.iconbitmap(resource_path(ICON_FILE))
        except Exception:
            pass

        self.df = None
        self.colmap = {}

        # state
        self.file_path  = tk.StringVar(value="")
        self.query_var  = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Load a sheet to start…")

        # result vars
        self.model_var = tk.StringVar(value="")
        self.desc_var  = tk.StringVar(value="")
        self.shrm_var  = tk.StringVar(value="")
        self.home_var  = tk.StringVar(value="")
        self.stock_var = tk.StringVar(value="")

        # config
        self.cfg = load_config()
        last_file = self.cfg.get("last_file", "")
        if last_file:
            self.file_path.set(last_file)

        self._setup_fonts()
        self._build_topbar()
        self._build_result_boxes()
        self._build_statusbar()
        self._build_filebar()
        self._wire_events()

        # Try auto-load last file on start
        self.after(50, self._autoload_last_file)

        # Save config on close
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ----- UI -----
    def _setup_fonts(self):
        try:
            tkfont.nametofont("TkDefaultFont").configure(size=12)
        except Exception:
            pass
        self.big_label = tkfont.Font(size=12, weight="bold")
        self.big_value = tkfont.Font(size=13)

    def _build_topbar(self):
        fr = tk.Frame(self)
        fr.pack(fill="x", padx=10, pady=8)
        ttk.Label(fr, text="Search:").pack(side="left")
        self.entry = ttk.Entry(fr, textvariable=self.query_var, width=30)
        self.entry.pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(fr, text="Clear", width=8, command=self._clear_fields).pack(side="right")

    def _build_result_boxes(self):
        frm = tk.Frame(self)
        frm.pack(fill="x", padx=10, pady=(0,8))

        def row(r, name, var, span=1):
            tk.Label(frm, text=name, font=self.big_label, anchor="w").grid(row=r, column=0, sticky="w", pady=2)
            e = tk.Entry(frm, textvariable=var, font=self.big_value, state="readonly", readonlybackground="white")
            e.grid(row=r, column=1, columnspan=span, sticky="ew", padx=(8,0), pady=2)
            return e

        frm.grid_columnconfigure(1, weight=1)

        self.e_model = row(0, "Model", self.model_var)
        self.e_desc  = row(1, "Des.",  self.desc_var)
        self.e_shrm  = row(2, "Show",  self.shrm_var)
        self.e_home  = row(3, "Home",  self.home_var)
        self.e_stock = row(4, "Stock", self.stock_var)

        # colored stock bar
        self.stock_bar = tk.Frame(self, height=6, bg="#dddddd")
        self.stock_bar.pack(fill="x", padx=10, pady=(0,2))

    def _build_statusbar(self):
        fr = tk.Frame(self, bg="#eef5ff")
        fr.pack(fill="x", padx=10, pady=(0,6))
        tk.Label(fr, textvariable=self.status_var, bg="#eef5ff").pack(side="left")

    def _build_filebar(self):
        fr = tk.Frame(self)
        fr.pack(side="bottom", fill="x", padx=10, pady=6)
        ttk.Label(fr, text="Sheet:").pack(side="left")
        ttk.Entry(fr, textvariable=self.file_path, width=34).pack(side="left", padx=5)
        ttk.Button(fr, text="Browse", width=8, command=self._pick_file).pack(side="left", padx=(0,6))
        ttk.Button(fr, text="Reload", width=8, command=self._load_file).pack(side="left")

    def _wire_events(self):
        self.entry.bind("<Return>", lambda e: self._search_and_show())

    # ----- Config & lifecycle -----
    def _on_close(self):
        self.cfg["last_file"] = self.file_path.get().strip()
        save_config(self.cfg)
        self.destroy()

    def _autoload_last_file(self):
        p = Path(self.file_path.get().strip())
        if p.exists() and p.suffix.lower() in (".xlsx", ".xls", ".csv"):
            if self.df is None:
                self._load_file()

    # ----- File I/O -----
    def _pick_file(self):
        p = filedialog.askopenfilename(filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv")])
        if p:
            self.file_path.set(p)
            self._load_file()

    def _load_file(self):
        try:
            path = Path(self.file_path.get())
            if not path.exists():
                raise FileNotFoundError("Select a valid spreadsheet file.")
            if path.suffix.lower() in (".xlsx", ".xls"):
                self.df = pd.read_excel(path)   # needs openpyxl/xlrd depending on file type
            else:
                self.df = pd.read_csv(path)
            self.colmap = build_column_map(self.df.columns)
            self._clear_fields()
            self.status_var.set(f"Loaded {path.name} | Rows: {len(self.df)}")

            # Save to config immediately after a successful load
            self.cfg["last_file"] = str(path)
            save_config(self.cfg)

        except Exception as e:
            messagebox.showerror("Load Error", str(e))
            self.status_var.set("Failed to load sheet.")

    # ----- Search & show -----
    def _search_and_show(self):
        if self.df is None:
            return
        q = self.query_var.get().strip()
        self.query_var.set("")
        if not q:
            return

        masks = []
        if "model" in self.colmap:
            m = self.df[self.colmap["model"]].astype(str).str.match(
                fr"^{re.escape(q)}", case=False, na=False
            )
            masks.append(m)
        if "material_description" in self.colmap:
            d = self.df[self.colmap["material_description"]].astype(str).str.contains(
                re.escape(q), case=False, na=False
            )
            masks.append(d)
        if not masks:
            self.status_var.set("No searchable columns in sheet.")
            return

        mask = masks[0].astype(bool)
        for m in masks[1:]:
            mask = mask | m.astype(bool)
        hits = self.df[mask]

        if hits.empty:
            self.status_var.set(f"Part not found: {q}")
            return

        if len(hits) == 1:
            self._fill_from_row(hits.iloc[0])
            self.status_var.set(f"Found: {self._safe_get(hits.iloc[0], 'model')}")
        else:
            self._choose_from_candidates(hits, q)

    def _safe_get(self, row, key, default=""):
        return row.get(self.colmap[key], default) if key in self.colmap else default

    def _fill_from_row(self, row):
        model = str(self._safe_get(row, "model", ""))
        desc  = str(self._safe_get(row, "material_description", ""))

        shrm_raw = self._safe_get(row, "shrm", "")
        home_raw = self._safe_get(row, "home", "")
        shrm = to_int(shrm_raw)
        home = to_int(home_raw)

        self._set_loc_colors(shrm, home)

        if "stock" in self.colmap:
            stock = to_int(self._safe_get(row, "stock", ""))
        else:
            stock = shrm + home

        self.model_var.set(model)
        self.desc_var.set(desc)
        self.shrm_var.set(str(shrm_raw))
        self.home_var.set(str(home_raw))
        self.stock_var.set(str(stock))

        # stock bar color
        if stock <= 0:
            color = "#ffb3b3"
        elif stock < LOW_STOCK_THRESHOLD:
            color = "#ffd9b3"
        else:
            if shrm > 0 and home > 0: color = "#cfe8cf"
            elif shrm > 0:            color = COLOR_SHOWROOM_HAS
            elif home > 0:            color = COLOR_HOME_HAS
            else:                     color = "#dddddd"
        self.stock_bar.configure(bg=color)

    def _choose_from_candidates(self, hits: pd.DataFrame, qtext: str):
        win = tk.Toplevel(self)
        win.title(f"Select match for '{qtext}'")
        win.transient(self); win.grab_set()
        win.geometry("850x360+120+120")
        try: win.iconbitmap(resource_path(ICON_FILE))
        except Exception: pass

        cols = ["model", "material_description", "shrm", "home", "stock"]
        heads = ["Model", "Description", "Shrm", "Home", "Stock"]
        widths = [160, 430, 80, 80, 70]

        tree = ttk.Treeview(win, columns=cols, show="headings")
        tree.pack(fill="both", expand=True, padx=8, pady=8)
        for c, h, w in zip(cols, heads, widths):
            tree.heading(c, text=h); tree.column(c, width=w, anchor="w")

        for _, row in hits.iterrows():
            model = str(self._safe_get(row, "model", ""))
            desc  = str(self._safe_get(row, "material_description", ""))
            shrm  = self._safe_get(row, "shrm", "")
            home  = self._safe_get(row, "home", "")
            if "stock" in self.colmap:
                stock = to_int(self._safe_get(row, "stock", ""))
            else:
                stock = to_int(shrm) + to_int(home)
            tree.insert("", "end", values=[model, desc, str(shrm), str(home), stock])

        kids = tree.get_children()
        if kids:
            tree.selection_set(kids[0]); tree.focus(kids[0])

        btn_fr = tk.Frame(win); btn_fr.pack(pady=8)
        big = ("Segoe UI", 12, "bold")

        def add_selected():
            sel = tree.selection()
            if not sel:
                messagebox.showwarning("Select", "Please choose one item.")
                return
            idx = tree.index(sel[0])
            self._fill_from_row(hits.iloc[idx])
            win.destroy()

        tk.Button(btn_fr, text="➕  Add Selected", font=big,
                  width=16, height=1, bg="#d9f2d9",
                  command=add_selected).pack(side="left", padx=10)
        tk.Button(btn_fr, text="❌  Cancel", font=big,
                  width=12, height=1, bg="#f2d9d9",
                  command=win.destroy).pack(side="left", padx=10)

        win.bind("<Return>", lambda e: add_selected())
        win.bind("<Escape>", lambda e: win.destroy())
        tree.bind("<Double-1>", lambda e: add_selected())
        self._center_child(win)
        win.wait_window()

    def _center_child(self, win):
        win.update_idletasks()
        px, py = self.winfo_rootx(), self.winfo_rooty()
        pw, ph = self.winfo_width(), self.winfo_height()
        ww, wh = win.winfo_width(), win.winfo_height()
        x = px + (pw - ww)//2; y = py + (ph - wh)//2
        win.geometry(f"+{max(0,x)}+{max(0,y)}")

    def _clear_fields(self):
        self.model_var.set(""); self.desc_var.set("")
        self.shrm_var.set("");  self.home_var.set("")
        self.stock_var.set("")
        self.stock_bar.configure(bg="#dddddd")
        self._set_loc_colors(0, 0)
        self.status_var.set("Cleared.")

    def _set_loc_colors(self, shrm: int, home: int):
        def paint(entry, color: str):
            entry.configure(state="normal")
            entry.configure(readonlybackground=color, bg=color)
            entry.configure(state="readonly")
        paint(self.e_shrm, COLOR_SHOWROOM_HAS if shrm > 0 else COLOR_EMPTY)
        paint(self.e_home, COLOR_HOME_HAS if home > 0 else COLOR_EMPTY)

# ---- run ----
if __name__ == "__main__":
    SingleItemFinder().mainloop()
