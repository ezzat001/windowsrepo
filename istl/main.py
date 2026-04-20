#!/usr/bin/env python3
"""
ISTL Lead Manager
=================
Phase 1 : Download call recordings from a CSV/Excel sheet → organized folder + output CSV
Phase 2 : Auto-upload leads to easy.coocalls.com/form-cash-offer-for-investors/

Requirements:
    pip install pandas openpyxl requests beautifulsoup4
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import requests
from bs4 import BeautifulSoup
import os, re, threading, time, mimetypes
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse, urljoin

# ─────────────────────────────────────────────────────────────────────────────
# Constants
# ─────────────────────────────────────────────────────────────────────────────
# Directory where this script lives — all output goes here
SCRIPT_DIR = Path(__file__).resolve().parent
LOGS_DIR   = SCRIPT_DIR / "logs"
LOGS_DIR.mkdir(exist_ok=True)

FORM_URL = "https://easy.coocalls.com/form-cash-offer-for-investors/"
URL_RE   = re.compile(r'https?://[^\s<>"]+')
ADDR_RE  = re.compile(r'^(.*),\s*([^,]+),\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)$')

# Keywords used to auto-detect column names (lowercase match)
COL_HINTS = {
    "seller_name": ["seller", "name"],
    "phone":       ["phone", "contact", "number", "contacted"],
    "address":     ["address", "property"],
    "recording":   ["recording", "call", "audio", "link", "wav"],
    "campaign":    ["campaign"],
    "whatsapp":    ["whatsapp"],
    "crm":         ["crm"],
}

COL_LABELS = {
    "seller_name": "Seller Name",
    "phone":       "Phone Number",
    "address":     "Property Address",
    "recording":   "Call Recording Link ★",
    "campaign":    "Campaign",
    "whatsapp":    "WhatsApp Status",
    "crm":         "CRM Status",
}

DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}


# ─────────────────────────────────────────────────────────────────────────────
# Utility helpers
# ─────────────────────────────────────────────────────────────────────────────
def detect_columns(df_columns):
    """Return {logical_key: actual_col_name} via keyword matching."""
    mapping = {k: None for k in COL_HINTS}
    cols_lower = {c.lower(): c for c in df_columns}
    for logical, hints in COL_HINTS.items():
        for col_l, col_orig in cols_lower.items():
            if any(h in col_l for h in hints):
                mapping[logical] = col_orig
                break
    return mapping


def parse_address(addr_str):
    """
    Parse 'Street, City, ST ZIP'
    Returns (street, city, state, zip). Falls back gracefully.
    """
    if not isinstance(addr_str, str):
        return "", "", "", ""
    m = ADDR_RE.match(addr_str.strip())
    if m:
        return m.group(1).strip(), m.group(2).strip(), m.group(3).strip(), m.group(4).strip()
    return addr_str.strip(), "", "", ""


def split_name(full_name):
    """
    'Francis Kern'        → ('Francis', 'Kern')
    'Carolyn Stephens (Tod)' → ('Carolyn', 'Stephens')
    """
    if not isinstance(full_name, str):
        return "", ""
    clean = re.sub(r'\s*\(.*?\)', '', full_name).strip()
    parts = clean.split(None, 1)
    if not parts:
        return "", ""
    first = parts[0]
    last  = parts[1].strip() if len(parts) > 1 else ""
    return (first, last if last else ".")


def extract_urls(text):
    """Extract all HTTP(S) URLs from a cell value."""
    if not isinstance(text, str):
        return []
    return URL_RE.findall(text)


def normalize_phone(raw):
    """Return 10-digit US number only — no +, no country code."""
    if not isinstance(raw, str):
        return ""
    digits = re.sub(r"[^\d]", "", raw)
    if len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]
    return digits  # e.g. 8139244103


# ─────────────────────────────────────────────────────────────────────────────
# Main App
# ─────────────────────────────────────────────────────────────────────────────
class ISTLApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("ISTL Lead Manager  |  Audio Downloader & Form Uploader")
        self.root.geometry("980x720")
        self.root.minsize(820, 620)

        # ── Shared state ──────────────────────────────────────────────────────
        self.df: pd.DataFrame | None = None
        self.src_path  = tk.StringVar()
        self.dl_folder = tk.StringVar()
        self.output_csv_path = tk.StringVar()
        self.dialer_ss = tk.StringVar()
        self.form_url  = tk.StringVar(value=FORM_URL)
        self.test_mode  = tk.BooleanVar(value=True)
        self.headed_mode = tk.BooleanVar(value=True)  # show browser window
        self.col_vars  = {k: tk.StringVar() for k in COL_HINTS}

        self._setup_styles()
        self._build_ui()

    # ── Styles ────────────────────────────────────────────────────────────────
    def _setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TNotebook",      background="#e8eaf0")
        style.configure("TNotebook.Tab",  font=("Segoe UI", 10, "bold"), padding=(12, 6))
        style.configure("TFrame",         background="#f0f2f7")
        style.configure("TLabelframe",    background="#f0f2f7")
        style.configure("TLabelframe.Label", font=("Segoe UI", 9, "bold"), background="#f0f2f7")
        style.configure("TLabel",         background="#f0f2f7", font=("Segoe UI", 9))
        style.configure("TButton",        font=("Segoe UI", 9))
        style.configure("TCheckbutton",   background="#f0f2f7", font=("Segoe UI", 9))
        style.configure("Accent.TButton", font=("Segoe UI", 9, "bold"))

    # ── UI skeleton ───────────────────────────────────────────────────────────
    def _build_ui(self):
        # Title bar
        hdr = tk.Frame(self.root, bg="#1a3a6b", pady=6)
        hdr.pack(fill="x")
        tk.Label(hdr, text="ISTL Lead Manager",
                 font=("Segoe UI", 14, "bold"),
                 bg="#1a3a6b", fg="white").pack(side="left", padx=14)
        tk.Label(hdr, text="Audio Downloader + Form Uploader",
                 font=("Segoe UI", 9),
                 bg="#1a3a6b", fg="#8ab4e8").pack(side="left")

        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill="both", expand=True, padx=8, pady=8)

        self.f1 = ttk.Frame(self.nb)
        self.f2 = ttk.Frame(self.nb)
        self.f3 = ttk.Frame(self.nb)

        self.nb.add(self.f1, text="  1 · Load & Map  ")
        self.nb.add(self.f2, text="  2 · Download Audios  ")
        self.nb.add(self.f3, text="  3 · Upload to Form  ")

        self._build_tab1()
        self._build_tab2()
        self._build_tab3()

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 1 — Load & Map
    # ─────────────────────────────────────────────────────────────────────────
    def _build_tab1(self):
        f = self.f1

        # File row
        grp1 = ttk.LabelFrame(f, text=" Source File (CSV or Excel) ", padding=10)
        grp1.pack(fill="x", padx=12, pady=(14, 6))

        ttk.Label(grp1, text="File:").grid(row=0, column=0, sticky="w")
        ttk.Entry(grp1, textvariable=self.src_path, width=62).grid(row=0, column=1, padx=6)
        ttk.Button(grp1, text="Browse…", command=self._browse_src).grid(row=0, column=2)
        ttk.Button(grp1, text="Load ▶",  command=self._load_file).grid(row=0, column=3, padx=(6, 0))

        # Column mapping
        grp2 = ttk.LabelFrame(f, text=" Column Mapping  (auto-detected — adjust if wrong) ", padding=10)
        grp2.pack(fill="x", padx=12, pady=6)

        self.col_dropdowns: dict[str, ttk.Combobox] = {}
        items = list(COL_LABELS.items())
        for i, (key, label) in enumerate(items):
            r, c = divmod(i, 2)
            star = "★ " if key == "recording" else ""
            ttk.Label(grp2, text=star + label + ":").grid(
                row=r, column=c * 3, sticky="w", padx=(0, 4), pady=3)
            cb = ttk.Combobox(grp2, textvariable=self.col_vars[key],
                              width=32, state="readonly")
            cb.grid(row=r, column=c * 3 + 1, padx=(0, 20), pady=3)
            self.col_dropdowns[key] = cb

        # Preview
        grp3 = ttk.LabelFrame(f, text=" Preview — first 5 rows ", padding=6)
        grp3.pack(fill="both", expand=True, padx=12, pady=6)

        self.preview_tree = ttk.Treeview(grp3, show="headings", height=5)
        vsb = ttk.Scrollbar(grp3, orient="vertical",   command=self.preview_tree.yview)
        hsb = ttk.Scrollbar(grp3, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        hsb.pack(side="bottom", fill="x")
        vsb.pack(side="right",  fill="y")
        self.preview_tree.pack(fill="both", expand=True)

        ttk.Button(f, text="✅  Confirm Mapping  →  Go to Download",
                   command=self._confirm_mapping).pack(pady=10)

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 2 — Download Audios
    # ─────────────────────────────────────────────────────────────────────────
    def _build_tab2(self):
        f = self.f2

        grp1 = ttk.LabelFrame(f, text=" Download Settings ", padding=10)
        grp1.pack(fill="x", padx=12, pady=(14, 6))

        ttk.Label(grp1, text="Save folder:").grid(row=0, column=0, sticky="w")
        ttk.Entry(grp1, textvariable=self.dl_folder, width=62).grid(row=0, column=1, padx=6)
        ttk.Button(grp1, text="Browse…", command=self._browse_dl_folder).grid(row=0, column=2)

        # Progress bar + status
        self.dl_progress = ttk.Progressbar(f, mode="determinate", length=600)
        self.dl_progress.pack(padx=12, pady=(10, 2), fill="x")

        self.dl_status_var = tk.StringVar(value="Ready — load a file first.")
        ttk.Label(f, textvariable=self.dl_status_var, font=("Segoe UI", 8)).pack(
            padx=12, anchor="w")

        # Log
        grp2 = ttk.LabelFrame(f, text=" Download Log ", padding=6)
        grp2.pack(fill="both", expand=True, padx=12, pady=6)

        self.dl_log = scrolledtext.ScrolledText(
            grp2, height=12, font=("Consolas", 8), wrap="word",
            state="disabled", bg="#12121f", fg="#a6e3a1",
            insertbackground="white")
        self.dl_log.pack(fill="both", expand=True)

        btn_row = ttk.Frame(f)
        btn_row.pack(pady=8)
        ttk.Button(btn_row, text="⬇  Download All Audios",
                   command=self._start_download).pack(side="left", padx=6)
        ttk.Button(btn_row, text="📂  Open Output CSV",
                   command=self._open_output_csv).pack(side="left", padx=6)
        ttk.Button(btn_row, text="→  Go to Upload Tab",
                   command=lambda: self.nb.select(2)).pack(side="left", padx=6)

    # ─────────────────────────────────────────────────────────────────────────
    # TAB 3 — Upload to Form
    # ─────────────────────────────────────────────────────────────────────────
    def _build_tab3(self):
        f = self.f3

        grp1 = ttk.LabelFrame(f, text=" Upload Settings ", padding=10)
        grp1.pack(fill="x", padx=12, pady=(14, 6))

        # Row 0 — output CSV
        ttk.Label(grp1, text="Output CSV:").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(grp1, textvariable=self.output_csv_path, width=58).grid(
            row=0, column=1, padx=6)
        ttk.Button(grp1, text="Browse…",
                   command=self._browse_output_csv).grid(row=0, column=2)

        # Row 1 — dialer screenshot
        ttk.Label(grp1, text="Dialer Screenshot:").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(grp1, textvariable=self.dialer_ss, width=58).grid(row=1, column=1, padx=6)
        ttk.Button(grp1, text="Browse…",
                   command=self._browse_dialer_ss).grid(row=1, column=2)

        # Row 2 — form URL
        ttk.Label(grp1, text="Form URL:").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(grp1, textvariable=self.form_url, width=58).grid(row=2, column=1, padx=6)

        # Row 3 — test mode
        ttk.Checkbutton(
            grp1, text="🧪  TEST MODE — upload 1 contact only (recommended for first run)",
            variable=self.test_mode
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=2)

        # Row 4 — headed mode
        ttk.Checkbutton(
            grp1, text="👁  Show browser window (uncheck for headless / batch mode)",
            variable=self.headed_mode
        ).grid(row=4, column=0, columnspan=3, sticky="w", pady=2)

        # Upload log
        grp2 = ttk.LabelFrame(f, text=" Upload Log ", padding=6)
        grp2.pack(fill="both", expand=True, padx=12, pady=6)

        self.up_log = scrolledtext.ScrolledText(
            grp2, height=14, font=("Consolas", 8), wrap="word",
            state="disabled", bg="#12121f", fg="#89dceb",
            insertbackground="white")
        self.up_log.pack(fill="both", expand=True)

        btn_row = ttk.Frame(f)
        btn_row.pack(pady=8)
        ttk.Button(btn_row, text="🔍  Inspect Form Fields",
                   command=self._inspect_form).pack(side="left", padx=6)
        ttk.Button(btn_row, text="🚀  Start Upload",
                   command=self._start_upload).pack(side="left", padx=6)

    # ─────────────────────────────────────────────────────────────────────────
    # Tab-1 actions
    # ─────────────────────────────────────────────────────────────────────────
    def _browse_src(self):
        p = filedialog.askopenfilename(
            title="Select lead spreadsheet",
            filetypes=[("Spreadsheets", "*.csv *.xlsx *.xls"), ("All files", "*.*")])
        if p:
            self.src_path.set(p)
            self._load_file()

    def _load_file(self):
        path = self.src_path.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showerror("Error", "File not found.")
            return
        try:
            if path.lower().endswith(".csv"):
                self.df = pd.read_csv(path, dtype=str).fillna("")
            else:
                self.df = pd.read_excel(path, dtype=str).fillna("")
            self._refresh_column_dropdowns()
            self._refresh_preview()
            messagebox.showinfo(
                "Loaded",
                f"Loaded {len(self.df):,} rows × {len(self.df.columns)} columns.")
        except Exception as e:
            messagebox.showerror("Load Error", str(e))

    def _refresh_column_dropdowns(self):
        cols = list(self.df.columns)
        auto = detect_columns(cols)
        choices = ["(skip)"] + cols
        for key, cb in self.col_dropdowns.items():
            cb["values"] = choices
            self.col_vars[key].set(auto.get(key) or "(skip)")

    def _refresh_preview(self):
        tree = self.preview_tree
        tree.delete(*tree.get_children())
        cols = list(self.df.columns)
        tree["columns"] = cols
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=130, minwidth=60, stretch=True)
        for _, row in self.df.head(5).iterrows():
            tree.insert("", "end", values=list(row))

    def _confirm_mapping(self):
        if self.df is None:
            messagebox.showerror("Error", "Load a file first.")
            return
        rec = self.col_vars["recording"].get()
        if not rec or rec == "(skip)":
            messagebox.showerror("Error", "You must map the 'Call Recording Link' column.")
            return
        # Pre-fill download folder — one level above the source file
        if not self.dl_folder.get():
            suggested = str(SCRIPT_DIR / "ISTL_Audios")
            self.dl_folder.set(suggested)
        self._log(self.dl_log,
                  "✅ Column mapping confirmed.\n"
                  f"Recording column: {rec}\n"
                  f"Download folder: {self.dl_folder.get()}\n\n")
        self.nb.select(1)

    # ─────────────────────────────────────────────────────────────────────────
    # Tab-2 actions
    # ─────────────────────────────────────────────────────────────────────────
    def _browse_dl_folder(self):
        p = filedialog.askdirectory(title="Choose download folder")
        if p:
            self.dl_folder.set(p)

    def _open_output_csv(self):
        p = self.output_csv_path.get()
        if p and os.path.exists(p):
            os.startfile(p)
        else:
            messagebox.showinfo("Not found", "Output CSV not generated yet.")

    def _start_download(self):
        if self.df is None:
            messagebox.showerror("Error", "Load a file first (Tab 1).")
            return
        if not self.dl_folder.get():
            messagebox.showerror("Error", "Set a download folder.")
            return
        threading.Thread(target=self._download_worker, daemon=True).start()

    def _download_worker(self):
        df       = self.df.copy()
        folder   = self.dl_folder.get()
        rec_col  = self.col_vars["recording"].get()
        os.makedirs(folder, exist_ok=True)

        n = len(df)
        self.dl_progress["maximum"] = n
        self.dl_progress["value"]   = 0

        session = requests.Session()
        session.headers.update(DEFAULT_HEADERS)

        audio_counter = 1
        augmented_rows = []

        self._log(self.dl_log, f"Starting download for {n} rows…\n\n")

        for idx, row in df.iterrows():
            row_num = idx + 1
            row_dict = dict(row)
            raw_cell = row_dict.get(rec_col, "")
            urls = extract_urls(raw_cell)

            self._log(self.dl_log,
                      f"── Row {row_num}/{n} ──────────────────────────────\n")

            if not urls:
                self._log(self.dl_log,
                          f"  ⚠ No URL found in recording cell. Skipping audio.\n",
                          tag="warn")
                row_dict["audio_ids"]   = ""
                row_dict["audio_files"] = ""
                augmented_rows.append(row_dict)
                self._set_progress(row_num, f"Row {row_num}/{n} — no audio URL")
                continue

            audio_ids, audio_files = [], []

            for url in urls:
                aid = f"ISTL_{audio_counter:04d}"
                ext = os.path.splitext(urlparse(url).path)[1] or ".wav"
                filename = f"{aid}{ext}"
                filepath = os.path.join(folder, filename)

                self._log(self.dl_log,
                          f"  [{aid}] {url[:70]}{'…' if len(url)>70 else ''}\n")

                # S3 buckets (e.g. misc-media-ct / CallTools) often require a
                # Referer header. Try several known referrers before giving up.
                REFERER_ATTEMPTS = [
                    None,                                     # no override — use session default
                    "https://app.calltools.com/",
                    "https://app.readymode.com/",
                    "https://readymode.com/",
                    "https://app.calltools.com/calls/recordings",
                ]
                downloaded = False
                last_error = None
                for referer in REFERER_ATTEMPTS:
                    extra = {"Referer": referer} if referer else {}
                    try:
                        resp = session.get(url, headers=extra, timeout=90, stream=True)
                        resp.raise_for_status()
                        with open(filepath, "wb") as fh:
                            for chunk in resp.iter_content(chunk_size=131072):
                                fh.write(chunk)
                        size_kb = os.path.getsize(filepath) / 1024
                        ref_note = f" [Referer: {referer}]" if referer else ""
                        self._log(self.dl_log,
                                  f"  ✓ Saved {filename} ({size_kb:,.0f} KB){ref_note}\n",
                                  tag="ok")
                        audio_ids.append(aid)
                        audio_files.append(filepath)
                        audio_counter += 1
                        downloaded = True
                        break
                    except requests.HTTPError as exc:
                        last_error = exc
                        if exc.response is not None and exc.response.status_code == 403:
                            # Try next referer
                            continue
                        # Non-403 HTTP error — no point retrying
                        break
                    except Exception as exc:
                        last_error = exc
                        break

                if not downloaded:
                    status = getattr(getattr(last_error, 'response', None), 'status_code', '?')
                    self._log(self.dl_log,
                              f"  ✗ Failed ({status}): {last_error}\n"
                              + (f"     → All {len(REFERER_ATTEMPTS)} Referer attempts returned 403.\n"
                                 f"        The S3 URL may have expired or require CallTools login.\n"
                                 if status == 403 else ""),
                              tag="error")

            row_dict["audio_ids"]   = "|".join(audio_ids)
            row_dict["audio_files"] = "|".join(audio_files)
            augmented_rows.append(row_dict)
            self._set_progress(row_num, f"Row {row_num}/{n} — {len(audio_ids)} audio(s) saved")

        # ── Write output CSV — same level as ISTL_Audios folder ─────────────
        ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = str(SCRIPT_DIR / f"ISTL_Audios_{ts}.csv")
        out_df   = pd.DataFrame(augmented_rows)
        out_df.to_csv(out_path, index=False, encoding="utf-8-sig")

        self.output_csv_path.set(out_path)

        # Auto-locate dialer screenshot — search script dir and parent
        if not self.dialer_ss.get():
            for search_root in [
                SCRIPT_DIR,
                SCRIPT_DIR.parent,
            ]:
                guess = search_root / "dialerss_2131.png"
                if guess.exists():
                    self.dialer_ss.set(str(guess))
                    self._log(self.dl_log,
                              f"\n📸 Found dialer screenshot: {guess}\n", tag="ok")
                    break

        total_audios = audio_counter - 1
        self._log(self.dl_log,
                  f"\n✅ Complete! {total_audios} audio file(s) downloaded.\n"
                  f"📄 Output CSV: {out_path}\n", tag="ok")
        self._set_progress(n, f"Done — {total_audios} audio(s) | CSV: {out_path}")

    # ─────────────────────────────────────────────────────────────────────────
    # Tab-3 actions
    # ─────────────────────────────────────────────────────────────────────────
    def _browse_output_csv(self):
        p = filedialog.askopenfilename(
            title="Select output CSV", filetypes=[("CSV", "*.csv")])
        if p:
            self.output_csv_path.set(p)

    def _browse_dialer_ss(self):
        p = filedialog.askopenfilename(
            title="Select dialer screenshot",
            filetypes=[("Images", "*.png *.jpg *.jpeg *.webp"), ("All", "*.*")])
        if p:
            self.dialer_ss.set(p)

    def _inspect_form(self):
        """Fetch the form page and print all fields/action/hidden inputs to the log."""
        threading.Thread(target=self._inspect_worker, daemon=True).start()

    def _inspect_worker(self):
        url = self.form_url.get()
        self._log(self.up_log, f"🔍 Fetching {url}\n\n")
        try:
            session = requests.Session()
            session.headers.update(DEFAULT_HEADERS)
            resp = session.get(url, timeout=20)
            soup = BeautifulSoup(resp.text, "html.parser")
            form_id = None

            # ── WPForms field map (bracket-style: wpforms[fields][ID]) ────────
            self._log(self.up_log, "=== WPForms Fields (bracket-style) ===\n")
            wpf_fields = {}
            for div in soup.find_all("div", class_=re.compile(r"wpforms-field ")):
                field_id = None
                for cls in div.get("class", []):
                    m = re.search(r"wpforms-field-container-(\d+)", cls)
                    if not m:
                        m = re.search(r"wpforms-field-id-(\d+)", cls)
                    if m:
                        field_id = m.group(1); break

                label_el = div.find("label")
                label = label_el.get_text(strip=True) if label_el else "(no label)"

                for inp in div.find_all(["input", "select", "textarea"]):
                    itype = inp.get("type", inp.name)
                    iname = inp.get("name", "")
                    if not field_id:
                        m2 = re.search(r"wpforms\[fields\]\[(\d+)\]", iname)
                        if m2: field_id = m2.group(1)
                    if not iname:
                        continue
                    fid_key = field_id or iname
                    wpf_fields[fid_key] = {"label": label, "type": itype, "name": iname}
                    self._log(self.up_log,
                              f"  [{fid_key:>6}] {label:<28} type={itype:<10} name={iname}\n")

            # ── Underscore-style fields: wpforms_FORMID_FIELDID ───────────────
            self._log(self.up_log, "\n=== WPForms Fields (underscore-style — required!) ===\n")
            for inp in soup.find_all(["input", "select", "textarea"]):
                iname = inp.get("name", "")
                m = re.match(r"wpforms_(\d+)_(\d+)$", iname)
                if not m:
                    continue
                fid_form, fid_field = m.group(1), m.group(2)
                if not form_id:
                    form_id = fid_form
                itype = inp.get("type", inp.name)
                # Walk up to find nearest label
                label = "(no label)"
                parent = inp.parent
                for _ in range(5):
                    if not parent: break
                    lbl = parent.find("label")
                    if lbl:
                        label = lbl.get_text(strip=True); break
                    parent = parent.parent
                required = "required" in inp.get("class", []) or inp.get("required")
                req_str = " ★REQUIRED" if required else ""
                self._log(self.up_log,
                          f"  field={fid_field:<6} form={fid_form}  type={itype:<8}"
                          f"  label={label!r}  name={iname}{req_str}\n")
                # Store in wpf_fields using the field ID as key
                wpf_fields[f"_us_{fid_field}"] = {
                    "label": label, "type": itype, "name": iname, "underscore": True}

            # ── Hidden pre-filled fields ─────────────────────────────────────
            self._log(self.up_log, "\n=== Hidden / Pre-filled Fields ===\n")
            hidden = {}
            for i in soup.find_all("input", type="hidden"):
                n = i.get("name", "")
                v = i.get("value", "")[:60]
                if n:
                    hidden[n] = i.get("value", "")
                    self._log(self.up_log, f"  {n:<45} = {v!r}\n")

            # ── Store for upload use ─────────────────────────────────────────
            self._wpf_fields = wpf_fields
            self._wpf_hidden = hidden

            self._log(self.up_log,
                      "\n✅ Inspect complete. Now click 'Start Upload' —\n"
                      "   the uploader will auto-use these field names.\n")
        except Exception as exc:
            self._log(self.up_log, f"\n✗ Inspect failed: {exc}\n", tag="error")

    def _start_upload(self):
        out = self.output_csv_path.get().strip()
        ss  = self.dialer_ss.get().strip()
        if not out or not os.path.exists(out):
            messagebox.showerror("Error", "Select a valid output CSV (from Tab 2).")
            return
        if not ss or not os.path.exists(ss):
            messagebox.showerror("Error", "Select a valid dialer screenshot file.")
            return
        threading.Thread(target=self._upload_worker, daemon=True).start()

    def _upload_worker(self):
        """Upload leads using Playwright — handles JS file uploads correctly."""
        try:
            from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
        except ImportError:
            self._log(self.up_log,
                      "Playwright not installed.\n"
                      "Run these two commands then restart:\n"
                      "  pip install playwright\n"
                      "  playwright install chromium\n", tag="error")
            return

        out_csv  = self.output_csv_path.get()
        ss_path  = self.dialer_ss.get()
        form_url = self.form_url.get()
        test     = self.test_mode.get()
        headed   = self.headed_mode.get()

        df = pd.read_csv(out_csv, dtype=str).fillna("")
        if test:
            df = df.head(1)
            self._log(self.up_log, "TEST MODE: 1 row only.\n\n", tag="warn")

        _cv   = {k: self.col_vars[k].get() for k in self.col_vars}
        _auto = detect_columns(list(df.columns))
        def _col(key):
            v = _cv.get(key, "")
            return v if (v and v != "(skip)") else (_auto.get(key) or "")
        name_col  = _col("seller_name")
        phone_col = _col("phone")
        addr_col  = _col("address")
        self._log(self.up_log,
                  f"Columns: name={name_col!r}  phone={phone_col!r}  addr={addr_col!r}\n\n")

        FORM_ID = "2436"
        SEL = {
            "first":   'input[name="wpforms[fields][9]"]',
            "last":    'input[name="wpforms[fields][104]"]',
            "phone":   'input[name="wpforms[fields][3]"]',
            "address": 'input[name="wpforms[fields][41]"]',
            "city":    'input[name="wpforms[fields][39]"]',
            "state":   '[name="wpforms[fields][42]"]',
            "zip":     'input[name="wpforms[fields][98]"]',
            # Dropzone upload zones — click to open file chooser
            # .wpforms-uploader is the clickable drag-drop zone for each field
            "audio_zone": ".wpforms-uploader",   # nth(0) = audio field
            "ss_zone":    ".wpforms-uploader",   # nth(1) = screenshot field
        }
        AUDIO_NTH = 0
        SS_NTH    = 1

        US_STATES = {
            "AL":"Alabama","AK":"Alaska","AZ":"Arizona","AR":"Arkansas",
            "CA":"California","CO":"Colorado","CT":"Connecticut","DE":"Delaware",
            "FL":"Florida","GA":"Georgia","HI":"Hawaii","ID":"Idaho",
            "IL":"Illinois","IN":"Indiana","IA":"Iowa","KS":"Kansas",
            "KY":"Kentucky","LA":"Louisiana","ME":"Maine","MD":"Maryland",
            "MA":"Massachusetts","MI":"Michigan","MN":"Minnesota","MS":"Mississippi",
            "MO":"Missouri","MT":"Montana","NE":"Nebraska","NV":"Nevada",
            "NH":"New Hampshire","NJ":"New Jersey","NM":"New Mexico","NY":"New York",
            "NC":"North Carolina","ND":"North Dakota","OH":"Ohio","OK":"Oklahoma",
            "OR":"Oregon","PA":"Pennsylvania","RI":"Rhode Island","SC":"South Carolina",
            "SD":"South Dakota","TN":"Tennessee","TX":"Texas","UT":"Utah",
            "VT":"Vermont","VA":"Virginia","WA":"Washington","WV":"West Virginia",
            "WI":"Wisconsin","WY":"Wyoming","DC":"District of Columbia",
        }

        def _safe_fill(page, selector, value, label=""):
            try:
                el = page.locator(selector).first
                el.wait_for(state="attached", timeout=6000)
                tag = el.evaluate("e => e.tagName.toLowerCase()")
                if tag == "select":
                    # Try value (abbrev), then label (full name), then index
                    full = US_STATES.get(value.upper(), value)
                    tried = []
                    for attempt in [
                        {"value": value},
                        {"value": value.upper()},
                        {"label": full},
                        {"label": value},
                    ]:
                        try:
                            el.select_option(**attempt, timeout=3000)
                            self._log(self.up_log,
                                      f"  {label}: {value!r} (as {list(attempt.values())[0]!r})\n")
                            return
                        except Exception:
                            tried.append(attempt)
                    # Last resort: pick option whose text contains the abbreviation or full name
                    opts = el.evaluate(
                        "e => Array.from(e.options).map(o=>({v:o.value,t:o.text}))")
                    match = next((o for o in opts
                                  if value.upper() in o["v"].upper()
                                  or value.upper() in o["t"].upper()
                                  or full.lower() in o["t"].lower()), None)
                    if match:
                        el.select_option(value=match["v"])
                        self._log(self.up_log,
                                  f"  {label}: matched option {match!r}\n")
                    else:
                        self._log(self.up_log,
                                  f"  {label}: no option found for {value!r}. Options: "
                                  f"{[o['t'] for o in opts[:5]]}\n", tag="warn")
                else:
                    el.fill(value)
                    self._log(self.up_log, f"  {label}: {value!r}\n")
            except Exception as exc:
                self._log(self.up_log,
                          f"  Could not fill {label}: {exc}\n", tag="warn")

        def _upload_file(page, zone_selector, nth_idx, file_path, label):
            """Click the Dropzone upload zone, intercept the file chooser, set file."""
            if not file_path or not os.path.exists(file_path):
                self._log(self.up_log,
                          f"  File not found: {file_path}\n", tag="error")
                return False
            try:
                zone = page.locator(zone_selector).nth(nth_idx)
                zone.wait_for(state="visible", timeout=8000)
                # Count existing .dz-success before upload so we can detect new one
                before = page.locator(".dz-success").count()
                with page.expect_file_chooser(timeout=8000) as fc_info:
                    zone.click()
                fc = fc_info.value
                fc.set_files(file_path)
                self._log(self.up_log,
                          f"  {label} queued: {os.path.basename(file_path)}\n")
                # Wait until a NEW .dz-success appears
                try:
                    page.wait_for_function(
                        f"document.querySelectorAll('.dz-success').length > {before}",
                        timeout=90000)
                    self._log(self.up_log, f"  {label} uploaded!\n", tag="ok")
                except PWTimeout:
                    self._log(self.up_log,
                              f"  {label} timed out — check browser window.\n",
                              tag="warn")
                return True
            except Exception as exc:
                self._log(self.up_log, f"  {label} error: {exc}\n", tag="error")
                return False

        with sync_playwright() as pw:
            browser = pw.chromium.launch(
                headless=not headed,
                slow_mo=80,
                args=["--disable-blink-features=AutomationControlled"],
            )
            ctx = browser.new_context(
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/120.0.0.0 Safari/537.36"
                ),
                viewport={"width": 1280, "height": 900},
            )

            for idx, row in df.iterrows():
                row_num = idx + 1
                self._log(self.up_log,
                          f"\n── Row {row_num} ─────────────────────\n")

                first, last             = split_name(row.get(name_col, ""))
                phone                   = normalize_phone(row.get(phone_col, ""))
                street, city, state, zp = parse_address(row.get(addr_col, ""))
                audio_files_raw = row.get("audio_files", "")
                audio_path = audio_files_raw.split("|")[0] if audio_files_raw else ""
                audio_id   = (row.get("audio_ids","").split("|")[0]
                              if row.get("audio_ids") else "")
                no_audio_msg = "none"
                audio_label = os.path.basename(audio_path) if audio_path else no_audio_msg

                self._log(self.up_log,
                          f"  {first} {last} | {phone}\n"
                          f"  {street}, {city}, {state} {zp}\n"
                          f"  Audio: {audio_label} [{audio_id}]\n")

                page = ctx.new_page()
                try:
                    self._log(self.up_log, "  Loading form...\n")
                    page.goto(form_url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(2000)

                    # Fill text fields
                    _safe_fill(page, SEL["first"],   first,   "First name")
                    _safe_fill(page, SEL["last"],    last,    "Last name")
                    _safe_fill(page, SEL["phone"],   phone,   "Phone")
                    _safe_fill(page, SEL["address"], street,  "Address")
                    _safe_fill(page, SEL["city"],    city,    "City")
                    _safe_fill(page, SEL["state"],   state,   "State")
                    _safe_fill(page, SEL["zip"],     zp,      "ZIP")

                    # Upload files
                    if audio_path:
                        _upload_file(page, SEL["audio_zone"], AUDIO_NTH, audio_path, "Audio")
                    else:
                        self._log(self.up_log, "  No audio for this row.\n", tag="warn")

                    _upload_file(page, SEL["ss_zone"], SS_NTH, ss_path, "Screenshot")

                    # Submit
                    self._log(self.up_log, "  Submitting...\n")
                    page.locator('button[name="wpforms[submit]"]').click()
                    page.wait_for_timeout(5000)

                    # Verify result
                    body = page.inner_text("body").lower()
                    url  = page.url
                    if any(k in body for k in
                           ["thank you", "success", "submitted", "received", "confirmation"])                             or "thank" in url:
                        self._log(self.up_log,
                                  f"  CONFIRMED submitted! URL: {url}\n", tag="ok")
                    else:
                        errors = page.locator(".wpforms-error").all_text_contents()
                        if errors:
                            self._log(self.up_log,
                                      f"  Form errors: {errors}\n", tag="error")
                        else:
                            self._log(self.up_log,
                                      f"  No success signal. URL: {url}\n", tag="warn")

                    # Save result screenshot
                    ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
                    shot = str(LOGS_DIR / f"result_row{row_num}_{ts}.png")
                    page.screenshot(path=shot)
                    self._log(self.up_log, f"  Result screenshot: {shot}\n")

                except Exception as exc:
                    self._log(self.up_log, f"  Error: {exc}\n", tag="error")
                finally:
                    page.close()

                if not test:
                    time.sleep(3)

            browser.close()

        self._log(self.up_log, "\n Upload run complete.\n", tag="ok")


    def _log(self, widget: scrolledtext.ScrolledText, msg: str, tag: str = "info"):
        tag_colors = {
            "info":  "#cdd6f4",
            "ok":    "#a6e3a1",
            "warn":  "#f9e2af",
            "error": "#f38ba8",
        }
        color = tag_colors.get(tag, "#cdd6f4")
        widget.configure(state="normal")
        start = widget.index("end-1c")
        widget.insert("end", msg)
        end = widget.index("end-1c")
        widget.tag_configure(tag, foreground=color)
        widget.tag_add(tag, start, end)
        widget.see("end")
        widget.configure(state="disabled")
        widget.update_idletasks()

    def _set_progress(self, value, status_msg=""):
        self.dl_progress["value"] = value
        if status_msg:
            self.dl_status_var.set(status_msg)
        self.root.update_idletasks()


# ─────────────────────────────────────────────────────────────────────────────
def main():
    root = tk.Tk()
    app = ISTLApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()