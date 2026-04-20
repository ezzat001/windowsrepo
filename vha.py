"""
Jefferson County Deeds - Document Downloader
---------------------------------------------
Requirements:
    pip install requests beautifulsoup4

Optional (nicer date picker):
    pip install tkcalendar

Usage:
    python jefferson_will_downloader.py
"""

import os
import re
import time
import threading
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path

import requests
import urllib3
from bs4 import BeautifulSoup

# Suppress SSL warnings — site has an expired certificate
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ─────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────
SEARCH_URL  = "https://search.jeffersondeeds.com/insttype.php"
BASE_URL    = "https://search.jeffersondeeds.com"
EXPORT_DIR  = "./exported"
DELAY       = 0.5
# ─────────────────────────────────────────

# Instrument types shown in the dropdown
# Format: (Display Label, value sent to server, subfolder name)
INSTRUMENT_TYPES = [
    ("WILL",                "WIL",  "Will"),
    ("LIS PENDENS",         "LIS",  "Lis Pendens"),
    ("DEED",                "DED",  "Deed"),
    ("MORTGAGE",            "MTG",  "Mortgage"),
    ("ASSIGNMENT",          "ASN",  "Assignment"),
    ("RELEASE",             "REL",  "Release"),
    ("POWER OF ATTORNEY",   "POA",  "Power of Attorney"),
    ("JUDGMENT LIEN",       "JDG",  "Judgment Lien"),
    ("FEDERAL LIEN",        "FED",  "Federal Lien"),
    ("FIXTURE FILING",      "FIX",  "Fixture Filing"),
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/122.0.0.0 Safari/537.36",
    "Referer":    SEARCH_URL,
    "Origin":     BASE_URL,
    "Accept":     "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Content-Type": "application/x-www-form-urlencoded",
}


# ══════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════

def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/*?:"<>|]', "_", name).strip()


def ensure_dir(path: str):
    Path(path).mkdir(parents=True, exist_ok=True)


def make_absolute(href: str, current_url: str) -> str:
    if href.startswith("http"):
        return href
    if href.startswith("/"):
        return BASE_URL + href
    base = current_url.rsplit("/", 1)[0]
    return base + "/" + href


# ══════════════════════════════════════════════════════
# SCRAPING LOGIC
# ══════════════════════════════════════════════════════

def get_form_fields(session: requests.Session, itype_value: str, log_fn) -> dict:
    """Load the search page and map all form fields, injecting the chosen instrument type."""
    resp = session.get(SEARCH_URL, headers=HEADERS, timeout=20, verify=False)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")

    form = soup.find("form")
    if not form:
        log_fn("  ⚠ Could not find form — using defaults.")
        return {}

    fields = {}
    select_count = 0

    for inp in form.find_all(["input", "select"]):
        name = inp.get("name")
        if not name:
            continue

        if inp.name == "select":
            select_count += 1
            if select_count == 1:
                # First dropdown → set to chosen instrument type
                # Find the closest matching option value
                chosen = None
                for opt in inp.find_all("option"):
                    ov = opt.get("value", "").strip().upper()
                    ot = opt.get_text(strip=True).upper()
                    if ov == itype_value or ot == itype_value:
                        chosen = opt.get("value", ot)
                        break
                if not chosen:
                    # fallback: try startswith match
                    for opt in inp.find_all("option"):
                        if opt.get_text(strip=True).upper().startswith(itype_value[:3]):
                            chosen = opt.get("value", opt.get_text(strip=True))
                            break
                fields[name] = chosen or itype_value
                log_fn(f"  ✓ itype1 field='{name}' → '{fields[name]}'")
            else:
                # itype2, itype3 → blank/default
                first_opt = inp.find("option")
                fields[name] = first_opt.get("value", "") if first_opt else ""
        else:
            field_lower = name.lower()
            if field_lower == "cnum":
                fields[name] = ""
            else:
                fields[name] = inp.get("value", "")

    log_fn(f"  Fields: {list(fields.keys())}")
    log_fn(f"  Action: {form.get('action', '(none)')}  Method: {form.get('method', 'GET').upper()}")

    return {
        "form_action": form.get("action", SEARCH_URL),
        "form_method": form.get("method", "GET").upper(),
        "fields":      fields,
    }


def do_search(session, form_info, start_date, end_date, log_fn):
    fields = dict(form_info.get("fields", {}))
    method = form_info.get("form_method", "POST")
    action = form_info.get("form_action", SEARCH_URL)

    if not action.startswith("http"):
        action = BASE_URL + "/" + action.lstrip("/")

    for key in list(fields.keys()):
        kl = key.lower()
        if kl in ("bdate", "startdate", "start_date", "sdate", "date1",
                  "fromdate", "fdate", "begindate", "datefrom"):
            fields[key] = start_date
            log_fn(f"  → start: '{key}' = {start_date}")
        elif kl in ("edate", "enddate", "end_date", "todate", "tdate",
                    "date2", "dateto", "thrudate"):
            fields[key] = end_date
            log_fn(f"  → end:   '{key}' = {end_date}")

    log_fn(f"  POST → {action}")
    log_fn(f"  Payload: {fields}")

    if method == "GET":
        resp = session.get(action, params=fields, headers=HEADERS, timeout=20, verify=False)
    else:
        resp = session.post(action, data=fields, headers=HEADERS, timeout=20, verify=False)

    resp.raise_for_status()
    log_fn(f"  Status: {resp.status_code}  Size: {len(resp.text)} bytes")
    return resp


def find_pdf_url(session, view_url):
    resp = session.get(view_url, headers=HEADERS, timeout=20, verify=False)
    resp.raise_for_status()

    if "application/pdf" in resp.headers.get("Content-Type", ""):
        return view_url
    if view_url.lower().split("?")[0].endswith(".pdf"):
        return view_url

    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup.find_all(["embed", "iframe", "object", "a", "img"]):
        src = tag.get("src") or tag.get("href") or tag.get("data") or ""
        if not src:
            continue
        sl = src.lower()
        if any(x in sl for x in [".pdf", ".tif", "viewimg", "getimage", "getdoc"]):
            return make_absolute(src, view_url)

    matches = re.findall(r'viewimg\.php[^"\'<>\s]*', resp.text)
    if matches:
        return make_absolute(matches[0], view_url)

    matches = re.findall(r'["\']([^"\']+\.(?:pdf|tif|tiff))["\']', resp.text, re.IGNORECASE)
    if matches:
        return make_absolute(matches[0], view_url)

    return None


def download_file(session, url, filepath, log_fn):
    try:
        resp = session.get(url, headers=HEADERS, timeout=30, stream=True, verify=False)
        resp.raise_for_status()
        with open(filepath, "wb") as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)
        return True
    except Exception as e:
        log_fn(f"  ✗ Download error: {e}")
        return False


def run_scraper(start_date, end_date, itype_value, subfolder, log_fn, done_fn):
    """Main pipeline — runs in background thread."""
    # Build output folder: exported/<SubFolder>/
    out_dir = os.path.join(EXPORT_DIR, subfolder)
    ensure_dir(out_dir)

    session = requests.Session()
    session.verify = False  # Bypass expired SSL certificate on jeffersondeeds.com

    # Step 1: Load form
    log_fn("Loading search form...")
    try:
        form_info = get_form_fields(session, itype_value, log_fn)
    except Exception as e:
        log_fn(f"✗ Could not load form: {e}")
        done_fn(0)
        return

    # Step 2: Submit search
    log_fn(f"\nSearching [{itype_value}]: {start_date} → {end_date}...")
    try:
        resp = do_search(session, form_info, start_date, end_date, log_fn)
    except Exception as e:
        log_fn(f"✗ Search failed: {e}")
        done_fn(0)
        return

    # Step 3: Parse VIEW links + grantor names
    soup = BeautifulSoup(resp.text, "html.parser")
    all_links = soup.find_all("a")
    log_fn(f"\n  Found {len(all_links)} total links on results page")

    view_links = []
    for a in all_links:
        if a.get_text(strip=True).upper() == "VIEW":
            href = a.get("href", "")
            if not href:
                continue
            row = a.find_parent("tr")
            grantor = ""
            if row:
                cells = row.find_all("td")
                if len(cells) > 2:
                    grantor = cells[2].get_text(" ", strip=True).split("\n")[0].strip()
            view_links.append((make_absolute(href, resp.url), grantor))

    if not view_links:
        log_fn("\n  ⚠ No VIEW links found. Try a different date range or instrument type.")
        done_fn(0)
        return

    log_fn(f"\n  Found {len(view_links)} record(s) → saving to: {os.path.abspath(out_dir)}\n")

    # Step 4: Download each file
    downloaded = 0
    for idx, (view_url, grantor) in enumerate(view_links, start=1):
        log_fn(f"[{idx}/{len(view_links)}] {grantor or '(unknown)'}")
        try:
            pdf_url = find_pdf_url(session, view_url)
        except Exception as e:
            log_fn(f"  ✗ Error: {e}")
            time.sleep(DELAY)
            continue

        if not pdf_url:
            log_fn(f"  ✗ No file found — skipping.")
            time.sleep(DELAY)
            continue

        log_fn(f"  → {pdf_url}")

        if grantor:
            name_part = sanitize_filename(grantor.replace(" ", "_")[:40])
            filename = f"{idx:04d}_{name_part}.pdf"
        else:
            filename = f"{subfolder.replace(' ','_')}_{idx:04d}.pdf"

        filepath = os.path.join(out_dir, filename)
        if os.path.exists(filepath):
            base, ext = os.path.splitext(filename)
            filepath = os.path.join(out_dir, f"{base}_{idx:04d}{ext}")
            filename = os.path.basename(filepath)

        ok = download_file(session, pdf_url, filepath, log_fn)
        if ok:
            log_fn(f"  ✓ Saved: {filename}")
            downloaded += 1

        time.sleep(DELAY)

    done_fn(downloaded)


# ══════════════════════════════════════════════════════
# DATE PICKER
# ══════════════════════════════════════════════════════

try:
    from tkcalendar import DateEntry
    HAS_TKCALENDAR = True
except ImportError:
    HAS_TKCALENDAR = False


class MiniCalendar(tk.Toplevel):
    DAYS   = ["Mo", "Tu", "We", "Th", "Fr", "Sa", "Su"]
    MONTHS = ["January","February","March","April","May","June",
              "July","August","September","October","November","December"]

    def __init__(self, parent, init_date, callback):
        super().__init__(parent)
        self.overrideredirect(True)
        self.configure(bg="#2b2b2b")
        self.callback = callback
        self._year  = init_date.year
        self._month = init_date.month
        self._build()
        self._render()
        self.update_idletasks()
        x = parent.winfo_rootx()
        y = parent.winfo_rooty() + parent.winfo_height() + 2
        self.geometry(f"+{x}+{y}")
        self.grab_set()
        self.focus_set()
        self.bind("<FocusOut>", lambda e: self.destroy())

    def _build(self):
        hdr = tk.Frame(self, bg="#3c3f41")
        hdr.pack(fill="x", padx=2, pady=2)
        tk.Button(hdr, text="◀", command=self._prev, bg="#3c3f41", fg="white",
                  relief="flat", font=("Segoe UI", 10, "bold"), cursor="hand2"
                  ).pack(side="left", padx=4)
        self.hdr_lbl = tk.Label(hdr, text="", bg="#3c3f41", fg="white",
                                font=("Segoe UI", 10, "bold"))
        self.hdr_lbl.pack(side="left", expand=True)
        tk.Button(hdr, text="▶", command=self._next, bg="#3c3f41", fg="white",
                  relief="flat", font=("Segoe UI", 10, "bold"), cursor="hand2"
                  ).pack(side="right", padx=4)
        dow = tk.Frame(self, bg="#2b2b2b")
        dow.pack(fill="x", padx=4)
        for d in self.DAYS:
            tk.Label(dow, text=d, width=3, bg="#2b2b2b", fg="#888",
                     font=("Segoe UI", 8)).pack(side="left", padx=1)
        self.grid_frame = tk.Frame(self, bg="#2b2b2b")
        self.grid_frame.pack(padx=4, pady=(0, 4))

    def _render(self):
        for w in self.grid_frame.winfo_children():
            w.destroy()
        self.hdr_lbl.config(text=f"{self.MONTHS[self._month-1]} {self._year}")
        import calendar
        for week in calendar.monthcalendar(self._year, self._month):
            row = tk.Frame(self.grid_frame, bg="#2b2b2b")
            row.pack()
            for day in week:
                if day == 0:
                    tk.Label(row, text="  ", width=3, bg="#2b2b2b"
                             ).pack(side="left", padx=1, pady=1)
                else:
                    tk.Button(
                        row, text=str(day), width=3,
                        bg="#3c3f41", fg="white", relief="flat",
                        font=("Segoe UI", 9), cursor="hand2",
                        activebackground="#4e9ff5", activeforeground="white",
                        command=lambda d=day: self._pick(d)
                    ).pack(side="left", padx=1, pady=1)

    def _prev(self):
        self._month -= 1
        if self._month < 1:
            self._month = 12; self._year -= 1
        self._render()

    def _next(self):
        self._month += 1
        if self._month > 12:
            self._month = 1; self._year += 1
        self._render()

    def _pick(self, day):
        from datetime import date
        self.callback(date(self._year, self._month, day))
        self.destroy()


class DatePickerEntry(tk.Frame):
    def __init__(self, parent, init_date, **kwargs):
        super().__init__(parent, bg=kwargs.pop("bg", "#f0f0f0"))
        self._date = init_date
        if HAS_TKCALENDAR:
            self._entry = DateEntry(self, width=12, date_pattern="mm/dd/yyyy",
                                    background="#3c3f41", foreground="white",
                                    selectbackground="#4e9ff5", font=("Segoe UI", 10))
            self._entry.set_date(init_date)
            self._entry.pack(side="left")
        else:
            self._var = tk.StringVar(value=init_date.strftime("%m/%d/%Y"))
            self._ew  = ttk.Entry(self, textvariable=self._var, width=12,
                                  font=("Segoe UI", 10))
            self._ew.pack(side="left")
            tk.Button(self, text="📅", relief="flat", bg="#f0f0f0",
                      cursor="hand2", font=("Segoe UI", 10),
                      command=self._open_picker
                      ).pack(side="left", padx=(2, 0))

    def _open_picker(self):
        try:
            from datetime import datetime
            d = datetime.strptime(self._var.get(), "%m/%d/%Y").date()
        except Exception:
            from datetime import date; d = date.today()
        MiniCalendar(self._ew, d, self._on_pick)

    def _on_pick(self, d):
        self._var.set(d.strftime("%m/%d/%Y"))
        self._date = d

    def get_date_str(self):
        if HAS_TKCALENDAR:
            return self._entry.get_date().strftime("%m/%d/%Y")
        return self._var.get().strip()


# ══════════════════════════════════════════════════════
# MAIN UI
# ══════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Jefferson County Deeds — Downloader")
        self.resizable(False, False)
        self.configure(padx=20, pady=20, bg="#f0f0f0")
        self._build_ui()

    def _build_ui(self):
        from datetime import date, timedelta
        today     = date.today()
        yesterday = today - timedelta(days=1)

        # ── Title ──────────────────────────────────────────────────────────
        tk.Label(self, text="Jefferson County Deeds",
                 font=("Segoe UI", 14, "bold"), bg="#f0f0f0"
                 ).grid(row=0, column=0, columnspan=2, pady=(0, 2))
        tk.Label(self, text="Document Downloader",
                 font=("Segoe UI", 10), bg="#f0f0f0", fg="#555"
                 ).grid(row=1, column=0, columnspan=2, pady=(0, 14))

        # ── Instrument type selector ───────────────────────────────────────
        tk.Label(self, text="Instrument Type:", bg="#f0f0f0",
                 font=("Segoe UI", 10, "bold")
                 ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 4))

        itype_frame = tk.Frame(self, bg="#f0f0f0")
        itype_frame.grid(row=3, column=0, columnspan=2, sticky="w", pady=(0, 14))

        self._itype_var = tk.StringVar(value=INSTRUMENT_TYPES[0][1])  # default = WILL

        # Build a radio button grid — 2 columns
        for i, (label, value, folder) in enumerate(INSTRUMENT_TYPES):
            r, c = divmod(i, 2)
            rb = tk.Radiobutton(
                itype_frame, text=label, variable=self._itype_var, value=value,
                bg="#f0f0f0", font=("Segoe UI", 9), activebackground="#f0f0f0",
                cursor="hand2"
            )
            rb.grid(row=r, column=c, sticky="w", padx=(0, 20), pady=1)

        # ── Date range ────────────────────────────────────────────────────
        tk.Label(self, text="Date Range:", bg="#f0f0f0",
                 font=("Segoe UI", 10, "bold")
                 ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(0, 4))

        date_frame = tk.Frame(self, bg="#f0f0f0")
        date_frame.grid(row=5, column=0, columnspan=2, sticky="w", pady=(0, 4))

        tk.Label(date_frame, text="From:", bg="#f0f0f0",
                 font=("Segoe UI", 10)).pack(side="left", padx=(0, 6))
        self.start_picker = DatePickerEntry(date_frame, init_date=yesterday, bg="#f0f0f0")
        self.start_picker.pack(side="left")

        tk.Label(date_frame, text="  To:", bg="#f0f0f0",
                 font=("Segoe UI", 10)).pack(side="left", padx=(10, 6))
        self.end_picker = DatePickerEntry(date_frame, init_date=today, bg="#f0f0f0")
        self.end_picker.pack(side="left")

        # ── Quick range buttons ────────────────────────────────────────────
        quick_frame = tk.Frame(self, bg="#f0f0f0")
        quick_frame.grid(row=6, column=0, columnspan=2, pady=(4, 12))
        for label, days in [("Yesterday", 1), ("Last 7 days", 7), ("Last 30 days", 30)]:
            tk.Button(
                quick_frame, text=label, relief="groove", cursor="hand2",
                bg="#e0e0e0", font=("Segoe UI", 8), padx=6,
                command=lambda d=days: self._set_quick_range(d)
            ).pack(side="left", padx=3)

        # ── Output path ────────────────────────────────────────────────────
        self._out_label_var = tk.StringVar()
        self._update_out_label()
        self._itype_var.trace_add("write", lambda *_: self._update_out_label())
        tk.Label(self, textvariable=self._out_label_var,
                 bg="#f0f0f0", fg="#888", font=("Segoe UI", 8)
                 ).grid(row=7, column=0, columnspan=2, sticky="w", pady=(0, 10))

        # ── Download button ────────────────────────────────────────────────
        self.search_btn = ttk.Button(
            self, text="▶  Download", command=self._on_search)
        self.search_btn.grid(row=8, column=0, columnspan=2,
                             pady=(0, 10), ipadx=10, ipady=4)

        # ── Progress ───────────────────────────────────────────────────────
        self.progress = ttk.Progressbar(self, mode="indeterminate", length=440)
        self.progress.grid(row=9, column=0, columnspan=2, pady=(0, 8))

        # ── Log ────────────────────────────────────────────────────────────
        tk.Label(self, text="Log:", bg="#f0f0f0",
                 font=("Segoe UI", 9, "bold")
                 ).grid(row=10, column=0, sticky="w")

        frame = tk.Frame(self, bg="#f0f0f0")
        frame.grid(row=11, column=0, columnspan=2, pady=(4, 0))

        self.log_box = tk.Text(frame, width=64, height=16,
                               font=("Consolas", 9), state="disabled",
                               bg="#1e1e1e", fg="#d4d4d4", relief="flat")
        sb = ttk.Scrollbar(frame, command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=sb.set)
        self.log_box.pack(side="left", fill="both")
        sb.pack(side="right", fill="y")

    def _get_subfolder(self):
        """Return the subfolder name for the currently selected instrument type."""
        val = self._itype_var.get()
        for label, value, folder in INSTRUMENT_TYPES:
            if value == val:
                return folder
        return val.title()

    def _update_out_label(self):
        subfolder = self._get_subfolder()
        path = os.path.abspath(os.path.join(EXPORT_DIR, subfolder))
        self._out_label_var.set(f"Saves to:  {path}")

    def _set_quick_range(self, days):
        from datetime import date, timedelta
        today = date.today()
        start = today - timedelta(days=days)
        if HAS_TKCALENDAR:
            self.start_picker._entry.set_date(start)
            self.end_picker._entry.set_date(today)
        else:
            self.start_picker._var.set(start.strftime("%m/%d/%Y"))
            self.end_picker._var.set(today.strftime("%m/%d/%Y"))

    def _log(self, message):
        def _upd():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", message + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(0, _upd)

    def _on_search(self):
        start = self.start_picker.get_date_str()
        end   = self.end_picker.get_date_str()

        if not re.match(r"^\d{2}/\d{2}/\d{4}$", start) or \
           not re.match(r"^\d{2}/\d{2}/\d{4}$", end):
            messagebox.showerror("Invalid Date", "Dates must be MM/DD/YYYY format.")
            return

        itype_value = self._itype_var.get()
        subfolder   = self._get_subfolder()

        self.search_btn.configure(state="disabled")
        self.progress.start(10)
        self._log("─" * 46)
        self._log(f"Type:  {subfolder}")
        self._log(f"Range: {start} → {end}")
        self._log("─" * 46)

        def done(count):
            self.progress.stop()
            self.search_btn.configure(state="normal")
            path = os.path.abspath(os.path.join(EXPORT_DIR, subfolder))
            self._log("─" * 46)
            self._log(f"✅ Done! {count} file(s) saved to:")
            self._log(f"   {path}")
            self._log("─" * 46 + "\n")

        threading.Thread(
            target=run_scraper,
            args=(start, end, itype_value, subfolder, self._log, done),
            daemon=True
        ).start()


if __name__ == "__main__":
    app = App()
    app.mainloop()