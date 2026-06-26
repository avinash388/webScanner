"""
Digital Due Diligence  v2.0
Run: python app.py

Search terms come from:
  • Excel / CSV file upload  (local file)
  • SharePoint List  or  Excel file stored on SharePoint
"""

import sys
import io
import os
import re
import json
import csv
import glob
import base64
import threading
import webbrowser
from collections import defaultdict
from datetime import datetime
from tkinter import ttk, messagebox, filedialog, scrolledtext
import tkinter as tk

try:
    import openpyxl
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl

from constants import (
    ACCENT, ACCENT2, BG, BLUE, CARD_BG, FG,
    MUTED, RED, SUCCESS, BTN_HOVER,
    FONT, FONT_B, FONT_S,
)
from ssl_utils import CA_BUNDLE
from scanner import WebsiteScanner
from report import build_html_report
import sharepoint as _sp_mod
from comparison_window import ComparisonWindow


# ── App ────────────────────────────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("First Citizens Bank — Digital Due Diligence")
        self.configure(bg=BG)
        self.resizable(True, True)
        self.minsize(700, 700)

        self._all_urls: list = []

        self._scanner        = None
        self._thread         = None
        self._url_queue: list      = []
        self._all_scan_data: list  = []
        self._terms_cfg: list      = []
        self._max_pages_cfg: int   = 200
        self._delay_cfg: float     = 0.3
        self._workers_cfg: int     = 10

        self._all_terms: list = []

        self._excel_wb     = None
        self._excel_path   = None
        self._excel_is_csv = False

        self._reports_dir = os.path.join(
            os.path.dirname(os.path.abspath(__file__)), "reports")
        os.makedirs(self._reports_dir, exist_ok=True)

        self._apply_theme()
        self._build_ui()
        self.update_idletasks()
        w, h = 760, 820
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ══════════════════════════════════════════════════════════════════════════
    # Theme
    # ══════════════════════════════════════════════════════════════════════════

    def _apply_theme(self):
        sty = ttk.Style()
        sty.theme_use("clam")

        sty.configure(".",
                       background=BG, foreground=FG,
                       troughcolor="#D8E5DC", bordercolor="#B8CCBE",
                       darkcolor=BG, lightcolor=BG,
                       focuscolor=ACCENT, font=FONT)

        sty.configure("Vertical.TScrollbar",
                       gripcount=0, background="#C8DDD0",
                       troughcolor="#E8F0EA", bordercolor=BG,
                       arrowcolor=SUCCESS, arrowsize=13)
        sty.map("Vertical.TScrollbar",
                background=[("active", SUCCESS), ("!active", "#C8DDD0")])

        sty.configure("TProgressbar",
                       background=SUCCESS, troughcolor="#D8E5DC",
                       bordercolor=BG, thickness=6)

        sty.configure("TCombobox",
                       fieldbackground=BG, background=CARD_BG,
                       foreground=FG, selectbackground=ACCENT,
                       selectforeground="white", bordercolor="#B8CCBE",
                       arrowcolor=ACCENT, padding=4)
        sty.map("TCombobox",
                fieldbackground=[("readonly", BG)],
                selectbackground=[("readonly", "#C8DDD0")],
                selectforeground=[("readonly", FG)],
                bordercolor=[("focus", ACCENT)])

        sty.configure("T.TNotebook",
                       background=CARD_BG, borderwidth=0,
                       tabmargins=[0, 0, 0, 0])
        sty.configure("T.TNotebook.Tab",
                       padding=[18, 7], font=("Segoe UI", 9),
                       background=ACCENT, foreground="white", borderwidth=0)
        sty.map("T.TNotebook.Tab",
                expand=[("selected", [0, 0, 0, 0])],
                padding=[("selected", [18, 7]), ("!selected", [18, 7])],
                background=[("selected", "#D8E5DC"), ("!selected", ACCENT)],
                foreground=[("selected", FG), ("!selected", "white")])

        sty.configure("Main.TNotebook",
                       background=ACCENT, borderwidth=0,
                       tabmargins=[0, 0, 0, 0])
        sty.configure("Main.TNotebook.Tab",
                       padding=[22, 10], font=("Segoe UI", 10, "bold"),
                       background="#D8E5DC", foreground=MUTED, borderwidth=0)
        sty.map("Main.TNotebook.Tab",
                expand=[("selected", [0, 0, 0, 0])],
                padding=[("selected", [22, 10]), ("!selected", [22, 10])],
                background=[("selected", "#154428"), ("!selected", "#D8E5DC")],
                foreground=[("selected", "white"),   ("!selected", MUTED)])

        sty.configure("Treeview",
                       background=CARD_BG, foreground=FG,
                       rowheight=26, fieldbackground=CARD_BG,
                       bordercolor="#B8CCBE", font=FONT_S)
        sty.configure("Treeview.Heading",
                       background=BLUE, foreground="white",
                       font=("Segoe UI", 9, "bold"), relief="flat")
        sty.map("Treeview",
                background=[("selected", "#C8DDD0")],
                foreground=[("selected", FG)])
        sty.map("Treeview.Heading",
                background=[("active", "#002060")])

    # ══════════════════════════════════════════════════════════════════════════
    # Layout
    # ══════════════════════════════════════════════════════════════════════════

    def _build_ui(self):
        gold_stripe = tk.Frame(self, bg=ACCENT2, height=4)
        gold_stripe.pack(fill="x")
        gold_stripe.pack_propagate(False)

        hdr = tk.Frame(self, bg=ACCENT)
        hdr.pack(fill="x")

        self._logo_img = None
        _logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                  "first_citizens_bank_logo.png")
        if os.path.isfile(_logo_path):
            try:
                from PIL import Image, ImageTk
            except ImportError:
                import subprocess
                subprocess.check_call([sys.executable, "-m", "pip",
                                       "install", "Pillow"],
                                      stdout=subprocess.DEVNULL)
                from PIL import Image, ImageTk
            try:
                _pil = Image.open(_logo_path)
                _h = 36
                _w = int(_pil.width * _h / _pil.height)
                _pil = _pil.resize((_w, _h), Image.LANCZOS)
                self._logo_img = ImageTk.PhotoImage(_pil)
            except Exception:
                pass

        tk.Label(hdr, text="Digital Due Diligence  ",
                 bg=ACCENT, fg="#A8CABB",
                 font=("Segoe UI", 11), pady=10).pack(side="right")
        if self._logo_img:
            tk.Label(hdr, image=self._logo_img, bg=ACCENT,
                     padx=12, pady=6).pack(side="right")
        else:
            tk.Label(hdr, text="First Citizens Bank  ",
                     bg=ACCENT, fg="white",
                     font=("Segoe UI", 11, "bold"), pady=10).pack(side="right")

        TAB_UNSEL_BG = ACCENT
        self._tab_btns  = {}
        self._tab_wraps = {}
        for name, label in [("scan", "Scan"), ("history", "Reports")]:
            wrap = tk.Frame(hdr, bg=TAB_UNSEL_BG, padx=2)
            wrap.pack(side="left", padx=(0, 2), fill="y")
            btn = tk.Label(wrap, text=f"  {label}  ",
                           bg=TAB_UNSEL_BG, fg="#A8CABB",
                           font=("Segoe UI", 10, "bold"), cursor="hand2",
                           pady=9)
            btn.pack(fill="both", expand=True)
            btn.bind("<Button-1>", lambda e, n=name: self._switch_main_tab(n))
            self._tab_btns[name]  = btn
            self._tab_wraps[name] = wrap

        content = tk.Frame(self, bg=BG)
        content.pack(fill="both", expand=True)

        self._scan_frame = tk.Frame(content, bg=BG)
        self._build_scan_tab(self._scan_frame)

        self._hist_frame = tk.Frame(content, bg=BG)
        self._build_history_tab(self._hist_frame)

        self._switch_main_tab("scan")

    def _switch_main_tab(self, name):
        TAB_UNSEL_BG = ACCENT
        for n, frm in [("scan", self._scan_frame),
                       ("history", self._hist_frame)]:
            if n == name:
                frm.pack(fill="both", expand=True)
                self._tab_wraps[n].config(bg=BG)
                self._tab_btns[n].config(bg=BG, fg=ACCENT)
            else:
                frm.pack_forget()
                self._tab_wraps[n].config(bg=TAB_UNSEL_BG)
                self._tab_btns[n].config(bg=TAB_UNSEL_BG, fg="#A8CABB")
        if name == "history":
            self._refresh_history()

    def _build_scan_tab(self, parent):
        outer  = tk.Frame(parent, bg=BG)
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=BG, highlightthickness=0)
        vsb    = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        self._body = tk.Frame(canvas, bg=BG)
        cw = canvas.create_window((0, 0), window=self._body, anchor="nw")

        self._body.bind("<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
            lambda e: canvas.itemconfig(cw, width=e.width))
        canvas.bind_all("<MouseWheel>",
            lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        main = tk.Frame(self._body, bg=BG)
        main.pack(fill="both", expand=True, padx=20, pady=16)

        self._build_url_section(main)
        self._build_terms_section(main)
        self._build_options_section(main)
        self._build_buttons(main)
        self._build_progress(main)
        self._build_log(main)

    def _section(self, parent, title):
        frm = tk.Frame(parent, bg=BG)
        frm.pack(fill="x", pady=(12, 4))
        tk.Label(frm, text=title.upper(), bg=BG, fg=BLUE,
                 font=("Segoe UI", 8, "bold"), anchor="w").pack(side="left")
        tk.Frame(frm, bg="#B8CCBE", height=1).pack(
            side="left", fill="x", expand=True, padx=(10, 0), pady=6)

    def _card(self, parent):
        return tk.Frame(parent, bg=CARD_BG, relief="flat",
                        highlightbackground="#B8CCBE", highlightthickness=1)

    # ══════════════════════════════════════════════════════════════════════════
    # Historical Reports tab
    # ══════════════════════════════════════════════════════════════════════════

    def _build_history_tab(self, parent):
        outer = tk.Frame(parent, bg=BG)
        outer.pack(fill="both", expand=True, padx=20, pady=16)

        self._section(outer, "Saved Reports")

        tree_card = self._card(outer)
        tree_card.pack(fill="x", pady=(0, 8))

        cols = ("datetime", "url", "terms", "pages", "matches")
        self._hist_tree = ttk.Treeview(
            tree_card, columns=cols, show="headings", height=8,
            selectmode="extended")
        for col, lbl, w, anch in [
            ("datetime", "Date / Time",    160, "w"),
            ("url",      "Website",        300, "w"),
            ("terms",    "Terms",           60, "center"),
            ("pages",    "Pages",           70, "center"),
            ("matches",  "Matches",         80, "center"),
        ]:
            self._hist_tree.heading(col, text=lbl)
            self._hist_tree.column(col, width=w, anchor=anch,
                                   stretch=(col == "datetime"))
        vsb_t = ttk.Scrollbar(tree_card, orient="vertical",
                              command=self._hist_tree.yview)
        self._hist_tree.configure(yscrollcommand=vsb_t.set)
        self._hist_tree.pack(side="left", fill="both", expand=True, pady=0)
        vsb_t.pack(side="right", fill="y")
        self._hist_tree.bind("<Double-1>", lambda e: self._open_hist_report())

        self._hist_tree.tag_configure("odd",  background="#F8FBFA")
        self._hist_tree.tag_configure("even", background=CARD_BG)

        btn_row = tk.Frame(outer, bg=BG)
        btn_row.pack(fill="x", pady=(6, 4))
        tk.Button(btn_row, text="Delete",
                  bg="#FDECEA", fg=RED, bd=0, cursor="hand2",
                  font=FONT_S, padx=14, pady=5,
                  activebackground="#F9CECE", activeforeground=RED,
                  command=self._delete_hist_report).pack(side="left")

        self._section(outer, "Compare Two Reports")

        cmp_card = self._card(outer)
        cmp_card.pack(fill="x", pady=(0, 12))
        inner = tk.Frame(cmp_card, bg=CARD_BG)
        inner.pack(fill="x", padx=14, pady=12)

        for label, attr in [("Report A  (Baseline):", "_cmp_a_var"),
                             ("Report B  (Comparison):", "_cmp_b_var")]:
            row = tk.Frame(inner, bg=CARD_BG)
            row.pack(fill="x", pady=4)
            tk.Label(row, text=label, bg=CARD_BG, fg=FG,
                     font=FONT, width=22, anchor="w").pack(side="left")
            var = tk.StringVar()
            setattr(self, attr, var)
            cb = ttk.Combobox(row, textvariable=var,
                              state="readonly", font=FONT_S, width=40)
            setattr(self, attr.replace("_var", "_cb"), cb)
            cb.pack(side="left", padx=(4, 0))

        tk.Button(inner, text="Compare Reports",
                  bg=SUCCESS, fg="white", bd=0, cursor="hand2",
                  font=FONT_B, padx=18, pady=7,
                  activebackground=BTN_HOVER, activeforeground="white",
                  command=self._compare_reports).pack(anchor="w", pady=(12, 0))

        self._refresh_history()

    # ── History helpers ───────────────────────────────────────────────────────

    def _list_reports(self):
        paths = sorted(
            glob.glob(os.path.join(self._reports_dir, "ddd_*.html")),
            reverse=True)
        reports = []
        for p in paths:
            try:
                with open(p, encoding="utf-8") as f:
                    content = f.read()
                m = re.search(
                    r'<script id="ddd-meta" type="application/json">(.*?)</script>',
                    content, re.DOTALL)
                if m:
                    d = json.loads(m.group(1))
                else:
                    d = {"timestamp": os.path.basename(p),
                         "base_url": "", "search_terms": [],
                         "scan_data": [], "summary": {}}
                reports.append((p, d))
            except Exception:
                pass
        return reports

    def _refresh_history(self):
        if not hasattr(self, "_hist_tree"):
            return
        reports = self._list_reports()
        self._hist_tree.delete(*self._hist_tree.get_children())
        labels = []
        for i, (path, d) in enumerate(reports):
            s   = d.get("summary", {})
            tag = "odd" if i % 2 else "even"
            self._hist_tree.insert("", "end", iid=path, tags=(tag,),
                values=(
                    d.get("timestamp", "—"),
                    d.get("base_url",  "—"),
                    len(d.get("search_terms", [])),
                    s.get("total_pages",   "—"),
                    s.get("total_matches", "—"),
                ))
            ts  = d.get("timestamp", "")
            url = d.get("base_url",  "")
            labels.append(f"{ts}  —  {url}" if url else ts)
        for attr in ("_cmp_a_cb", "_cmp_b_cb"):
            if hasattr(self, attr):
                getattr(self, attr).configure(values=labels)

    def _selected_report_path(self):
        sel = self._hist_tree.selection()
        return sel[0] if sel else None

    def _open_hist_report(self):
        path = self._selected_report_path()
        if not path:
            messagebox.showinfo("No Selection", "Select a report first.")
            return
        webbrowser.open(path)

    def _delete_hist_report(self):
        paths = list(self._hist_tree.selection())
        if not paths:
            messagebox.showinfo("No Selection",
                                "Select one or more reports first.")
            return
        n   = len(paths)
        msg = ("Delete this report permanently?"
               if n == 1 else
               f"Delete {n} selected reports permanently?")
        if messagebox.askyesno("Delete", msg):
            for p in paths:
                try:
                    os.remove(p)
                except Exception:
                    pass
            self._refresh_history()

    def _report_label_to_path(self, label):
        for path, d in self._list_reports():
            ts        = d.get("timestamp", "")
            url       = d.get("base_url",  "")
            candidate = f"{ts}  —  {url}" if url else ts
            if candidate == label:
                return path, d
        return None, None

    def _compare_reports(self):
        la = self._cmp_a_var.get().strip()
        lb = self._cmp_b_var.get().strip()
        if not la or not lb:
            messagebox.showwarning("Select Reports",
                "Choose both Report A and Report B.")
            return
        if la == lb:
            messagebox.showwarning("Same Report",
                "Select two different reports to compare.")
            return
        pa, da = self._report_label_to_path(la)
        pb, db = self._report_label_to_path(lb)
        if not da or not db:
            messagebox.showerror("Not Found",
                "Could not load one or both reports.")
            return
        ComparisonWindow(self, da, db)

    # ── Section 1: Target Websites ────────────────────────────────────────────

    def _build_url_section(self, parent):
        self._section(parent, "1  Target Websites")

        add_card = self._card(parent)
        add_card.pack(fill="x", pady=(0, 6))
        add_row = tk.Frame(add_card, bg=CARD_BG)
        add_row.pack(fill="x", padx=12, pady=8)
        self._url_var = tk.StringVar()
        url_entry = tk.Entry(add_row, textvariable=self._url_var,
                             font=FONT, bd=0, fg=FG, bg=BG,
                             insertbackground=FG, relief="flat")
        url_entry.pack(side="left", fill="x", expand=True, ipady=5)
        url_entry.insert(0, "https://")
        url_entry.bind("<Return>", lambda _: self._add_url())
        tk.Button(add_row, text="Add URL",
                  bg=SUCCESS, fg="white", bd=0, cursor="hand2",
                  font=FONT_S, padx=12, pady=5,
                  activebackground=BTN_HOVER, activeforeground="white",
                  command=self._add_url).pack(side="right", padx=(10, 0))

        hdr = tk.Frame(parent, bg=BG)
        hdr.pack(fill="x", pady=(4, 2))
        self._urls_count_var = tk.StringVar(value="WEBSITES TO SCAN (0)")
        tk.Label(hdr, textvariable=self._urls_count_var,
                 bg=BG, fg=BLUE, font=("Segoe UI", 8, "bold"),
                 anchor="w").pack(side="left")
        tk.Button(hdr, text="Clear All",
                  bg="#FDECEA", fg=RED, bd=0, cursor="hand2",
                  font=FONT_S, padx=8, pady=3,
                  activebackground="#F9CECE", activeforeground=RED,
                  command=self._clear_urls).pack(side="right")

        list_card = self._card(parent)
        list_card.pack(fill="x", pady=(0, 12))
        lb_frame = tk.Frame(list_card, bg=CARD_BG)
        lb_frame.pack(fill="x")
        self._urls_lb = tk.Listbox(
            lb_frame, font=FONT, bg=CARD_BG, fg=FG, bd=0,
            selectbackground="#C8DDD0", selectforeground=FG,
            highlightthickness=0, height=4, relief="flat", activestyle="none")
        vsb_u = ttk.Scrollbar(lb_frame, orient="vertical",
                              command=self._urls_lb.yview)
        self._urls_lb.configure(yscrollcommand=vsb_u.set)
        self._urls_lb.pack(side="left", fill="both", expand=True,
                           padx=(8, 0), pady=4)
        vsb_u.pack(side="right", fill="y", pady=4, padx=(0, 4))
        self._urls_lb.bind("<Delete>",    lambda _: self._remove_url())
        self._urls_lb.bind("<BackSpace>", lambda _: self._remove_url())
        tk.Label(list_card,
                 text="Select a URL and press Delete to remove",
                 bg=CARD_BG, fg="#94a3b8",
                 font=("Segoe UI", 8), anchor="w").pack(
            fill="x", padx=8, pady=(0, 4))

    def _add_url(self):
        url = self._url_var.get().strip()
        if not url or url == "https://":
            return
        if not url.startswith("http"):
            url = "https://" + url
        if url not in self._all_urls:
            self._all_urls.append(url)
            self._refresh_urls_lb()
        self._url_var.set("https://")

    def _remove_url(self):
        sel = self._urls_lb.curselection()
        if sel:
            self._all_urls.pop(sel[0])
            self._refresh_urls_lb()

    def _clear_urls(self):
        if self._all_urls and messagebox.askyesno(
                "Clear All", "Remove all URLs from the list?"):
            self._all_urls.clear()
            self._refresh_urls_lb()

    def _refresh_urls_lb(self):
        self._urls_lb.delete(0, "end")
        for u in self._all_urls:
            self._urls_lb.insert("end", f"  {u}")
        self._urls_count_var.set(
            f"WEBSITES TO SCAN ({len(self._all_urls)})")

    # ══════════════════════════════════════════════════════════════════════════
    # Section 2: Search Terms  (tabbed: Excel Upload | SharePoint)
    # ══════════════════════════════════════════════════════════════════════════

    def _build_terms_section(self, parent):
        self._section(parent, "2  Search Terms")

        nb_card = self._card(parent)
        nb_card.pack(fill="x", pady=(0, 6))

        nb = ttk.Notebook(nb_card, style="T.TNotebook")
        nb.pack(fill="x", padx=2, pady=2)

        t1 = tk.Frame(nb, bg=CARD_BG)
        nb.add(t1, text="  Excel / CSV Upload  ")
        self._build_excel_tab(t1)

        t2 = tk.Frame(nb, bg=CARD_BG)
        nb.add(t2, text="  SharePoint  ")
        self._build_sharepoint_tab(t2)

        hdr = tk.Frame(parent, bg=BG)
        hdr.pack(fill="x", pady=(4, 2))
        self._terms_count_var = tk.StringVar(value="LOADED SEARCH TERMS (0)")
        tk.Label(hdr, textvariable=self._terms_count_var,
                 bg=BG, fg=BLUE, font=("Segoe UI", 8, "bold"),
                 anchor="w").pack(side="left")
        tk.Button(hdr, text="Clear All",
                  bg="#FDECEA", fg=RED, bd=0, cursor="hand2",
                  font=FONT_S, padx=8, pady=3,
                  activebackground="#F9CECE", activeforeground=RED,
                  command=self._clear_terms).pack(side="right")

        list_card = self._card(parent)
        list_card.pack(fill="x", pady=(0, 12))
        lb_frame = tk.Frame(list_card, bg=CARD_BG)
        lb_frame.pack(fill="x")

        self._terms_lb = tk.Listbox(
            lb_frame, font=FONT, bg=CARD_BG, fg=FG, bd=0,
            selectbackground="#C8DDD0", selectforeground=FG,
            highlightthickness=0, height=5, relief="flat",
            activestyle="none")
        vsb2 = ttk.Scrollbar(lb_frame, orient="vertical",
                              command=self._terms_lb.yview)
        self._terms_lb.configure(yscrollcommand=vsb2.set)
        self._terms_lb.pack(side="left", fill="both", expand=True,
                            padx=(8, 0), pady=4)
        vsb2.pack(side="right", fill="y", pady=4, padx=(0, 4))

        self._terms_lb.bind("<Delete>",    lambda e: self._remove_selected())
        self._terms_lb.bind("<BackSpace>", lambda e: self._remove_selected())

        ctx_menu = tk.Menu(self._terms_lb, tearoff=0)
        ctx_menu.add_command(label="Remove Selected",
                             command=self._remove_selected)
        ctx_menu.add_command(label="Clear All", command=self._clear_terms)

        def _show_ctx(e):
            self._terms_lb.selection_clear(0, "end")
            self._terms_lb.selection_set(self._terms_lb.nearest(e.y))
            try:    ctx_menu.tk_popup(e.x_root, e.y_root)
            finally: ctx_menu.grab_release()

        self._terms_lb.bind("<Button-3>", _show_ctx)

        tk.Label(list_card,
                 text="Select a term and press Delete to remove  |  right-click for menu",
                 bg=CARD_BG, fg="#94a3b8",
                 font=("Segoe UI", 8), anchor="w").pack(
            fill="x", padx=8, pady=(0, 4))

    # ── Excel Upload tab ──────────────────────────────────────────────────────

    def _build_excel_tab(self, parent):
        inner = tk.Frame(parent, bg=CARD_BG)
        inner.pack(fill="x", padx=14, pady=12)

        r1 = tk.Frame(inner, bg=CARD_BG)
        r1.pack(fill="x", pady=(0, 8))
        tk.Label(r1, text="File:", bg=CARD_BG, fg=FG,
                 font=FONT, width=9, anchor="w").pack(side="left")
        self._xl_file_var = tk.StringVar(value="No file selected")
        tk.Label(r1, textvariable=self._xl_file_var,
                 bg=BG, fg=MUTED, font=FONT_S, anchor="w",
                 width=36).pack(side="left", fill="x", expand=True, padx=(4, 8))
        tk.Button(r1, text="Browse…",
                  bg=SUCCESS, fg="white", bd=0, cursor="hand2",
                  font=FONT_S, padx=12, pady=5,
                  activebackground=BTN_HOVER, activeforeground="white",
                  command=self._xl_browse).pack(side="right")

        r2 = tk.Frame(inner, bg=CARD_BG)
        r2.pack(fill="x", pady=(0, 8))
        tk.Label(r2, text="Sheet:", bg=CARD_BG, fg=FG,
                 font=FONT, width=9, anchor="w").pack(side="left")
        self._xl_sheet_var = tk.StringVar()
        self._xl_sheet_cb  = ttk.Combobox(r2, textvariable=self._xl_sheet_var,
                                          font=FONT_S, state="readonly", width=17)
        self._xl_sheet_cb.pack(side="left", padx=(4, 16))
        self._xl_sheet_cb.bind("<<ComboboxSelected>>", self._xl_sheet_changed)

        tk.Label(r2, text="Column:", bg=CARD_BG, fg=FG,
                 font=FONT).pack(side="left")
        self._xl_col_var = tk.StringVar()
        self._xl_col_cb  = ttk.Combobox(r2, textvariable=self._xl_col_var,
                                        font=FONT_S, state="readonly", width=17)
        self._xl_col_cb.pack(side="left", padx=(4, 0))

        self._xl_info_var = tk.StringVar(
            value="Browse an Excel (.xlsx) or CSV file — terms are loaded from the selected column")
        tk.Label(inner, textvariable=self._xl_info_var,
                 bg=CARD_BG, fg=MUTED, font=FONT_S,
                 anchor="w", wraplength=600).pack(fill="x", pady=(0, 8))

        tk.Button(inner, text="Add Terms from File",
                  bg=SUCCESS, fg="white", bd=0, cursor="hand2",
                  font=FONT_S, padx=14, pady=6,
                  activebackground=BTN_HOVER, activeforeground="white",
                  command=self._xl_load).pack(anchor="w")

    def _xl_browse(self):
        path = filedialog.askopenfilename(
            title="Select Excel or CSV",
            filetypes=[("Excel / CSV", "*.xlsx *.xls *.csv"),
                       ("All Files", "*.*")])
        if not path:
            return
        self._excel_path = path
        fname = path.replace("\\", "/").split("/")[-1]
        self._xl_file_var.set(fname)
        try:
            if path.lower().endswith(".csv"):
                self._excel_is_csv = True
                self._excel_wb     = None
                with open(path, newline="", encoding="utf-8-sig") as f:
                    headers = next(csv.reader(f), [])
                headers = headers or ["Column 1"]
                self._xl_sheet_cb.configure(values=["(CSV)"])
                self._xl_sheet_var.set("(CSV)")
                self._xl_col_cb.configure(values=headers)
                self._xl_col_var.set(headers[0])
                self._xl_info_var.set(
                    f"CSV loaded — {len(headers)} column(s). "
                    "Choose the column that contains search terms.")
            else:
                self._excel_is_csv = False
                wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
                self._excel_wb = wb
                sheets = wb.sheetnames
                self._xl_sheet_cb.configure(values=sheets)
                self._xl_sheet_var.set(sheets[0])
                self._xl_sheet_changed()
        except Exception as ex:
            messagebox.showerror("Load Error", f"Could not open file:\n{ex}")

    def _xl_sheet_changed(self, _=None):
        if not self._excel_wb:
            return
        ws = self._excel_wb[self._xl_sheet_var.get()]
        headers = []
        for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            for c in row:
                headers.append(str(c) if c is not None
                               else f"Col {len(headers)+1}")
        headers = headers or [f"Col {i+1}" for i in range(ws.max_column or 1)]
        self._xl_col_cb.configure(values=headers)
        self._xl_col_var.set(headers[0])
        self._xl_info_var.set(
            f"Sheet '{self._xl_sheet_var.get()}' — "
            f"{ws.max_row or 0} rows · {len(headers)} column(s). "
            "Choose the column that contains search terms.")

    def _xl_load(self):
        if not self._excel_path:
            messagebox.showwarning("No File", "Browse for a file first.")
            return
        col = self._xl_col_var.get()
        if not col:
            messagebox.showwarning("No Column", "Select a column first.")
            return
        try:
            terms = []
            if self._excel_is_csv:
                with open(self._excel_path, newline="",
                          encoding="utf-8-sig") as f:
                    for row in csv.DictReader(f):
                        v = row.get(col, "").strip()
                        if v:
                            terms.append(v)
            else:
                ws  = self._excel_wb[self._xl_sheet_var.get()]
                hdr = next(ws.iter_rows(min_row=1, max_row=1,
                                        values_only=True), [])
                try:
                    ci = list(hdr).index(col)
                except ValueError:
                    messagebox.showerror("Column Error",
                        f"Column '{col}' not found.")
                    return
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if ci < len(row) and row[ci] is not None:
                        v = str(row[ci]).strip()
                        if v:
                            terms.append(v)
            if not terms:
                messagebox.showinfo("Empty",
                                    "No terms found in that column.")
                return
            added = self._add_terms(terms)
            self._show_added(added, len(terms))
        except Exception as ex:
            messagebox.showerror("Read Error", f"Failed to read terms:\n{ex}")

    # ── SharePoint tab ────────────────────────────────────────────────────────

    def _build_sharepoint_tab(self, parent):
        inner = tk.Frame(parent, bg=CARD_BG)
        inner.pack(fill="x", padx=14, pady=12)

        def field_row(container, label_text, var, lw=14):
            row = tk.Frame(container, bg=CARD_BG)
            row.pack(fill="x", pady=2)
            tk.Label(row, text=label_text, bg=CARD_BG, fg=FG,
                     font=FONT, width=lw, anchor="w").pack(side="left")
            tk.Entry(row, textvariable=var, font=FONT, bd=0,
                     fg=FG, bg=BG, insertbackground=FG,
                     relief="flat").pack(
                side="left", fill="x", expand=True, ipady=4, padx=(4, 0))

        self._sp_url_var = tk.StringVar(
            value="https://yourcompany.sharepoint.com/sites/SiteName")
        field_row(inner, "Site URL:", self._sp_url_var)

        src_row = tk.Frame(inner, bg=CARD_BG)
        src_row.pack(fill="x", pady=(10, 2))
        tk.Label(src_row, text="Source:", bg=CARD_BG, fg=FG,
                 font=FONT, width=14, anchor="w").pack(side="left")
        self._sp_src_var = tk.StringVar(value="list")
        for val, lbl in [("list",  "SharePoint List"),
                         ("excel", "Excel File on SharePoint")]:
            tk.Radiobutton(src_row, text=lbl,
                           variable=self._sp_src_var, value=val,
                           bg=CARD_BG, fg=FG, font=FONT_S,
                           activebackground=CARD_BG, selectcolor=CARD_BG,
                           command=self._sp_toggle_src).pack(
                side="left", padx=(4, 14))

        self._sp_list_frame   = tk.Frame(inner, bg=CARD_BG)
        self._sp_list_var     = tk.StringVar(value="Search Terms")
        self._sp_list_col_var = tk.StringVar(value="Title")
        field_row(self._sp_list_frame, "List Name:",   self._sp_list_var)
        field_row(self._sp_list_frame, "Column Name:", self._sp_list_col_var)

        self._sp_xl_frame    = tk.Frame(inner, bg=CARD_BG)
        self._sp_xl_path_var = tk.StringVar(
            value="/sites/SiteName/Shared Documents/terms.xlsx")
        self._sp_xl_col_var  = tk.StringVar(value="Term")
        field_row(self._sp_xl_frame, "File Path:",   self._sp_xl_path_var)
        field_row(self._sp_xl_frame, "Column Name:", self._sp_xl_col_var)

        cred_row = tk.Frame(inner, bg=CARD_BG)
        cred_row.pack(fill="x", pady=(12, 4))
        tk.Button(cred_row, text="Edit Config",
                  bg="#D8E5DC", fg=ACCENT, bd=0, cursor="hand2",
                  font=FONT_S, padx=10, pady=4,
                  activebackground="#B8CCBE", activeforeground=ACCENT,
                  command=self._sp_open_config).pack(side="right")
        self._sp_refresh_config_status()

        btn_row = tk.Frame(inner, bg=CARD_BG)
        btn_row.pack(fill="x", pady=(6, 0))
        self._sp_btn = tk.Button(
            btn_row, text="Fetch Terms from SharePoint",
            bg=SUCCESS, fg="white", bd=0, cursor="hand2",
            font=FONT_S, padx=14, pady=7,
            activebackground=BTN_HOVER, activeforeground="white",
            command=self._sp_start)
        self._sp_btn.pack(side="left")
        self._sp_status_var = tk.StringVar(value="Ready")
        self._sp_lbl = tk.Label(btn_row, textvariable=self._sp_status_var,
                                bg=CARD_BG, fg=MUTED, font=FONT_S)
        self._sp_lbl.pack(side="left", padx=(12, 0))

        self._sp_toggle_src()

    def _sp_config_path(self):
        return os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "sharepoint_config.json")

    def _load_sp_config(self):
        path = self._sp_config_path()
        if not os.path.isfile(path):
            raise FileNotFoundError(
                f"sharepoint_config.json not found.\n"
                f"Expected at: {path}\n"
                "Click 'Edit Config' to create and fill it in.")
        with open(path, encoding="utf-8") as f:
            return json.load(f)

    def _sp_refresh_config_status(self):
        pass

    def _sp_open_config(self):
        path = self._sp_config_path()
        if not os.path.isfile(path):
            template = {
                "_comment": "auth_method: 'user' for username+password, 'app' for client credentials",
                "auth_method": "user",
                "username": "your.email@company.com",
                "password": "your_password_here",
                "client_id": "",
                "client_secret": "",
                "tenant_id": ""
            }
            with open(path, "w", encoding="utf-8") as f:
                json.dump(template, f, indent=2)
        os.startfile(path)
        self.after(2000, self._sp_refresh_config_status)

    def _sp_toggle_src(self):
        self._sp_xl_frame.pack_forget()
        self._sp_list_frame.pack_forget()
        if self._sp_src_var.get() == "list":
            self._sp_list_frame.pack(fill="x", pady=(0, 4))
        else:
            self._sp_xl_frame.pack(fill="x", pady=(0, 4))

    def _sp_start(self):
        site = self._sp_url_var.get().strip()
        if not site or "yourcompany" in site:
            messagebox.showwarning("Missing URL",
                "Enter your SharePoint site URL first.")
            return
        if not _sp_mod.SP_AVAILABLE:
            self._sp_status_var.set("Installing library…")
            self._sp_lbl.config(fg="#f59e0b")
            self.update_idletasks()
            if not _sp_mod.ensure_sp():
                messagebox.showerror(
                    "Package Required",
                    "Could not auto-install Office365-REST-Python-Client.\n\n"
                    "Install manually and restart:\n"
                    "  pip install Office365-REST-Python-Client")
                self._sp_status_var.set("Library missing — see error")
                self._sp_lbl.config(fg=RED)
                return
        self._sp_btn.config(state="disabled")
        self._sp_status_var.set("Connecting…")
        self._sp_lbl.config(fg="#f59e0b")
        threading.Thread(target=self._sp_thread, daemon=True).start()

    def _sp_thread(self):
        try:
            from office365.sharepoint.client_context import ClientContext
            from office365.runtime.auth.user_credential import UserCredential
            from office365.runtime.auth.client_credential import ClientCredential

            cfg  = self._load_sp_config()
            site = self._sp_url_var.get().strip()
            if cfg.get("auth_method", "user") == "user":
                cred = UserCredential(cfg["username"], cfg["password"])
            else:
                cred = ClientCredential(cfg["client_id"], cfg["client_secret"])
            ctx = ClientContext(site).with_credentials(cred)

            if CA_BUNDLE is not True:
                try:
                    ctx.pending_request().beforeExecute += \
                        lambda req: req.session.__setattr__("verify", CA_BUNDLE) \
                        if hasattr(req, "session") else None
                except Exception:
                    pass
                os.environ.setdefault("REQUESTS_CA_BUNDLE", str(CA_BUNDLE))

            self.after(0, lambda: self._sp_status_var.set("Fetching…"))

            terms = (self._sp_fetch_list(ctx)
                     if self._sp_src_var.get() == "list"
                     else self._sp_fetch_excel(ctx))

            added = self._add_terms(terms)

            def _ok():
                self._sp_btn.config(state="normal")
                self._sp_status_var.set(
                    f"✔ {added} new term(s) added "
                    f"({len(terms)-added} duplicate(s) skipped)")
                self._sp_lbl.config(fg=SUCCESS)
                messagebox.showinfo("SharePoint",
                    f"Fetched {len(terms)} term(s) from SharePoint.\n"
                    f"{added} new, {len(terms)-added} duplicate(s) skipped.")
            self.after(0, _ok)

        except Exception as ex:
            err = str(ex)
            def _fail():
                self._sp_btn.config(state="normal")
                self._sp_status_var.set(f"Error: {err[:55]}")
                self._sp_lbl.config(fg=RED)
                messagebox.showerror("SharePoint Error",
                    f"Could not fetch terms:\n\n{err}")
            self.after(0, _fail)

    def _sp_fetch_list(self, ctx):
        name = self._sp_list_var.get().strip()
        col  = self._sp_list_col_var.get().strip()
        if not name or not col:
            raise ValueError("List name and column name are required.")
        self.after(0, lambda: self._sp_status_var.set(
            f"Reading list '{name}'…"))
        items = (ctx.web.lists
                    .get_by_title(name)
                    .items.select([col])
                    .top(5000)
                    .get()
                    .execute_query())
        return [str(it.properties[col]).strip()
                for it in items
                if it.properties.get(col)
                and str(it.properties[col]).strip()]

    def _sp_fetch_excel(self, ctx):
        path = self._sp_xl_path_var.get().strip()
        col  = self._sp_xl_col_var.get().strip()
        if not path or not col:
            raise ValueError("File path and column name are required.")
        self.after(0, lambda: self._sp_status_var.set(
            "Downloading file from SharePoint…"))
        content = (ctx.web
                      .get_file_by_server_relative_url(path)
                      .read()
                      .execute_query())
        wb = openpyxl.load_workbook(io.BytesIO(content.value),
                                    read_only=True, data_only=True)
        ws  = wb.active
        hdr = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), [])
        try:
            ci = list(hdr).index(col)
        except ValueError:
            raise ValueError(
                f"Column '{col}' not found. Available: {[h for h in hdr if h]}")
        return [str(row[ci]).strip()
                for row in ws.iter_rows(min_row=2, values_only=True)
                if ci < len(row) and row[ci] is not None
                and str(row[ci]).strip()]

    # ══════════════════════════════════════════════════════════════════════════
    # Unified term management
    # ══════════════════════════════════════════════════════════════════════════

    def _add_terms(self, terms):
        added = 0
        for t in terms:
            t = str(t).strip()
            if t and t not in self._all_terms:
                self._all_terms.append(t)
                added += 1
        self._refresh_lb()
        return added

    def _remove_selected(self):
        sel = self._terms_lb.curselection()
        if sel:
            self._all_terms.pop(sel[0])
            self._refresh_lb()

    def _clear_terms(self):
        if self._all_terms and messagebox.askyesno(
                "Clear All", "Remove all loaded search terms?"):
            self._all_terms.clear()
            self._refresh_lb()

    def _refresh_lb(self):
        self._terms_lb.delete(0, "end")
        for t in self._all_terms:
            self._terms_lb.insert("end", f"  {t}")
        self._terms_count_var.set(
            f"LOADED SEARCH TERMS ({len(self._all_terms)})")

    def _get_terms(self):
        return list(self._all_terms)

    def _show_added(self, added, total):
        skipped = total - added
        if added:
            msg = f"✔ {added} term(s) added to the list."
            if skipped:
                msg += f"  ({skipped} duplicate(s) skipped)"
            messagebox.showinfo("Terms Added", msg)
        else:
            messagebox.showinfo("No New Terms",
                "All terms are already in the list (no duplicates added).")

    # ══════════════════════════════════════════════════════════════════════════
    # Section 3: Options
    # ══════════════════════════════════════════════════════════════════════════

    def _build_options_section(self, parent):
        self._section(parent, "3  Options")
        card = self._card(parent)
        card.pack(fill="x", pady=(0, 14))
        inner = tk.Frame(card, bg=CARD_BG)
        inner.pack(fill="x", padx=12, pady=8)

        tk.Label(inner, text="Max pages:", bg=CARD_BG, fg=FG,
                 font=FONT).grid(row=0, column=0, sticky="w", pady=4)
        self._max_pages_var = tk.StringVar(value="200")
        tk.Entry(inner, textvariable=self._max_pages_var, width=8,
                 font=FONT, bg=BG, relief="flat").grid(
            row=0, column=1, sticky="w", padx=8)

        tk.Label(inner, text="Delay (sec):", bg=CARD_BG, fg=FG,
                 font=FONT).grid(row=0, column=2, sticky="w", padx=(24, 0))
        self._delay_var = tk.StringVar(value="0.3")
        tk.Entry(inner, textvariable=self._delay_var, width=6,
                 font=FONT, bg=BG, relief="flat").grid(
            row=0, column=3, sticky="w", padx=8)

        tk.Label(inner, text="Workers:", bg=CARD_BG, fg=FG,
                 font=FONT).grid(row=1, column=0, sticky="w", pady=4)
        self._workers_var = tk.StringVar(value="10")
        tk.Entry(inner, textvariable=self._workers_var, width=8,
                 font=FONT, bg=BG, relief="flat").grid(
            row=1, column=1, sticky="w", padx=8)
        tk.Label(inner, text="parallel requests  (2–20 recommended)",
                 bg=CARD_BG, fg=MUTED, font=FONT_S).grid(
            row=1, column=2, columnspan=2, sticky="w", padx=(24, 0))

    # ══════════════════════════════════════════════════════════════════════════
    # Buttons / progress / log
    # ══════════════════════════════════════════════════════════════════════════

    def _build_buttons(self, parent):
        row = tk.Frame(parent, bg=BG)
        row.pack(fill="x", pady=(0, 12))

        self._start_btn = tk.Button(
            row, text="  Start Scan",
            bg=SUCCESS, fg="white", font=FONT_B, bd=0, cursor="hand2",
            padx=20, pady=8,
            activebackground=BTN_HOVER, activeforeground="white",
            command=self._start_scan)
        self._start_btn.pack(side="left")

        self._stop_btn = tk.Button(
            row, text="  Stop",
            bg="#D8E5DC", fg=MUTED, font=FONT_B, bd=0, cursor="hand2",
            padx=20, pady=8, state="disabled", command=self._stop_scan)
        self._stop_btn.pack(side="left", padx=8)

    def _build_progress(self, parent):
        self._prog_var = tk.StringVar(value="Ready")
        tk.Label(parent, textvariable=self._prog_var,
                 bg=BG, fg=MUTED, font=FONT_S).pack(anchor="w")
        self._pbar = ttk.Progressbar(parent, mode="indeterminate", length=200)
        self._pbar.pack(fill="x", pady=(2, 8))

    def _build_log(self, parent):
        self._section(parent, "Log")
        self._log = scrolledtext.ScrolledText(
            parent, height=10, font=("Consolas", 9),
            bg="#0D2118", fg="#8AADA0", insertbackground="white",
            relief="flat", bd=0, state="disabled")
        self._log.pack(fill="both", expand=True)
        self._log.tag_config("match", foreground="#5FCE8A")
        self._log.tag_config("error", foreground="#F87171")
        self._log.tag_config("info",  foreground="#6EA8D8")
        self._log.tag_config("done",  foreground="#C49A2A")

    def _log_write(self, msg, tag=""):
        def _do():
            self._log.config(state="normal")
            ts = datetime.now().strftime("%H:%M:%S")
            self._log.insert("end", f"[{ts}] {msg}\n", tag)
            self._log.see("end")
            self._log.config(state="disabled")
        self.after(0, _do)

    # ══════════════════════════════════════════════════════════════════════════
    # Scan control
    # ══════════════════════════════════════════════════════════════════════════

    def _start_scan(self):
        urls = list(self._all_urls)
        if not urls:
            messagebox.showwarning("No URLs",
                "Add at least one website URL before starting the scan.")
            return

        terms = self._get_terms()
        if not terms:
            messagebox.showwarning("No Terms",
                "Load at least one search term (Excel or SharePoint) "
                "before starting the scan.")
            return

        try:
            self._max_pages_cfg = int(self._max_pages_var.get())
            self._delay_cfg     = float(self._delay_var.get())
            self._workers_cfg   = max(1, int(self._workers_var.get()))
        except ValueError:
            messagebox.showerror("Invalid Options",
                "Max pages and workers must be integers; delay must be a number.")
            return

        self._terms_cfg     = terms
        self._url_queue     = urls[:]
        self._all_scan_data = []

        self._log.config(state="normal")
        self._log.delete("1.0", "end")
        self._log.config(state="disabled")
        self._start_btn.config(state="disabled")
        self._stop_btn.config(state="normal", bg="#FDECEA", fg=RED)
        self._pbar.start(12)

        self._log_write(f"Starting scan of {len(urls)} website(s)", "info")
        self._log_write(f"Terms ({len(terms)}): {', '.join(terms)}", "info")
        self._log_write(
            f"Max pages per site: {self._max_pages_cfg}  |  "
            f"Delay: {self._delay_cfg}s", "info")
        self._log_write("─" * 60)
        self._scan_next()

    def _scan_next(self):
        if not self._url_queue:
            self._finish_all()
            return
        url   = self._url_queue.pop(0)
        done  = len(self._all_scan_data) + 1
        total = done + len(self._url_queue)
        self._prog_var.set(f"Scanning {done}/{total}: {url[:70]}")
        self._log_write(f"── Site {done}/{total}: {url}", "info")

        self._scanner = WebsiteScanner(
            base_url=url, search_texts=self._terms_cfg,
            delay=self._delay_cfg, max_pages=self._max_pages_cfg,
            on_progress=self._on_progress, on_done=self._on_done,
            max_workers=self._workers_cfg)
        self._thread = threading.Thread(
            target=self._scanner.run, daemon=True)
        self._thread.start()

    def _stop_scan(self):
        self._url_queue.clear()
        if self._scanner:
            self._scanner.stop()
        self._log_write("Scan stopped by user.", "error")

    def _on_progress(self, msg):
        tag = "match" if "✔" in msg else ("error" if "⚠" in msg else "")
        self._log_write(msg, tag)
        self.after(0, lambda: self._prog_var.set(msg[:80]))

    def _on_done(self, results, errors, total):
        base_url = self._scanner.base_url
        self._all_scan_data.append({
            "base_url": base_url,
            "results":  results,
            "errors":   errors,
            "pages":    total,
        })
        found = defaultdict(int)
        for r in results:
            for m in r["matches"]:
                found[m] += 1

        def _site_done():
            self._log_write(
                f"  Pages: {total}  |  Matches: {len(results)}", "done")
            for t in self._terms_cfg:
                if t in found:
                    self._log_write(
                        f"    ✔  '{t}'  → {found[t]} page(s)", "match")
                else:
                    self._log_write(f"    ✘  '{t}'  → NOT FOUND", "error")
            self._log_write("─" * 60)
            if self._url_queue and not self._scanner._stop:
                self._scan_next()
            else:
                self._finish_all()

        self.after(0, _site_done)

    def _finish_all(self):
        self._pbar.stop()
        self._start_btn.config(state="normal")
        self._stop_btn.config(state="disabled", bg="#D8E5DC", fg=MUTED)
        total_pages   = sum(d["pages"]       for d in self._all_scan_data)
        total_matches = sum(len(d["results"]) for d in self._all_scan_data)
        n_sites       = len(self._all_scan_data)
        self._prog_var.set(
            f"Done — {n_sites} site(s), {total_pages} pages scanned, "
            f"{total_matches} page(s) matched")
        self._log_write(
            f"All scans complete: {n_sites} site(s) · "
            f"{total_pages} pages · {total_matches} matched", "done")
        self._auto_save_report()
        self._refresh_history()

    def _auto_save_report(self):
        if not self._all_scan_data:
            return
        ts           = datetime.now().strftime("%Y%m%d_%H%M%S")
        ts_display   = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        search_terms = self._get_terms()
        for site_data in self._all_scan_data:
            base_url = site_data.get("base_url", "unknown")
            slug     = re.sub(r"[^\w]", "_",
                              base_url.split("//")[-1])[:40].strip("_")
            name     = f"ddd_{ts}_{slug}.html"
            path     = os.path.join(self._reports_dir, name)
            meta = {
                "id":           f"ddd_{ts}_{slug}",
                "timestamp":    ts_display,
                "base_url":     base_url,
                "search_terms": search_terms,
                "scan_data":    [site_data],
                "summary": {
                    "total_sites":   1,
                    "total_pages":   site_data["pages"],
                    "total_matches": len(site_data["results"]),
                },
            }
            try:
                html = build_html_report([site_data], search_terms, meta=meta)
                with open(path, "w", encoding="utf-8") as f:
                    f.write(html)
                self._log_write(f"Report saved: {name}", "info")
            except Exception as ex:
                self._log_write(f"Save failed ({base_url}): {ex}", "error")


# ── Entry point ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()
