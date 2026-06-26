"""
ComparisonWindow — side-by-side diff view for two saved scan reports.
"""

import tkinter as tk
from tkinter import ttk

from constants import (
    ACCENT, ACCENT2, BG, BLUE, CARD_BG, FG,
    FONT_S, MUTED, RED, SUCCESS,
)


class ComparisonWindow(tk.Toplevel):
    def __init__(self, parent, da, db):
        super().__init__(parent)
        self.title("Report Comparison")
        self.configure(bg=BG)
        self.geometry("860x680")
        self.minsize(760, 500)

        tk.Frame(self, bg=ACCENT2, height=4).pack(fill="x")
        hdr = tk.Frame(self, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="  Report Comparison",
                 bg=ACCENT, fg="white",
                 font=("Segoe UI", 11, "bold"), pady=9).pack(side="left")

        outer = tk.Frame(self, bg=BG)
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=BG, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        body = tk.Frame(canvas, bg=BG)
        cw = canvas.create_window((0, 0), window=body, anchor="nw")
        body.bind("<Configure>",
                  lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
                    lambda e: canvas.itemconfig(cw, width=e.width))

        def _on_scroll(event):
            try:
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass

        canvas.bind_all("<MouseWheel>", _on_scroll)
        self.bind("<Destroy>", lambda e: canvas.unbind_all("<MouseWheel>")
                  if e.widget is self else None)

        pad = dict(padx=20)
        self._build_overview(body, da, db, pad)
        self._build_terms(body, da, db, pad)
        self._build_url_changes(body, da, db, pad)
        tk.Frame(body, bg=BG, height=20).pack()

    # ── UI helpers ────────────────────────────────────────────────────────────

    def _card(self, parent):
        return tk.Frame(parent, bg=CARD_BG, relief="flat",
                        highlightbackground="#B8CCBE", highlightthickness=1)

    def _section(self, parent, title):
        frm = tk.Frame(parent, bg=BG)
        frm.pack(fill="x", padx=20, pady=(14, 4))
        tk.Label(frm, text=title.upper(), bg=BG, fg=BLUE,
                 font=("Segoe UI", 8, "bold"), anchor="w").pack(side="left")
        tk.Frame(frm, bg="#B8CCBE", height=1).pack(
            side="left", fill="x", expand=True, padx=(10, 0), pady=6)

    @staticmethod
    def _found_in(report, term):
        for site in report.get("scan_data", []):
            for r in site.get("results", []):
                if term in r.get("matches", []):
                    return True
        return False

    # ── Overview section ──────────────────────────────────────────────────────

    def _build_overview(self, body, da, db, pad):
        self._section(body, "Overview")
        sa, sb = da.get("summary", {}), db.get("summary", {})
        ov_card = self._card(body)
        ov_card.pack(fill="x", **pad, pady=(0, 14))
        ov = tk.Frame(ov_card, bg=CARD_BG)
        ov.pack(fill="x", padx=14, pady=10)

        headers = [
            "Metric",
            f"A  · {da.get('timestamp', '—')}",
            f"B  · {db.get('timestamp', '—')}",
            "Change",
        ]
        for c, h in enumerate(headers):
            tk.Label(ov, text=h,
                     bg=BLUE if c > 0 else "#E8F0EA",
                     fg="white" if c > 0 else FG,
                     font=("Segoe UI", 8, "bold"),
                     padx=10, pady=5, relief="flat",
                     anchor="w" if c == 0 else "center").grid(
                row=0, column=c, sticky="ew", padx=1, pady=1)
            ov.columnconfigure(c, weight=1 if c > 0 else 2)

        metrics = [
            ("Sites scanned",  sa.get("total_sites",   0), sb.get("total_sites",   0)),
            ("Pages scanned",  sa.get("total_pages",   0), sb.get("total_pages",   0)),
            ("Pages matched",  sa.get("total_matches", 0), sb.get("total_matches", 0)),
            ("Terms searched", len(da.get("search_terms", [])),
                               len(db.get("search_terms", []))),
        ]
        for r, (label, va, vb) in enumerate(metrics, 1):
            diff  = vb - va if isinstance(va, int) and isinstance(vb, int) else None
            arrow = ("" if diff is None else
                     (f"↑ +{diff}" if diff > 0 else (f"↓ {diff}" if diff < 0 else "—")))
            color = SUCCESS if diff and diff > 0 else (RED if diff and diff < 0 else MUTED)
            bg    = "#F8FBFA" if r % 2 else CARD_BG
            for c, (val, anch) in enumerate(
                    [(label, "w"), (va, "center"), (vb, "center"), (arrow, "center")]):
                tk.Label(ov, text=str(val), bg=bg,
                         fg=color if c == 3 else FG,
                         font=FONT_S if c < 3 else ("Segoe UI", 9, "bold"),
                         padx=10, pady=5, anchor=anch).grid(
                    row=r, column=c, sticky="ew", padx=1, pady=1)

    # ── Term status section ───────────────────────────────────────────────────

    def _build_terms(self, body, da, db, pad):
        self._section(body, "Term Status Changes")
        all_terms = sorted(
            set(da.get("search_terms", [])) | set(db.get("search_terms", [])))

        t_card = self._card(body)
        t_card.pack(fill="x", **pad, pady=(0, 14))
        tbl = tk.Frame(t_card, bg=CARD_BG)
        tbl.pack(fill="x", padx=14, pady=10)

        for c, (h, w) in enumerate([("Term", 3), ("Report A", 1),
                                     ("Report B", 1), ("Change", 1)]):
            tk.Label(tbl, text=h,
                     bg=BLUE, fg="white",
                     font=("Segoe UI", 8, "bold"),
                     padx=10, pady=5, anchor="w").grid(
                row=0, column=c, sticky="ew", padx=1, pady=1)
            tbl.columnconfigure(c, weight=w)

        for r, term in enumerate(all_terms, 1):
            fa = self._found_in(da, term)
            fb = self._found_in(db, term)
            if not fa and fb:
                change, chg_fg = "New Finding",      SUCCESS
            elif fa and not fb:
                change, chg_fg = "No Longer Found",  RED
            elif fa and fb:
                change, chg_fg = "No Change",        MUTED
            else:
                change, chg_fg = "Not Found (both)", MUTED
            bg = "#F8FBFA" if r % 2 else CARD_BG
            row_vals = [
                (term,                                             FG,                  "w"),
                ("✔ Found" if fa else "✘ Not Found", SUCCESS if fa else RED, "center"),
                ("✔ Found" if fb else "✘ Not Found", SUCCESS if fb else RED, "center"),
                (change,                                           chg_fg,           "center"),
            ]
            for c, (val, fg_, anch) in enumerate(row_vals):
                tk.Label(tbl, text=val, bg=bg, fg=fg_,
                         font=FONT_S, padx=10, pady=5, anchor=anch).grid(
                    row=r, column=c, sticky="ew", padx=1, pady=1)

    # ── URL changes section ───────────────────────────────────────────────────

    def _build_url_changes(self, body, da, db, pad):
        self._section(body, "Matched URL Changes per Website")
        sites_a = {s["base_url"]: s for s in da.get("scan_data", [])}
        sites_b = {s["base_url"]: s for s in db.get("scan_data", [])}
        common_sites = sorted(set(sites_a) & set(sites_b))
        only_in_a    = sorted(set(sites_a) - set(sites_b))
        only_in_b    = sorted(set(sites_b) - set(sites_a))

        for base_url in common_sites:
            urls_a = {r["url"] for r in sites_a[base_url].get("results", [])}
            urls_b = {r["url"] for r in sites_b[base_url].get("results", [])}
            gained = sorted(urls_b - urls_a)
            lost   = sorted(urls_a - urls_b)
            kept   = len(urls_a & urls_b)

            s_card = self._card(body)
            s_card.pack(fill="x", **pad, pady=(0, 10))
            sh = tk.Frame(s_card, bg="#F0F4F1")
            sh.pack(fill="x")
            tk.Label(sh, text=base_url,
                     bg="#F0F4F1", fg=BLUE,
                     font=("Segoe UI", 9, "bold"),
                     padx=12, pady=7, anchor="w").pack(side="left")
            for lbl, val, clr in [
                (f"{kept} unchanged",   kept,          MUTED),
                (f"+{len(gained)} new", len(gained),   SUCCESS),
                (f"-{len(lost)} lost",  len(lost),     RED),
            ]:
                tk.Label(sh, text=lbl, bg="#F0F4F1", fg=clr,
                         font=("Segoe UI", 8, "bold"), padx=10).pack(side="right")

            si = tk.Frame(s_card, bg=CARD_BG)
            si.pack(fill="x", padx=12, pady=8)
            if not gained and not lost:
                tk.Label(si, text="No URL changes for this site.",
                         bg=CARD_BG, fg=MUTED, font=FONT_S).pack(anchor="w")
            else:
                for url in gained:
                    tk.Label(si, text=f"  ＋  {url}",
                             bg=CARD_BG, fg=SUCCESS,
                             font=("Segoe UI", 8), anchor="w").pack(fill="x")
                for url in lost:
                    tk.Label(si, text=f"  －  {url}",
                             bg=CARD_BG, fg=RED,
                             font=("Segoe UI", 8), anchor="w").pack(fill="x")

        for base_url, label, clr in (
                [(u, "Only in Report A", MUTED) for u in only_in_a] +
                [(u, "Only in Report B", MUTED) for u in only_in_b]):
            s_card = self._card(body)
            s_card.pack(fill="x", **pad, pady=(0, 6))
            sh = tk.Frame(s_card, bg="#F0F4F1")
            sh.pack(fill="x")
            tk.Label(sh, text=base_url, bg="#F0F4F1", fg=BLUE,
                     font=("Segoe UI", 9, "bold"),
                     padx=12, pady=7, anchor="w").pack(side="left")
            tk.Label(sh, text=label, bg="#F0F4F1", fg=clr,
                     font=("Segoe UI", 8, "bold"), padx=10).pack(side="right")

        if not common_sites and not only_in_a and not only_in_b:
            note_card = self._card(body)
            note_card.pack(fill="x", **pad, pady=(0, 10))
            tk.Label(note_card,
                     text="No website data available for URL comparison.",
                     bg=CARD_BG, fg=MUTED, font=FONT_S,
                     padx=14, pady=10).pack(anchor="w")
