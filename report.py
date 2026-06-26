"""
HTML report builder for Digital Due Diligence scan results.
"""

import os
import json
import base64
from datetime import datetime
from collections import defaultdict


def build_html_report(scan_data, search_texts, meta=None):
    """
    scan_data    : list of {base_url, results, errors, pages}
    search_texts : list of terms that were searched
    meta         : optional dict embedded as <script id="ddd-meta"> for later extraction
    """
    total_pages   = sum(d["pages"]       for d in scan_data)
    total_results = sum(len(d["results"]) for d in scan_data)
    all_results   = [r for d in scan_data for r in d["results"]]

    global_found = defaultdict(int)
    for r in all_results:
        for m in r["matches"]:
            global_found[m] += 1
    not_found_global = [t for t in search_texts if t not in global_found]

    def _badges(matches):
        return "".join(f'<span class="badge">{m}</span>' for m in matches)

    site_sections = ""
    for idx, d in enumerate(scan_data, 1):
        base_url = d["base_url"]
        results  = d["results"]
        errors   = d["errors"]
        pages    = d["pages"]

        found_terms = defaultdict(list)
        for r in results:
            for m in r["matches"]:
                found_terms[m].append(r["url"])

        rows = "".join(
            f'<tr><td class="num">{i}</td>'
            f'<td><a href="{r["url"]}" target="_blank">{r["url"]}</a>'
            f'<br><small>{r["title"]}</small></td>'
            f'<td>{_badges(r["matches"])}</td></tr>'
            for i, r in enumerate(results, 1))

        def _result(t):
            if t in found_terms:
                return f"Found on {len(found_terms[t])} page(s)"
            return "Not found"

        summary = "".join(
            f'<tr><td class="{"found" if t in found_terms else "notfound"}">'
            f'{"✔" if t in found_terms else "✘"} {t}</td>'
            f'<td>{_result(t)}</td></tr>'
            for t in search_texts)

        err_html = ""
        if errors:
            items = "".join(
                f"<li>{e['url']} — {e['error']}</li>" for e in errors)
            err_html = (f"<details><summary>Errors ({len(errors)})</summary>"
                        f"<ul>{items}</ul></details>")

        not_found_site = [t for t in search_texts if t not in found_terms]
        site_sections += f"""
<div class="site-block">
  <div class="site-header">
    <span class="site-num">Site {idx}</span>
    <a href="{base_url}" target="_blank">{base_url}</a>
  </div>
  <div class="site-stats">
    <span class="ss blue">{pages} pages scanned</span>
    <span class="ss green">{len(results)} pages matched</span>
    <span class="ss red">{len(not_found_site)} terms not found</span>
  </div>
  <h3>Term Summary</h3>
  <table><thead><tr><th>Term</th><th>Result</th></tr></thead>
  <tbody>{summary}</tbody></table>
  <h3>Matched Pages ({len(results)})</h3>
  <table><thead><tr>
    <th class="green-hdr">#</th>
    <th class="green-hdr">URL / Page Title</th>
    <th class="green-hdr">Matched Terms</th>
  </tr></thead>
  <tbody>{rows if results
          else '<tr><td colspan="3" class="none">No pages matched.</td></tr>'}
  </tbody></table>
  {err_html}
</div>"""

    _logo_b64  = ""
    _logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                              "first_citizens_bank_logo.png")
    if os.path.isfile(_logo_path):
        with open(_logo_path, "rb") as _f:
            _logo_b64 = base64.b64encode(_f.read()).decode()
    _logo_html = (
        f'<img src="data:image/png;base64,{_logo_b64}" '
        f'style="height:36px;vertical-align:middle;margin-right:14px" alt="FCB">'
        if _logo_b64 else
        '<span style="font-weight:700;font-size:1rem;color:#fff;'
        'margin-right:14px">First Citizens Bank</span>')

    ts     = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    n_sites = len(scan_data)

    _meta_script = (
        f'<script id="ddd-meta" type="application/json">'
        f'{json.dumps(meta, ensure_ascii=False)}</script>\n'
        if meta else "")

    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<title>Digital Due Diligence Report</title>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;background:#F0F4F1;color:#1A2B1F;padding:0}}
.page-header{{background:#1B5433;border-top:4px solid #C49A2A;padding:18px 28px 14px}}
.page-header h1{{font-size:1.4rem;color:#fff;font-weight:700;letter-spacing:.01em}}
.page-content{{padding:24px 28px}}
.meta{{color:#5F7068;font-size:.85rem;margin-bottom:24px}}
.cards{{display:flex;gap:16px;flex-wrap:wrap;margin-bottom:28px}}
.card{{background:#fff;border-radius:8px;padding:16px 24px;box-shadow:0 1px 4px rgba(0,0,0,.08);min-width:130px;border-left:3px solid #003087}}
.card.green{{border-left-color:#1B5433}}.card.red{{border-left-color:#C8102E}}
.card .n{{font-size:2rem;font-weight:700;color:#003087}}.card.green .n{{color:#1B5433}}.card.red .n{{color:#C8102E}}
.card .l{{font-size:.8rem;color:#5F7068;margin-top:2px}}
.site-block{{background:#fff;border-radius:8px;box-shadow:0 1px 4px rgba(0,0,0,.08);margin-bottom:32px;overflow:hidden}}
.site-header{{background:#F8FAFA;border-bottom:1px solid #E0EBE4;padding:12px 18px;display:flex;align-items:center;gap:12px}}
.site-num{{background:#003087;color:#fff;font-size:.72rem;font-weight:700;padding:2px 8px;border-radius:3px;white-space:nowrap}}
.site-header a{{color:#003087;font-weight:600;font-size:.95rem;text-decoration:none}}
.site-header a:hover{{text-decoration:underline}}
.site-stats{{display:flex;gap:10px;padding:10px 18px;background:#F0F4F1;flex-wrap:wrap}}
.ss{{font-size:.78rem;font-weight:600;padding:3px 10px;border-radius:3px}}
.ss.blue{{background:#DBEAFE;color:#003087}}.ss.green{{background:#D4EAD8;color:#1B5433}}.ss.red{{background:#FDECEA;color:#C8102E}}
h2{{font-size:1.05rem;margin-bottom:12px;color:#003087;font-weight:600}}
h3{{font-size:.9rem;margin:16px 18px 8px;color:#003087;font-weight:600;text-transform:uppercase;letter-spacing:.04em}}
table{{width:100%;border-collapse:collapse;margin-bottom:0}}
.site-block table{{margin:0 0 0 0}}
th{{background:#003087;color:#fff;padding:9px 14px;text-align:left;font-size:.82rem}}
th.green-hdr{{background:#1B5433}}
td{{padding:9px 14px;border-bottom:1px solid #E8F0EA;font-size:.855rem;vertical-align:top}}
tr:last-child td{{border-bottom:none}}tr:hover td{{background:#F5FAF6}}.num{{color:#999;width:36px}}
a{{color:#003087;text-decoration:none;font-weight:500}}small{{color:#888}}
.badge{{display:inline-block;background:#D4EAD8;color:#1B5433;border-radius:3px;padding:2px 7px;font-size:.72rem;margin:2px 2px 0 0;font-weight:500}}
.found{{color:#1B5433;font-weight:600;padding:6px 14px}}.notfound{{color:#C8102E;font-weight:600;padding:6px 14px}}
.none{{color:#888;font-style:italic;padding:14px 18px}}
details{{margin:12px 18px 16px;background:#FFF8F8;border-radius:6px;padding:10px 14px}}
details summary{{cursor:pointer;font-weight:600;color:#C8102E;font-size:.85rem}}
details ul{{margin-top:6px;padding-left:18px;font-size:.78rem;color:#555}}
</style></head><body>
{_meta_script}<div class="page-header">
  <div style="display:flex;align-items:center;margin-bottom:6px">
    {_logo_html}
    <span style="font-size:.75rem;color:#A8CABB;text-transform:uppercase;letter-spacing:.08em">First Citizens Bank</span>
  </div>
  <h1>Digital Due Diligence Report</h1>
</div>
<div class="page-content">
<p class="meta">Generated: {ts} &nbsp;|&nbsp; {n_sites} website(s) &nbsp;|&nbsp; {len(search_texts)} search term(s)</p>
<div class="cards">
  <div class="card"><div class="n">{n_sites}</div><div class="l">Websites scanned</div></div>
  <div class="card"><div class="n">{total_pages}</div><div class="l">Total pages scanned</div></div>
  <div class="card green"><div class="n">{total_results}</div><div class="l">Pages with matches</div></div>
  <div class="card red"><div class="n">{len(not_found_global)}</div><div class="l">Terms not found anywhere</div></div>
</div>
<h2>Results by Website</h2>
{site_sections}
</div></body></html>"""
