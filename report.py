"""Write the output Excel."""
import os, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from settings import CATEGORIES

FILL = {"OK": "C6EFCE", "REVIEW": "FFEB9C", "MISMATCH": "FFC7CE"}
HDR = PatternFill("solid", fgColor="1F3864")
HFONT = Font(bold=True, color="FFFFFF")


def _uri(p):
    p = os.path.abspath(p).replace("\\", "/")
    return "file:///" + p.lstrip("/")


def _header(ws, cols, widths=None):
    ws.append(cols)
    for i, c in enumerate(cols, 1):
        cell = ws.cell(1, i)
        cell.fill, cell.font = HDR, HFONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(c, max(10, min(28, len(str(c)) + 2)))
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 32


def write(run, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Claims"
    df = run.df
    orig = [c for c in df.columns if not c.startswith("_")]
    extra = ["Check Status", "Suggested Approved", "Reduction", "Issues", "Warnings", "Notes"]
    catcols = []
    for cat, cfg in CATEGORIES.items():
        catcols += [f"{cfg['label']} - Claimed", f"{cfg['label']} - Bills ₹", f"{cfg['label']} - # Bills"]
    cols = extra + orig + catcols + ["Bill Folder"]
    _header(ws, cols, {"Issues": 60, "Warnings": 50, "Notes": 40, "Remark": 40, "Employee Name": 20})
    counts = {"OK": 0, "REVIEW": 0, "MISMATCH": 0}
    for r in df.to_dict("records"):
        res = run.results[r["_key"]]
        counts[res["status"]] += 1
        line = [res["status"], res["approved"], round(res["reduction"], 2),
                "\n".join(dict.fromkeys(res["errors"])), "\n".join(dict.fromkeys(res["warnings"])),
                "\n".join(dict.fromkeys(res["info"]))]
        line += [r.get(c) for c in orig]
        for cat in CATEGORIES:
            v = res["cats"].get(cat)
            line += [v["claimed"], v["bills"], v["n"]] if v else [None, None, None]
        emp, date = r["_key"].split("|")
        folder = None
        for (k, cat), bl in run.by_folder.items():
            if k == r["_key"] and bl:
                folder = os.path.dirname(os.path.dirname(bl[0]["path"]))
                break
        line.append("Open" if folder else "")
        ws.append(line)
        row = ws.max_row
        ws.cell(row, 1).fill = PatternFill("solid", fgColor=FILL[res["status"]])
        for ci in (4, 5, 6):
            ws.cell(row, ci).alignment = Alignment(wrap_text=True, vertical="top")
        if folder:
            c = ws.cell(row, len(cols))
            c.hyperlink, c.style = _uri(folder), "Hyperlink"
    ws.auto_filter.ref = ws.dimensions

    # Bills sheet
    wb2 = wb.create_sheet("Bills")
    bcols = ["Employee", "Folder Date", "Category", "File", "Result", "Issues", "Vendor", "GSTIN", "Invoice No",
             "Bill Date", "Time", "Taxable", "CGST", "SGST", "IGST", "Total", "Doc Type", "Handwritten",
             "Legibility", "Confidence", "Read By", "Items", "AI Notes"]
    _header(wb2, bcols, {"Issues": 50, "Vendor": 24, "Items": 30, "AI Notes": 30, "File": 18})
    for b in sorted(run.bills, key=lambda x: (x["emp"], x["date"], x["cat"], x["path"])):
        issues = b.get("_errors", []) + b.get("_warnings", [])
        result = "ERROR" if b.get("_errors") else ("CHECK" if b.get("_warnings") else "OK")
        wb2.append([b["emp"], b["date"], b["cat"], os.path.basename(b["path"]), result, "\n".join(issues),
                    b.get("vendor_name"), b.get("vendor_gstin"), b.get("invoice_no"), b.get("bill_date"),
                    b.get("bill_time"), b.get("taxable_value"), b.get("cgst"), b.get("sgst"), b.get("igst"),
                    b.get("total_amount"), b.get("doc_type"), b.get("handwritten"), b.get("legibility"),
                    b.get("confidence"), b.get("_model"), b.get("items_summary"), b.get("notes")])
        row = wb2.max_row
        c = wb2.cell(row, 4)
        c.hyperlink, c.style = _uri(b["path"]), "Hyperlink"
        wb2.cell(row, 5).fill = PatternFill("solid", fgColor={"OK": FILL["OK"], "CHECK": FILL["REVIEW"], "ERROR": FILL["MISMATCH"]}[result])
        wb2.cell(row, 6).alignment = Alignment(wrap_text=True, vertical="top")
    wb2.auto_filter.ref = wb2.dimensions

    # Unmatched
    ws3 = wb.create_sheet("Folders without claim")
    _header(ws3, ["Employee", "Date", "Categories", "# Images", "Folder"], {"Folder": 18, "Categories": 40})
    for k in run.unmatched_folders:
        emp, date = k.split("|")
        cats = [(c, bl) for (kk, c), bl in run.by_folder.items() if kk == k]
        n = sum(len(bl) for _, bl in cats)
        ws3.append([emp, date, ", ".join(c for c, _ in cats), n, "Open"])
        if cats:
            c = ws3.cell(ws3.max_row, 5)
            c.hyperlink, c.style = _uri(os.path.dirname(os.path.dirname(cats[0][1][0]["path"]))), "Hyperlink"

    # Summary
    ws4 = wb.create_sheet("Summary", 0)
    u = run.ex.usage
    s = run.s
    total_claim = sum(float(r.get("Total Claim") or 0) for r in df.to_dict("records"))
    total_appr = sum(v["approved"] for v in run.results.values())
    info = [
        ("Run time", dt.datetime.now().strftime("%d-%b-%Y %H:%M")),
        ("Excel", run.excel), ("Images folder", run.images_dir),
        ("Claims", len(df)), ("OK", counts["OK"]), ("Review", counts["REVIEW"]), ("Mismatch", counts["MISMATCH"]),
        ("Bill images", len(run.bills)), ("Folders without claim", len(run.unmatched_folders)),
        ("Total claimed ₹", round(total_claim, 2)), ("Suggested approved ₹", round(total_appr, 2)),
        ("Suggested reduction ₹", round(total_claim - total_appr, 2)),
        ("AI model", s["model"]), ("Second-read model", s["second_read_model"] if s.get("second_read_on_mismatch") else "off"),
        ("API calls", u["calls"]), ("From cache", u["cached"]),
        ("Input tokens", u["input_tokens"]), ("Output tokens", u["output_tokens"]),
        ("Tolerance", f"₹{s['tolerance_rs']} or {s['tolerance_pct']}%"),
    ]
    ws4.column_dimensions["A"].width = 26
    ws4.column_dimensions["B"].width = 60
    ws4.append(["Expense Bill Check", ""])
    ws4["A1"].font = Font(bold=True, size=14)
    for k, v in info:
        ws4.append([k, v])
        ws4.cell(ws4.max_row, 1).font = Font(bold=True)
    wb.save(out_path)
