"""Write the output Excel, and later update it with HR's manual decisions."""
import datetime as dt, json, os
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import rules
from settings import app_dir

STATUS_COL, REASON_COL = "Status", "Reason for Rejection / Remarks"
FILL = {"Approved": "C6EFCE", "Rejected": "FFC7CE", "Hold - Manual Review": "FFEB9C"}
HDR, HFONT = PatternFill("solid", fgColor="1F3864"), Font(bold=True, color="FFFFFF")
STATE = "last_run.json"


def _uri(p):
    return "file:///" + os.path.abspath(p).replace("\\", "/").lstrip("/")


def _headers(ws):
    return {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}


def _id(v):
    return "".join(ch for ch in str(v or "") if ch.isdigit())


def _paint(ws, row, col, status, remark):
    ws.cell(row, col, status).fill = PatternFill("solid", fgColor=FILL[status])
    ws.cell(row, col + 1, remark).alignment = Alignment(wrap_text=True, vertical="top")


def _new_sheet(wb, title, cols, widths):
    name, n = title, 2
    while name in wb.sheetnames:
        name, n = f"{title} {n}", n + 1
    ws = wb.create_sheet(name)
    ws.append(cols)
    for i, c in enumerate(cols, 1):
        ws.cell(1, i).fill, ws.cell(1, i).font = HDR, HFONT
        ws.column_dimensions[get_column_letter(i)].width = widths.get(c, 14)
    ws.freeze_panes = "A2"
    return ws


def write(run, out_path):
    from engine import emp_key, to_date
    wb = load_workbook(run.excel, keep_vba=run.excel.lower().endswith(".xlsm"))
    first = wb.worksheets[0]
    # second sheet: use it if it already lists the claims, otherwise make it as a copy of the first
    ws = wb.worksheets[1] if len(wb.worksheets) > 1 else None
    if ws is None or not {"Employee Code", "Claim Date"} <= set(_headers(ws)):
        ws = wb.copy_worksheet(first)
        ws.title = "Checked Claims"
        ws.freeze_panes = first.freeze_panes
        wb.move_sheet(ws, 1 - wb.index(ws))
    head = _headers(ws)
    last = max(head.values())
    # a sheet this tool already checked gets its two columns refreshed, not added twice
    col = last - 1 if ws.cell(1, last).value == REASON_COL and ws.cell(1, last - 1).value == STATUS_COL else last + 1
    for i, t in enumerate((STATUS_COL, REASON_COL)):
        c, ref = ws.cell(1, col + i, t), ws.cell(1, 1)
        c.font, c.fill, c.border, c.alignment = copy(ref.font), copy(ref.fill), copy(ref.border), copy(ref.alignment)
    ws.column_dimensions[get_column_letter(col)].width = 22
    ws.column_dimensions[get_column_letter(col + 1)].width = 80

    by_id, by_day = {}, {}
    for c in run.claims:
        if _id(c["r"].get("Expense ID")):
            by_id[_id(c["r"]["Expense ID"])] = c
        by_day.setdefault((c["emp"], c["day"]), []).append(c)
    for row in range(2, ws.max_row + 1):
        code = ws.cell(row, head["Employee Code"]).value
        if code is None:
            continue
        c = by_id.get(_id(ws.cell(row, head["Expense ID"]).value)) if "Expense ID" in head else None
        if c is None:
            d = to_date(ws.cell(row, head["Claim Date"]).value)
            c = (by_day.get((emp_key(code), d.isoformat() if d else "")) or [None])[0]
        if c is not None:
            c["out_row"] = row
            _paint(ws, row, col, c["status"], c["remark"])

    bs = _new_sheet(wb, "Bills Read", ["Employee", "Claim Date", "Head", "File", "Shop", "Bill No", "Bill Date", "Total", "Items", "Type",
                                       "Handwritten", "Readable", "Confidence", "Read By", "Error"],
                    {"File": 22, "Shop": 28, "Items": 34, "Read By": 20, "Error": 40})
    for b in sorted(run.bills, key=lambda x: (x["emp"], x["date"], x["cat"], x["path"])):
        bs.append([b["emp"], b["date"], b["cat"], os.path.basename(b["path"]), b.get("vendor_name"), b.get("invoice_no"), b.get("bill_date"),
                   b.get("total_amount"), b.get("items"), b.get("doc_type"), "Yes" if b.get("handwritten") else "", b.get("readable"),
                   b.get("confidence"), b.get("_model"), b.get("_error")])
        c = bs.cell(bs.max_row, 4)
        c.hyperlink, c.style = _uri(b["path"]), "Hyperlink"

    u, s = run.api.usage, run.s
    sm = _new_sheet(wb, "Run Summary", ["Item", "Value"], {"Item": 34, "Value": 80})
    for k, v in [("Run time", dt.datetime.now().strftime("%d-%b-%Y %H:%M")), ("Minutes taken", round(run.seconds / 60, 1)),
                 ("Claims", len(run.claims))] + [(k, run.counts[k]) for k in FILL] + [
                 ("Bills read", len(run.bills)), ("Claude API calls", u["calls"]), ("Answers reused (free)", u["cached"]),
                 ("Input tokens", u["input_tokens"]), ("Output tokens", u["output_tokens"]),
                 ("Estimated cost (Rs)", round(u["usd"] * s["usd_inr"], 2)),
                 ("Bill folders with no claim", ", ".join(f"{e} {d}" for e, d in run.unmatched) or "none"),
                 ("Rules used", rules.describe(run.r))]:
        sm.append([k, v])
        sm.cell(sm.max_row, 2).alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
    wb.active = wb.index(ws)
    for x in wb.worksheets:
        x.sheet_view.tabSelected = x is ws
    wb.save(out_path)

    # everything the Hold window needs, so it also works after the tool is closed and reopened
    state = {"out": out_path, "sheet": ws.title, "col": col, "holds": [{
        "row": c.get("out_row"), "emp": c["emp"], "day": c["day"], "name": c["name"], "why": c["hold"], "km_extra": c.get("km_extra"),
        "id": str(c["r"].get("Expense ID") or ""), "claim_remark": str(c["r"].get("Remark") or ""),
        "mode": str(c["r"].get("Mode of Travel") or ""), "km": [str(c["r"].get("Manual KM")), str(c["r"].get("Total KM"))],
        "total": str(c["r"].get("Total Claim") or ""), "done": None,
        "heads": [f"{h['label']}: claimed Rs {h['need']:g}" + (f", bills Rs {h['total']:g}" if "total" in h else "") for h in c["heads"].values()],
        "bills": [{"path": b["path"], "head": h["label"],
                   "read": f"{b.get('vendor_name') or 'Shop not read'} | {b.get('bill_date') or 'no date'} | Rs {b.get('total_amount') or 0:g} | {b.get('items') or ''}"}
                  for h in c["heads"].values() for b in h["bills"]]}
        for c in run.claims if c["status"].startswith("Hold")]}
    save_state(state)


def load_state():
    try:
        with open(os.path.join(app_dir(), STATE), encoding="utf-8") as f:
            st = json.load(f)
        return st if os.path.exists(st["out"]) else None
    except (OSError, ValueError, KeyError):
        return None


def save_state(st):
    p = os.path.join(app_dir(), STATE)
    with open(p + ".tmp", "w", encoding="utf-8") as f:
        json.dump(st, f)
    os.replace(p + ".tmp", p)


def decide(st, picks, status, note):
    """Write HR's decision for the picked holds into the Excel. Raises PermissionError if it is open in Excel."""
    wb = load_workbook(st["out"], keep_vba=st["out"].lower().endswith(".xlsm"))
    ws = wb[st["sheet"]]
    for h in picks:
        if h["row"]:
            _paint(ws, h["row"], st["col"], status, f"Manual review: {status}" + (f" - {note}" if note else "") + f"\nWas on hold for: {'; '.join(h['why'])}")
    wb.save(st["out"])
    for h in picks:
        h["done"] = status
    save_state(st)
    if status == "Rejected":  # a corrected bill can then be claimed again
        import sqlite3
        db = sqlite3.connect(os.path.join(app_dir(), "history.sqlite"))
        db.executemany("DELETE FROM claimed WHERE emp=? AND day=?", [(h["emp"], h["day"]) for h in picks])
        db.commit()
        db.close()
