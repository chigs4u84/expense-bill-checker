"""Matching + validation engine. run(excel, images_dir, settings, progress_cb) -> output path."""
import os, re, datetime as dt, sqlite3, json, threading
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd

from settings import CATEGORIES, app_dir
from extractor import Extractor, Cache, file_hash, FatalAPIError
import report

IMG_EXT = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".heic"}
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")

# ---------------- GSTIN ----------------
_GST_CHARS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
_GST_RE = re.compile(r"^[0-3][0-9][A-Z]{5}[0-9]{4}[A-Z][0-9A-Z]Z[0-9A-Z]$")


def gstin_valid(g):
    g = (g or "").strip().upper().replace(" ", "")
    if not _GST_RE.match(g):
        return False
    total = 0
    for i, ch in enumerate(g[:14]):
        v = _GST_CHARS.index(ch) * (2 if i % 2 else 1)
        total += v // 36 + v % 36
    return _GST_CHARS[(36 - total % 36) % 36] == g[14]


# ---------------- helpers ----------------
def to_date(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (dt.date, dt.datetime, pd.Timestamp)):
        return pd.Timestamp(v).date()
    s = str(v).strip()
    if not s or s == "-":
        return None
    try:
        return pd.to_datetime(s, dayfirst=not DATE_RE.match(s[:10])).date()
    except Exception:
        return None


def num(v):
    try:
        f = float(v)
        return 0.0 if pd.isna(f) else f
    except Exception:
        return 0.0


def emp_key(code):
    return re.sub(r"[\\/ ]", "_", str(code).strip()).upper()


def scan_images(root):
    """Return list of dicts {path, emp, date, cat} for files laid out as .../EMP/YYYY-MM-DD/CATEGORY/file."""
    out = []
    for dirpath, _, files in os.walk(root):
        parts = os.path.normpath(dirpath).split(os.sep)
        if len(parts) < 3 or not DATE_RE.match(parts[-2]):
            continue
        for fn in files:
            if os.path.splitext(fn)[1].lower() in IMG_EXT and not fn.startswith("."):
                out.append({"path": os.path.join(dirpath, fn), "emp": parts[-3].upper(),
                            "date": parts[-2], "cat": parts[-1]})
    return out


def tol_for(amount, s):
    return max(float(s["tolerance_rs"]), abs(amount) * float(s["tolerance_pct"]) / 100.0)


# ---------------- bill-level checks ----------------
def bill_checks(b, s):
    """Return (errors, warnings) for one bill dict (extracted fields + meta)."""
    e, w = [], []
    if b.get("_error"):
        e.append("Could not read: " + b["_error"][:200])
        return e, w
    if not b.get("is_bill", True):
        e.append("Not a bill")
    total = num(b.get("total_amount"))
    if total <= 0:
        e.append("Amount unreadable")
    if b.get("amount_is_estimate"):
        w.append("Amount is an estimate")
    if b.get("doc_type") == "payment_screenshot" and not s.get("accept_payment_screenshots", True):
        w.append("Only a payment screenshot (UPI), no bill")
    if b.get("doc_type") == "app_screenshot" and not s.get("accept_app_screenshots", True):
        w.append("App screenshot, not an invoice")
    if b.get("legibility") == "low" or num(b.get("confidence")) < 0.6:
        w.append("Low readability")
    if b.get("tampering_suspected"):
        w.append("Possible tampering" + (f": {b.get('tampering_reason')}" if b.get("tampering_reason") else ""))
    g = (b.get("vendor_gstin") or "").strip()
    if g and not gstin_valid(g):
        w.append(f"GSTIN invalid/misread ({g})")
    taxable, cg, sg, ig = (num(b.get(k)) for k in ("taxable_value", "cgst", "sgst", "igst"))
    tax = cg + sg + ig
    if taxable > 0 and tax > 0 and total > 0:
        if abs(taxable + tax - total) > max(2.0, total * 0.01):
            w.append("GST maths doesn't add up")
        if cg and sg and abs(cg - sg) > 0.06:
            w.append("CGST ≠ SGST")
        if ig and (cg or sg):
            w.append("Both IGST and CGST/SGST charged")
    if b.get("composition_dealer") and tax > 0:
        w.append("Composition dealer charging GST")
    # date
    bd = to_date(b.get("bill_date"))
    b["_bill_date"] = bd
    lo, hi = b.get("_date_lo"), b.get("_date_hi")
    if bd is None:
        w.append("Bill date not visible")
    elif lo and hi and not (lo <= bd <= hi):
        msg = f"Bill date {bd:%d-%b-%y} outside claim dates"
        (w if b.get("handwritten") or b.get("doc_type") == "handwritten_bill" else e).append(msg + (" (handwritten, check)" if b.get("handwritten") or b.get("doc_type") == "handwritten_bill" else ""))
    elif bd:
        if s.get("flag_sunday") and bd.weekday() == 6:
            w.append("Sunday bill")
        if bd.isoformat() in set(s.get("holidays") or []):
            w.append("Holiday bill")
    return e, w


def has_gst(b):
    return (gstin_valid(b.get("vendor_gstin")) or bool((b.get("vendor_gstin") or "").strip())) \
        and not b.get("composition_dealer") and (num(b.get("cgst")) + num(b.get("sgst")) + num(b.get("igst"))) > 0


# ---------------- main ----------------
class Run:
    def __init__(self, excel, images_dir, s, progress=None, log=None, stop_flag=None):
        self.excel, self.images_dir, self.s = excel, images_dir, s
        self.progress = progress or (lambda done, total, msg="": None)
        self.log = log or print
        self.stop_flag = stop_flag or threading.Event()
        self.fatal = None

    # ---- step 1: load
    def load(self):
        self.df = pd.read_excel(self.excel)
        need = ["Employee Code", "Claim Date"]
        miss = [c for c in need if c not in self.df.columns]
        if miss:
            raise ValueError(f"Excel is missing column(s): {', '.join(miss)}")
        self.df["_key"] = self.df["Employee Code"].map(emp_key) + "|" + \
            self.df["Claim Date"].map(lambda v: (to_date(v) or dt.date(1900, 1, 1)).isoformat())
        self.bills = scan_images(self.images_dir)
        if not self.bills:
            raise ValueError("No bill images found. Expected folders like EMPCODE/YYYY-MM-DD/category/image.jpg")
        self.log(f"Excel rows: {len(self.df)} | Bill images: {len(self.bills)}")

    # ---- step 2: hash + extract
    def extract(self):
        s = self.s
        cache = Cache(os.path.join(app_dir(), "bill_cache.sqlite"))
        self.ex = Extractor(s["api_key"], cache, int(s["max_image_px"]))
        total = len(self.bills)
        self.progress(0, total, "Reading bills…")
        done = 0

        def work(b):
            if self.stop_flag.is_set():
                return b
            try:
                b["hash"] = file_hash(b["path"])
                b.update(self.ex.extract(b["path"], s["model"], b["hash"]))
            except FatalAPIError as ex:
                self.fatal = str(ex)
                self.stop_flag.set()
                b["_error"] = str(ex)
            except Exception as ex:
                b["_error"] = str(ex)
            return b

        with ThreadPoolExecutor(max_workers=int(s["workers"])) as pool:
            futs = [pool.submit(work, b) for b in self.bills]
            for f in as_completed(futs):
                done += 1
                if done % 5 == 0 or done == total:
                    self.progress(done, total, f"Reading bills… {done}/{total}")
                if self.stop_flag.is_set():
                    break
        if self.fatal:
            raise RuntimeError(self.fatal)
        if self.stop_flag.is_set():
            raise RuntimeError("Stopped by user")
        errs = [b for b in self.bills if b.get("_error")]
        if errs and len(errs) == len(self.bills):
            raise RuntimeError("All bills failed to read. First error: " + errs[0]["_error"])

    def reread(self, bills):
        s = self.s
        if not bills:
            return
        self.log(f"Second read with {s['second_read_model']}: {len(bills)} bills")
        total, done = len(bills), 0

        def work(b):
            try:
                if self.fatal:
                    return
                d = self.ex.extract(b["path"], s["second_read_model"], b.get("hash"), int(s.get("second_read_max_px", 1568)))
            except FatalAPIError as ex:
                self.fatal = str(ex)
                return
            except Exception as ex:
                b["_reread"] = True
                self.log(f"Second read failed for {os.path.basename(b['path'])}: {str(ex)[:150]}")
                return
            if True:
                for k in list(b.keys()):
                    if not k.startswith("_") and k not in ("path", "emp", "date", "cat", "hash"):
                        b.pop(k, None)
                b.pop("_error", None)
                b.update(d)
                b["_reread"] = True

        with ThreadPoolExecutor(max_workers=int(s["workers"])) as pool:
            for _ in as_completed([pool.submit(work, b) for b in bills]):
                done += 1
                self.progress(done, total, f"Second read… {done}/{total}")

    # ---- step 3: validate
    def validate(self):
        s = self.s
        rows = {r["_key"]: r for r in self.df.to_dict("records")}
        by_folder = defaultdict(list)
        for b in self.bills:
            by_folder[(b["emp"] + "|" + b["date"], b["cat"])].append(b)
        folder_keys = {k for k, _ in by_folder}

        # claim date window per row
        for b in self.bills:
            r = rows.get(b["emp"] + "|" + b["date"])
            g = int(s["date_grace_days"])
            if r:
                c = to_date(r.get("Claim Date"))
                f = to_date(r.get("From Date")) or c
                t = to_date(r.get("To Date")) or c
                b["_date_lo"] = (min(f, c) - dt.timedelta(days=g)) if f and c else None
                b["_date_hi"] = (max(t, c) + dt.timedelta(days=g)) if t and c else None
            else:
                d0 = to_date(b["date"])
                b["_date_lo"] = d0 - dt.timedelta(days=g) if d0 else None
                b["_date_hi"] = d0 + dt.timedelta(days=g) if d0 else None

        # duplicates within this run
        seen_hash, seen_inv = {}, {}
        for b in self.bills:
            b["_dup"] = ""
            folder = b["emp"] + "|" + b["date"] + "|" + b["cat"]
            h = b.get("hash")
            if h:
                if h in seen_hash and seen_hash[h] != folder:
                    b["_dup"] = f"Same image as {seen_hash[h].replace('|', ' / ')}"
                elif h in seen_hash:
                    b["_dup"] = "Same image uploaded twice"
                seen_hash.setdefault(h, folder)
            ik = self.inv_key(b)
            if ik and not b["_dup"]:
                if ik in seen_inv and seen_inv[ik] != b["path"]:
                    b["_dup"] = f"Same invoice as {os.path.relpath(seen_inv[ik], self.images_dir)}"
                seen_inv.setdefault(ik, b["path"])
        # duplicates against earlier runs
        self.history_check()

        for b in self.bills:
            e, w = bill_checks(b, s)
            if b["_dup"]:
                e.append("Duplicate: " + b["_dup"])
            b["_errors"], b["_warnings"] = e, w

        # per row
        own = [m.lower() for m in s["own_vehicle_modes"]]
        results = []
        for key, r in rows.items():
            res = {"errors": [], "warnings": [], "info": [], "cats": {}, "reduction": 0.0}
            grade = str(r.get("Grade", "")).strip()
            c = to_date(r.get("Claim Date"))
            f = to_date(r.get("From Date")) or c
            t = to_date(r.get("To Date")) or c
            days = max(1, (t - f).days + 1) if f and t else 1
            for cat, cfg in CATEGORIES.items():
                bl = by_folder.get((key, cat), [])
                good = [b for b in bl if not b["_errors"]]
                bills_sum = round(sum(num(b.get("total_amount")) for b in good), 2)
                unverifiable = 0.0
                if cat == "Local_conv":
                    toll = num(r.get(cfg["toll_col"]))
                    conv = num(r.get(cfg["conv_col"]))
                    modes = [m.strip().lower() for m in str(r.get("Mode of Travel", "")).split("|")]
                    uses_own = any(m in own for m in modes)
                    only_own = all(m in own for m in modes if m)
                    claimed = toll + conv
                    if only_own:
                        unverifiable = conv  # km-based
                    elif uses_own:
                        unverifiable = conv  # mixed: cannot split
                        if conv:
                            res["info"].append("Conveyance partly km-based (mixed modes)")
                    gst_col_amt = 0.0
                elif "cols" in cfg:
                    claimed = sum(num(r.get(x)) for x in cfg["cols"])
                    gst_col_amt = 0.0
                else:
                    gst_col_amt = num(r.get(cfg["gst_col"]))
                    claimed = gst_col_amt + num(r.get(cfg["nongst_col"]))
                need = claimed - unverifiable
                if claimed == 0 and not bl:
                    continue
                label = cfg["label"]
                status, approved = "OK", claimed
                tol = tol_for(need, s)
                for b in bl:
                    for m in b["_errors"]:
                        res["errors"].append(f"{label}: {m}")
                    for m in b["_warnings"]:
                        res["warnings"].append(f"{label}: {m}")
                if claimed == 0 and bl:
                    status = "NOT CLAIMED"
                    res["info"].append(f"{label}: bills uploaded (₹{bills_sum:,.0f}) but nothing claimed")
                elif need > 0 and not bl:
                    status = "NO BILL"
                    res["errors"].append(f"{label}: ₹{need:,.0f} claimed, no bill uploaded")
                    approved = unverifiable
                elif need > 0 and bills_sum < need - tol:
                    status = "SHORT"
                    res["errors"].append(f"{label}: bills ₹{bills_sum:,.0f} < claimed ₹{need:,.0f} (short ₹{need - bills_sum:,.0f})")
                    approved = unverifiable + bills_sum
                elif bills_sum > need + tol and need > 0:
                    res["info"].append(f"{label}: claimed ₹{need:,.0f} is less than bills ₹{bills_sum:,.0f}")
                # GST column check
                if gst_col_amt > 0:
                    gst_bills = sum(num(b.get("total_amount")) for b in good if has_gst(b))
                    if s.get("check_gst_column", True) and gst_col_amt > gst_bills + tol_for(gst_col_amt, s):
                        res["warnings"].append(f"{label}: ₹{gst_col_amt:,.0f} claimed under GST, only ₹{gst_bills:,.0f} of bills carry GST")
                # policy
                limit = num((s["policy"].get(grade) or {}).get(cat, 0))
                if limit > 0 and claimed > limit * days + 0.01:
                    res["warnings"].append(f"{label}: ₹{claimed:,.0f} exceeds {grade} limit ₹{limit * days:,.0f}")
                    approved = min(approved, limit * days)
                approved = max(0.0, min(approved, claimed))
                res["reduction"] += claimed - approved
                res["cats"][cat] = {"claimed": claimed, "bills": bills_sum, "n": len(bl), "status": status}
            if key not in folder_keys and any(v["claimed"] - 0 > 0 for v in res["cats"].values()):
                res["info"].append("No bill folder found for this claim")
            res["status"] = "MISMATCH" if res["errors"] else ("REVIEW" if res["warnings"] else "OK")
            total_claim = num(r.get("Total Claim"))
            res["approved"] = round(max(0.0, total_claim - res["reduction"]), 2)
            results.append((key, res))
        self.results = dict(results)
        self.unmatched_folders = sorted({k for k in folder_keys if k not in rows})
        self.by_folder = by_folder

    def inv_key(self, b):
        inv = re.sub(r"\W", "", str(b.get("invoice_no") or "")).upper()
        if len(inv) < 3 or num(b.get("total_amount")) <= 0:
            return None
        vend = (b.get("vendor_gstin") or "").strip().upper() or re.sub(r"\W", "", str(b.get("vendor_name") or "")).upper()[:12]
        if not vend:
            return None
        return f"{vend}|{inv}|{num(b.get('total_amount')):.0f}"

    def history_check(self):
        self.hist = sqlite3.connect(os.path.join(app_dir(), "history.sqlite"))
        self.hist.execute("CREATE TABLE IF NOT EXISTS seen (hash TEXT, inv TEXT, emp TEXT, date TEXT, file TEXT, run TEXT)")
        self.hist.execute("CREATE INDEX IF NOT EXISTS ih ON seen(hash)")
        self.hist.execute("CREATE INDEX IF NOT EXISTS ii ON seen(inv)")
        current = {(b["emp"], b["date"]) for b in self.bills}
        for b in self.bills:
            if b["_dup"]:
                continue
            rows = self.hist.execute(
                "SELECT emp, date, run FROM seen WHERE hash=? OR (inv IS NOT NULL AND inv=?)",
                (b.get("hash"), self.inv_key(b))).fetchall()
            q = next((r for r in rows if (r[0], r[1]) not in current), None)
            if q:
                b["_dup"] = f"Already claimed earlier by {q[0]} on {q[1]}"

    def save_history(self):
        run = dt.datetime.now().isoformat(timespec="seconds")
        cur = self.hist.cursor()
        for b in self.bills:
            if b.get("hash"):
                cur.execute("DELETE FROM seen WHERE hash=? AND emp=? AND date=?", (b["hash"], b["emp"], b["date"]))
                cur.execute("INSERT INTO seen VALUES (?,?,?,?,?,?)",
                            (b["hash"], self.inv_key(b), b["emp"], b["date"], b["path"], run))
        self.hist.commit()

    # ---- orchestrate
    def go(self, out_path):
        s = self.s
        if not s.get("api_key"):
            raise ValueError("Add your Claude API key in Settings first.")
        self.load()
        self.extract()
        self.validate()
        if s.get("second_read_on_mismatch") and s.get("second_read_model"):
            # re-read only folders where bills fall short of the claim (money at stake)
            todo = []
            for key, res in self.results.items():
                for cat, v in res["cats"].items():
                    if v["status"] == "SHORT":
                        todo += self.by_folder.get((key, cat), [])
            uniq = list({id(b): b for b in todo if not b.get("_reread")}.values())
            if uniq:
                self.reread(uniq)
                if self.fatal:
                    raise RuntimeError(self.fatal)
                self.validate()
        self.progress(1, 1, "Writing report…")
        report.write(self, out_path)
        self.save_history()
        u = self.ex.usage
        self.log(f"Done. API calls: {u['calls']}, cached: {u['cached']}, tokens in/out: {u['input_tokens']}/{u['output_tokens']}")
        return out_path
