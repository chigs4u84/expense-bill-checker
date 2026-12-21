"""Claude API client (retries, limits, usage) and the bill reader built on it. Results are cached on disk."""
import base64, datetime as dt, hashlib, io, json, os, random, sqlite3, threading, time
import requests
from PIL import Image, ImageOps

API_URL = "https://api.anthropic.com/v1/messages"
# USD per million tokens (input, output). Estimates only: check console.anthropic.com for the real bill.
PRICES = {"claude-haiku-5-5": (0.10, 0.50), "claude-sonnet-5-5": (2.0, 10.0), "claude-opus-5-5": (4.0, 20.0)}


class FatalAPIError(RuntimeError):
    """Problem that affects every bill (no credit, bad key): stop the run."""


class Stopped(RuntimeError):
    pass


class Cache:
    """Every paid answer is stored here as soon as it arrives, so a stopped run resumes where it left off."""

    def __init__(self, path):
        self.lock = threading.Lock()
        self.db = sqlite3.connect(path, check_same_thread=False)
        self.db.execute("CREATE TABLE IF NOT EXISTS answers (k TEXT PRIMARY KEY, data TEXT)")
        self.db.commit()

    def get(self, k):
        with self.lock:
            r = self.db.execute("SELECT data FROM answers WHERE k=?", (k,)).fetchone()
        return json.loads(r[0]) if r else None

    def put(self, k, data):
        with self.lock:
            self.db.execute("INSERT OR REPLACE INTO answers VALUES (?,?)", (k, json.dumps(data)))
            self.db.commit()


class ClaudeAPI:
    def __init__(self, key, stop=None, log=None, url=API_URL):
        self.key, self.url = key, url
        self.stop = stop or threading.Event()
        self.log = log or (lambda m: None)
        self.lock = threading.Lock()
        self.usage = {"calls": 0, "cached": 0, "input_tokens": 0, "output_tokens": 0, "usd": 0.0, "limit_waits": 0}
        self.pause_until = 0.0
        self.session = requests.Session()
        self.session.mount("https://", requests.adapters.HTTPAdapter(pool_maxsize=40))

    def _wait(self, seconds):
        if self.stop.wait(max(0, seconds)):
            raise Stopped("Stopped")

    def _count(self, model, u):
        """Counts every answered call, including ones that are retried: they are billed too."""
        i, o = u.get("input_tokens", 0) or 0, u.get("output_tokens", 0) or 0
        pi, po = PRICES.get(model, (4.0, 20.0))
        with self.lock:
            self.usage["calls"] += 1
            self.usage["input_tokens"] += i
            self.usage["output_tokens"] += o
            self.usage["usd"] += (i * pi + o * po) / 1e6

    def _limited(self, wait):
        """One bill hitting the limit pauses all of them, instead of each one hammering the API."""
        with self.lock:
            now = time.time()
            fresh = self.pause_until <= now
            self.pause_until = max(self.pause_until, now + wait)
            self.usage["limit_waits"] += fresh
        if fresh:
            self.log(f"Claude API is limiting speed: waiting {wait:.0f}s (this is your account's rate limit)")

    def call(self, model, content, schema, max_tokens=4000, effort="low"):
        headers = {"x-api-key": self.key, "anthropic-version": "2023-06-01", "content-type": "application/json"}
        limited = failed = 0
        while True:
            if self.stop.is_set():
                raise Stopped("Stopped")
            pause = self.pause_until - time.time()
            if pause > 0:
                self._wait(pause + random.random())
            # Thinking counts towards max_tokens, so leave room for it: too low a cap returns no answer at all.
            body = {"model": model, "max_tokens": max_tokens, "messages": [{"role": "user", "content": content}],
                    "output_config": {"effort": effort, "format": {"type": "json_schema", "schema": schema}}}
            try:
                r = self.session.post(self.url, headers=headers, json=body, timeout=(10, 90))
            except requests.RequestException as e:
                failed += 1
                if failed >= 3:
                    raise RuntimeError(f"No connection to Claude API ({type(e).__name__})")
                self._wait(2 * failed)
                continue
            if r.status_code == 429:
                limited += 1
                if limited > 8:
                    raise RuntimeError("Claude API rate limit: still limited after 8 waits")
                try:
                    wait = float(r.headers.get("retry-after", ""))
                except ValueError:
                    wait = min(30, 2 ** limited)
                self._limited(min(max(wait, 1), 60))
                continue
            if r.status_code >= 500:
                failed += 1
                if failed >= 4:
                    raise RuntimeError(f"Claude API error {r.status_code}")
                self._wait(2 ** failed + random.random())
                continue
            text = r.text.lower()
            if r.status_code == 400 and ("credit balance" in text or "usage limit" in text):
                raise FatalAPIError("Claude API credit or spending limit reached. Top up at console.anthropic.com, "
                                    "then press Resume (bills already read are saved).")
            if r.status_code in (401, 403):
                raise FatalAPIError("Claude API key rejected. Check the key in Settings.")
            if r.status_code == 404:
                raise FatalAPIError(f"Claude model '{model}' not found. Check the model in Settings.")
            if r.status_code != 200:
                raise RuntimeError(f"API error {r.status_code}: {r.text[:300]}")
            j = r.json()
            self._count(model, j.get("usage") or {})
            if j.get("stop_reason") == "max_tokens" and max_tokens < 16000:
                max_tokens = 16000
                continue
            if j.get("stop_reason") in ("refusal", "max_tokens"):
                raise RuntimeError(f"Claude gave no answer ({j['stop_reason']})")
            try:
                return json.loads(next(c["text"] for c in j["content"] if c.get("type") == "text"))
            except (StopIteration, ValueError):
                failed += 1
                if failed >= 2:
                    raise RuntimeError("Claude returned an incomplete answer")


# ---------------- bill reading ----------------
READ_VERSION = "r3"  # change when PROMPT or SCHEMA changes, so old cached answers are not reused

_S, _N, _B = {"type": "string"}, {"type": "number"}, {"type": "boolean"}


def _d(t, text):
    return {**t, "description": text}


_PROPS = {
    "is_bill": _d(_B, "True for a bill, receipt, invoice, ticket, toll slip, ride/order screenshot or payment proof. "
                      "False for emails, approvals, photos of goods or people."),
    "doc_type": {"type": "string", "enum": ["tax_invoice", "cash_memo", "handwritten_bill", "thermal_receipt", "app_screenshot",
                                            "ticket", "toll_receipt", "payment_screenshot", "courier_receipt", "estimate", "other"]},
    "handwritten": _d(_B, "True if the amount or items are written by hand, even on a printed bill book."),
    "readable": {"type": "string", "enum": ["clear", "partly", "unreadable"]},
    "vendor_name": _d(_S, "Shop, or who was paid in a payment screenshot. Max 6 words."),
    "vendor_gstin": _d(_S, "15-character GSTIN as printed, else empty."),
    "invoice_no": _d(_S, "Bill/invoice number, ride/order ID, or UPI transaction ID. Empty if none."),
    "bill_date": _d(_S, "YYYY-MM-DD. If no year is written, XXXX-MM-DD. Empty if no date."),
    "date_status": _d({"type": "string", "enum": ["visible", "missing", "unreadable"]},
                      "missing = no date written, or only a word like 'Today'. unreadable = a date is there but cannot be read."),
    "bill_time": _d(_S, "HH:MM 24h, else empty."),
    "total_amount": _d(_N, "Grand total. 0 if it cannot be read."),
    "gst_amount": _d(_N, "Total GST charged, 0 if none."),
    "items": _d(_S, "What was bought, max 10 words."),
    "gold_silver_jewellery": _d(_B, "True only if precious metal or jewellery was bought."),
    "tampering_suspected": _d(_B, "True only if the date or total looks altered to change its value. Neat corrections, "
                                  "normal handwriting, stamps and ticks are not tampering."),
    "tampering_reason": _d(_S, "Max 12 words, else empty."),
    "confidence": _d(_N, "0 to 1: how sure you are that the date and grand total are right."),
    "other_bills": {"type": "array", "description": "Any further separate bills in the same image.", "items": {
        "type": "object", "additionalProperties": False, "required": ["bill_date", "total_amount", "invoice_no"],
        "properties": {"bill_date": _S, "total_amount": _N, "invoice_no": _S}}},
}
SCHEMA = {"type": "object", "properties": _PROPS, "required": list(_PROPS), "additionalProperties": False}

PROMPT = """This is an expense bill from an employee of an Indian company. Record its details.
- Copy what is written. Never guess: use 0 or "" for anything you cannot read.
- total_amount is the final amount: grand total, net payable, or rounded total.
- Dates are day first: 03-11-26 is 3 November 2026. Two-digit years are 20xx.
- Many bills are handwritten in English, Hindi or another Indian language. They are normal bills. Read them carefully:
  the date is usually at the top right, the total at the bottom.
- Handwritten amounts usually end with "/-", "/", "=" or a curl that looks like 1, 2 or L. That mark is not a digit:
  "195/-" is 195, not 1951. "2200/-" is 2200, not 22002. Check the total against the item amounts.
- The photo may be sideways or upside down.
- If one image holds several separate bills, put the first in the main fields and the rest in other_bills."""


def file_hash(path):
    with open(path, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


def prepare_image(path, max_px):
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    im.thumbnail((max_px, max_px), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=85)
    return base64.standard_b64encode(buf.getvalue()).decode()


class Reader:
    def __init__(self, api, cache):
        self.api, self.cache = api, cache

    def read(self, path, h, model, px):
        k = f"{READ_VERSION}|{model}|{px}|{h}"
        hit = self.cache.get(k)
        if hit is not None:
            with self.api.lock:
                self.api.usage["cached"] += 1
            return hit
        img = {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": prepare_image(path, px)}}
        d = self.api.call(model, [img, {"type": "text", "text": PROMPT}], SCHEMA)
        d["_model"] = model
        self.cache.put(k, d)
        return d


# ---------------- usage history ----------------
class UsageLog:
    def __init__(self, path):
        self.db = sqlite3.connect(path, timeout=10)
        self.db.execute("CREATE TABLE IF NOT EXISTS usage (at TEXT, excel TEXT, status TEXT, bills INT, calls INT, cached INT,"
                        " input INT, output INT, usd REAL, seconds REAL)")

    def add(self, excel, status, bills, u, seconds):
        self.db.execute("INSERT INTO usage VALUES (?,?,?,?,?,?,?,?,?,?)", (
            dt.datetime.now().isoformat(sep=" ", timespec="seconds"), os.path.basename(excel), status, bills, u["calls"],
            u["cached"], u["input_tokens"], u["output_tokens"], u["usd"], seconds))
        self.db.commit()

    def rows(self):
        return self.db.execute("SELECT * FROM usage ORDER BY at DESC LIMIT 200").fetchall()

    def month_usd(self):
        return self.db.execute("SELECT COALESCE(SUM(usd),0) FROM usage WHERE at LIKE ?", (f"{dt.date.today():%Y-%m}%",)).fetchone()[0]
