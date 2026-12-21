"""Run: python -m unittest discover tests   (no API key needed: Claude is replaced by a local fake server)"""
import copy, http.server, json, os, sys, tempfile, threading, time, unittest

TMP = tempfile.mkdtemp()
os.environ["APPDATA"] = TMP
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook, load_workbook
from PIL import Image

import engine, extractor, report, rules, settings
from engine import APPROVED, HOLD, REJECTED

COLS = ["Employee Code", "Employee Name", "Grade", "Expense Type", "Claim Date", "From Date", "To Date", "MWA Expense", "Mode of Travel",
        "Total KM", "Manual KM", "Conveyance Amount", "Toll Tax Amount", "Business Entertainment Non-GST", "Business Entertainment GST",
        "Food Amount Non-GST", "Food Amount GST", "Hotel Amount Non-GST", "Hotel Amount GST", "Postage and courier",
        "Printing and Stationary", "Total Claim", "Expense ID", "Remark"]
BILL = dict(is_bill=True, doc_type="thermal_receipt", handwritten=False, readable="clear", vendor_name="", vendor_gstin="", invoice_no="",
            bill_date="2026-11-03", date_status="visible", bill_time="", total_amount=100, gst_amount=0, items="lunch",
            gold_silver_jewellery=False, tampering_suspected=False, tampering_reason="", confidence=0.95, other_bills=[])


class Fake(http.server.BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    answers, script, delay, seen, judge = {}, [], 0.0, [], None

    def log_message(self, *a):
        pass

    def do_POST(self):
        body = json.loads(self.rfile.read(int(self.headers["content-length"])))
        Fake.seen.append(body)
        time.sleep(Fake.delay)
        step = Fake.script.pop(0) if Fake.script else None
        if step and step[0] != 200:
            return self.reply(step[0], step[1], {"error": step[2]} if len(step) > 2 else {})
        if step:
            return self.reply(200, {}, step[1])
        content = body["messages"][0]["content"]
        if content[0]["type"] == "image":
            import base64, io
            px = Image.open(io.BytesIO(base64.b64decode(content[0]["source"]["data"]))).getpixel((5, 5))
            out = Fake.answers[min(Fake.answers, key=lambda k: sum(abs(a - b) for a, b in zip(k, px)))]
        else:
            rows = [json.loads(x) for x in content[0]["text"].split("Claims:\n")[1].split("\n") if x]
            out = {"results": [(Fake.judge or (lambda r: None))(r) or {"id": r["id"], "decision": "ok", "reason": "", "allow": []} for r in rows]}
        self.reply(200, {}, {"stop_reason": "end_turn", "usage": {"input_tokens": 1000, "output_tokens": 100},
                             "content": [{"type": "thinking", "thinking": ""}, {"type": "text", "text": json.dumps(out)}]})

    def reply(self, code, headers, obj):
        data = json.dumps(obj).encode()
        self.send_response(code)
        for k, v in {**headers, "content-length": str(len(data))}.items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)


SERVER = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Fake)
threading.Thread(target=SERVER.serve_forever, daemon=True).start()
URL = f"http://127.0.0.1:{SERVER.server_port}"


class Base(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        for f in os.listdir(os.path.join(TMP, "BillValidator")) if os.path.isdir(os.path.join(TMP, "BillValidator")) else []:
            os.remove(os.path.join(TMP, "BillValidator", f))
        Fake.answers, Fake.script, Fake.delay, Fake.seen, Fake.judge = {}, [], 0.0, [], None
        self.rows, self.s, self.stop, self.logs = [], copy.deepcopy(settings.DEFAULTS), threading.Event(), []
        self.s["api_key"] = "test"

    def claim(self, code="E/1", date="2026-11-03", bills=(), **kw):
        """bills: (category folder, overrides, [colour index to reuse the same photo])"""
        r = {"Employee Code": code, "Employee Name": f"Name{code[-1]}", "Expense Type": "Local Conveyance", "Claim Date": date, "From Date": "-",
             "To Date": "-", "Mode of Travel": "Bike", "Expense ID": f"#CRM-{1000 + len(self.rows)}", "Remark": "Lunch with dealer", "Total KM": 0, "Manual KM": 0}
        r.update({k.replace("_", " "): v for k, v in kw.items()})
        self.rows.append(r)
        for b in bills:
            n = b[2] if len(b) > 2 else len(Fake.answers)
            colour = (n % 6 * 50, n // 6 % 6 * 50, n // 36 * 50)
            Fake.answers.setdefault(colour, {**BILL, "vendor_name": f"Shop {n}", **b[1]})
            d = os.path.join(self.dir, "img", code.replace("/", "_"), date, b[0])
            os.makedirs(d, exist_ok=True)
            Image.new("RGB", (60, 60), colour).save(os.path.join(d, f"{n}_{len(os.listdir(d))}.png"))
        return len(self.rows) - 1

    def run_it(self, second_sheet=False):
        wb = Workbook()
        ws = wb.active
        ws.title = "Expense Report"
        for w in [ws] + ([wb.create_sheet("Second")] if second_sheet else []):
            w.append(COLS)
            for r in self.rows:
                w.append([r.get(c, 0) for c in COLS])
        self.x, self.out = os.path.join(self.dir, "in.xlsx"), os.path.join(self.dir, "out.xlsx")
        wb.save(self.x)
        self.run_ = engine.Run(self.x, os.path.join(self.dir, "img"), self.s, log=self.logs.append, stop_flag=self.stop,
                               api=extractor.ClaudeAPI("test", self.stop, self.logs.append, URL))
        self.run_.go(self.out)
        return self.run_.claims

    def one(self, status, text="", **kw):
        self.claim(**kw)
        if not kw.get("bills"):
            self.claim(code="E/9", bills=[("food_expense", {})], **{"Food Amount GST": 100})
        c = self.run_it()[0]
        self.assertEqual(c["status"], status, c["remark"])
        self.assertIn(text, c["remark"])
        return c


class Rules(Base):
    def food(self, status, text="", amount=100, bill=None, **kw):
        return self.one(status, text, bills=[("food_expense", bill or {})], **{"Food Amount GST": amount, **kw})

    def test_match(self): self.food(APPROVED)
    def test_tolerance_15(self): self.food(APPROVED, "within Rs 15 tolerance", 115)
    def test_tolerance_16(self): self.food(REJECTED, "short by Rs 16", 116)
    def test_bill_higher(self): self.food(APPROVED, "higher than claim", 60)
    def test_date_next_day(self): self.food(REJECTED, "does not match claim date", bill={"bill_date": "2026-11-04"})
    def test_no_date(self): self.food(REJECTED, "Date is not mentioned on the bill", bill={"bill_date": "", "date_status": "missing"})
    def test_blurry(self): self.food(REJECTED, "Bill is not visible clearly", bill={"readable": "unreadable", "total_amount": 0})
    def test_handwritten_ok(self): self.food(APPROVED, bill={"handwritten": True, "doc_type": "handwritten_bill"})
    def test_no_year(self): self.food(APPROVED, bill={"handwritten": True, "bill_date": "XXXX-11-03"})
    def test_misread_date_holds(self): self.food(HOLD, "may be misread", bill={"handwritten": True, "bill_date": "2021-11-03"})
    def two_reads(self, first, second, amount=100):
        """First model sees `first`, second model sees `second`."""
        self.claim(bills=[("food_expense", {})], **{"Food Amount GST": amount})
        def step(d):
            return (200, {"stop_reason": "end_turn", "usage": {}, "content": [{"type": "text", "text": json.dumps({**BILL, "vendor_name": "S", **d})}]})
        Fake.script = [step(first), step(second)]
        return self.run_it()[0]

    def test_two_reads_differ_on_date(self):
        for a, b in (("2026-11-04", "2026-11-03"), ("2026-11-03", "")):
            self.setUp()
            c = self.two_reads({"bill_date": a, "confidence": 0.5}, {"bill_date": b, "date_status": "visible" if b else "unreadable"})
            self.assertEqual(c["status"], HOLD, c["remark"]); self.assertIn("date is hard to read", c["remark"])

    def test_two_reads_differ_on_amount(self):
        for a, b in ((70, 100), (100, 70), (100, 0)):
            self.setUp()
            c = self.two_reads({"total_amount": a, "confidence": 0.5}, {"total_amount": b})
            self.assertEqual(c["status"], HOLD, c["remark"]); self.assertIn("hard to read", c["remark"])

    def test_two_reads_agree_on_mismatch_rejects(self):
        self.assertEqual(self.two_reads({"bill_date": "2026-11-09"}, {"bill_date": "2026-11-09"})["status"], REJECTED)
    def test_extra_digit_holds(self): self.food(HOLD, "may be misread", bill={"handwritten": True, "total_amount": 1001})
    def test_jewellery(self):
        self.food(REJECTED, "original invoice", bill={"handwritten": True, "gold_silver_jewellery": True, "items": "silver coin"})
    def test_jewellery_invoice_ok(self): self.food(APPROVED, bill={"doc_type": "tax_invoice", "gold_silver_jewellery": True})
    def test_no_bill(self): self.one(REJECTED, "no bill attached", **{"Food Amount GST": 100})

    def test_all_reasons_listed(self):
        c = self.food(REJECTED, amount=500, bill={"bill_date": "", "date_status": "missing"})
        self.assertIn("1. ", c["remark"]); self.assertIn("Date is not mentioned", c["remark"]); self.assertIn("short by", c["remark"])

    def test_outstation_inclusive(self):
        for d, st in (("2026-11-03", APPROVED), ("2026-11-05", APPROVED), ("2026-11-06", REJECTED)):
            self.setUp()
            self.food(st, bill={"bill_date": d}, **{"Expense Type": "Outstation Travel", "From Date": "2026-11-03", "To Date": "2026-11-05"})

    def test_same_photo_counts_once(self):
        self.one(REJECTED, "short by Rs 100", bills=[("food_expense", {}, 0), ("food_expense", {}, 0)], **{"Food Amount GST": 200})

    def test_upi_proof_of_attached_bill_counts_once(self):
        self.one(REJECTED, "short by Rs 100", bills=[("food_expense", {}), ("food_expense", {"doc_type": "payment_screenshot"})], **{"Food Amount GST": 200})

    def test_km(self):
        self.one(APPROVED, **{"Total KM": 10.91, "Manual KM": 11, "Conveyance Amount": 44})
    def test_km_higher_holds(self):
        self.one(HOLD, "higher than Google KM", **{"Total KM": 10, "Manual KM": 15, "Conveyance Amount": 60})
    def test_km_rate(self):
        self.one(REJECTED, "more than 10 km x Rs 8", **{"Mode of Travel": "Car", "Total KM": 10, "Manual KM": 10, "Conveyance Amount": 100})
    def test_mwa(self): self.one(APPROVED, **{"MWA Expense": 250})
    def test_auto_800(self): self.one(APPROVED, "no bill needed", **{"Mode of Travel": "Auto", "Conveyance Amount": 800})
    def test_auto_801(self): self.one(REJECTED, "no bill attached", **{"Mode of Travel": "Auto", "Conveyance Amount": 801})
    def test_toll(self): self.one(REJECTED, "Toll", **{"Toll Tax Amount": 50})
    def test_toll_bill(self):
        self.one(APPROVED, bills=[("Local_conv", {"doc_type": "toll_receipt"})], **{"Toll Tax Amount": 100, "Total KM": 10, "Manual KM": 10, "Conveyance Amount": 40})

    def test_duplicate_rejects_both(self):
        for e in "12":
            self.claim(code=f"E/{e}", bills=[("food_expense", {}, 0)], **{"Food Amount GST": 100})
        a, b = self.run_it()
        self.assertEqual((a["status"], b["status"]), (REJECTED, REJECTED))
        self.assertEqual(a["remark"], "Duplicate bill - also claimed by [Name2 - E/2]")
        self.assertEqual(b["remark"], "Duplicate bill - also claimed by [Name1 - E/1]")

    def test_duplicate_other_photo_same_invoice(self):
        for e in "12":
            self.claim(code=f"E/{e}", bills=[("food_expense", {"invoice_no": "INV-20261", "vendor_name": "Cafe"})], **{"Food Amount GST": 100})
        self.assertEqual([c["status"] for c in self.run_it()], [REJECTED, REJECTED])

    def test_duplicate_from_earlier_run(self):
        self.claim(bills=[("food_expense", {}, 0)], **{"Food Amount GST": 100}); self.run_it()
        self.assertEqual(self.run_it()[0]["status"], APPROVED)  # same claim checked again is not a duplicate
        self.rows = []; self.dir = tempfile.mkdtemp()
        self.claim(code="E/2", date="2026-12-03", bills=[("food_expense", {}, 0)], **{"Food Amount GST": 100})
        self.assertIn("[Name1 - E/1] on 03-11-2026 (earlier run)", self.run_it()[0]["remark"])

    def test_two_claims_same_day_both_checked(self):
        self.claim(bills=[("food_expense", {})], **{"Food Amount GST": 100}); self.claim(**{"Food Amount GST": 100})
        self.assertEqual([c["status"] for c in self.run_it()], [HOLD, HOLD])

    def test_custom_rule_and_injection_guard(self):
        self.s["rules"]["extra_rules"] = ["Put sanding machine claims on hold for HR."]
        Fake.judge = lambda r: {"id": r["id"], "decision": "hold", "reason": "Sanding machine: HR to process", "allow": []} if "sanding" in r["remark"] else None
        self.claim(bills=[("food_expense", {})], **{"Food Amount GST": 100, "Remark": "sanding machine"})
        self.claim(code="E/2", bills=[("food_expense", {})], **{"Food Amount GST": 100})
        self.assertEqual([c["status"] for c in self.run_it()], [HOLD, APPROVED])

    def test_ai_cannot_waive_duplicate(self):
        self.s["rules"]["extra_rules"] = ["x"]
        Fake.judge = lambda r: {"id": r["id"], "decision": "ok", "reason": "", "allow": [0, 1]}
        for e in "12":
            self.claim(code=f"E/{e}", bills=[("food_expense", {}, 0)], **{"Food Amount GST": 100})
        self.assertEqual([c["status"] for c in self.run_it()], [REJECTED, REJECTED])


class ExcelAndHold(Base):
    def test_columns_and_decision(self):
        self.claim(bills=[("food_expense", {})], **{"Food Amount GST": 100})
        self.claim(code="E/2", **{"Total KM": 10, "Manual KM": 15, "Conveyance Amount": 60})
        for second in (False, True):
            self.run_it(second)
            wb, src = load_workbook(self.out), load_workbook(self.x)
            self.assertEqual([[c.value for c in r] for r in wb.worksheets[0]], [[c.value for c in r] for r in src.worksheets[0]])
            ws = wb.worksheets[1]
            self.assertEqual([c.value for c in ws[1]][-2:], ["Status", "Reason for Rejection / Remarks"])
            self.assertEqual([ws.cell(r, len(COLS) + 1).value for r in (2, 3)], [APPROVED, HOLD])
        st = report.load_state()
        self.assertEqual(len(st["holds"]), 1)
        report.decide(st, st["holds"], "Approved", "route changed")
        ws = load_workbook(self.out).worksheets[1]
        self.assertEqual(ws.cell(3, len(COLS) + 1).value, "Approved")
        self.assertIn("route changed", ws.cell(3, len(COLS) + 2).value)
        self.assertEqual(report.load_state()["holds"][0]["done"], "Approved")


class Speed(Base):
    def many(self, n):
        for i in range(n):
            self.claim(code=f"E/{i}", bills=[("food_expense", {"invoice_no": f"A{i}"})], **{"Food Amount GST": 100})

    def test_parallel(self):
        self.many(48); Fake.delay = 0.3
        t = time.time(); self.run_it()
        self.assertLess(time.time() - t, 3)  # one by one would take 14s

    def test_rate_limit_waits_once_then_finishes(self):
        self.many(20); Fake.script = [(429, {"retry-after": "1"})] * 6
        t = time.time(); cs = self.run_it()
        self.assertTrue(all(c["status"] == APPROVED for c in cs))
        self.assertLess(time.time() - t, 6)
        self.assertTrue(any("limiting speed" in m for m in self.logs))

    def test_cut_off_answer_is_retried_with_more_room_and_counted(self):
        self.many(1)
        Fake.script = [(200, {"stop_reason": "max_tokens", "usage": {"input_tokens": 1000, "output_tokens": 4000}, "content": []})]
        self.assertEqual(self.run_it()[0]["status"], APPROVED)
        self.assertGreater(Fake.seen[1]["max_tokens"], Fake.seen[0]["max_tokens"])
        self.assertEqual(self.run_.api.usage["output_tokens"], 4100)

    def test_stop_and_resume(self):
        self.many(40); Fake.delay = 0.2; self.s["workers"] = 4
        threading.Timer(0.7, self.stop.set).start()
        t = time.time()
        with self.assertRaises(extractor.Stopped):
            self.run_it()
        self.assertLess(time.time() - t, 1.5)
        time.sleep(0.5)
        before = len(Fake.seen); self.stop.clear(); self.run_it()
        self.assertGreater(before, 4)
        self.assertEqual(len(Fake.seen), 40)  # nothing was read twice
        self.assertEqual([r[2] for r in extractor.UsageLog(os.path.join(settings.app_dir(), "usage.sqlite")).rows()].count("Stopped"), 1)

    def test_no_credit_stops(self):
        self.many(3); Fake.script = [(400, {}, "Your credit balance is too low")] * 3
        with self.assertRaises(extractor.FatalAPIError):
            self.run_it()


class RulesText(unittest.TestCase):
    def test_default_needs_no_ai(self): self.assertEqual(rules.compile_text(None, rules.DEFAULT_TEXT, ""), rules.DEFAULT_RULES)
    def test_bad_values(self):
        self.assertEqual(rules.clean({"higher_km_action": "explode"})["higher_km_action"], "hold")
        with self.assertRaises(ValueError):
            rules.clean({"tolerance_rs": -5})


if __name__ == "__main__":
    unittest.main()
