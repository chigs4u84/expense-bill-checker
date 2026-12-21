"""Desktop UI (Tkinter). Pick Excel + images folder, Run, get the checked Excel."""
import os, subprocess, sys, threading, queue, datetime as dt, traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from PIL import Image, ImageOps, ImageTk

import report, rules, settings
from extractor import ClaudeAPI, UsageLog
from settings import CATEGORIES, GRADES

APP_TITLE = "Expense Bill Checker"


class SettingsWindow(tk.Toplevel):
    def __init__(self, master, s):
        super().__init__(master)
        self.title("Settings")
        self.s = s
        self.resizable(False, False)
        self.grab_set()
        nb = ttk.Notebook(self)
        nb.pack(padx=10, pady=10, fill="both")

        # --- API
        f = ttk.Frame(nb, padding=10); nb.add(f, text="AI / API")
        self.v_key = tk.StringVar(value=s["api_key"])
        self.v_model = tk.StringVar(value=s["model"])
        self.v_model2 = tk.StringVar(value=s["second_read_model"])
        self.v_second = tk.BooleanVar(value=s["second_read_on_mismatch"])
        self.v_workers = tk.StringVar(value=str(s["workers"]))
        self.v_inr = tk.StringVar(value=str(s["usd_inr"]))
        r = 0
        for lbl, w in [("Claude API key", ttk.Entry(f, textvariable=self.v_key, show="•", width=48)),
                       ("Main model", ttk.Combobox(f, textvariable=self.v_model, width=30,
                                                   values=["claude-haiku-5-5", "claude-sonnet-5-5"])),
                       ("Second-read model", ttk.Combobox(f, textvariable=self.v_model2, width=30,
                                                          values=["claude-sonnet-5-5", "claude-opus-5-5", "claude-haiku-5-5"])),
                       ("Parallel reads", ttk.Spinbox(f, from_=1, to=32, textvariable=self.v_workers, width=6)),
                       ("Rs per US dollar (for cost)", ttk.Entry(f, textvariable=self.v_inr, width=8))]:
            ttk.Label(f, text=lbl).grid(row=r, column=0, sticky="w", pady=4)
            w.grid(row=r, column=1, sticky="w", pady=4); r += 1
        ttk.Checkbutton(f, text="Double-check unclear or mismatched bills with the second model",
                        variable=self.v_second).grid(row=r, column=0, columnspan=2, sticky="w", pady=4)

        # --- Notes
        f = ttk.Frame(nb, padding=10); nb.add(f, text="Extra notes")
        ttk.Label(f, text="These only add a remark. They never reject a claim.", foreground="#666").grid(row=0, column=0, columnspan=2, sticky="w")
        self.v_sun = tk.BooleanVar(value=s["flag_sunday"])
        self.v_gstc = tk.BooleanVar(value=s.get("check_gst_column", True))
        ttk.Checkbutton(f, text="Remind to check attendance on Sunday claims", variable=self.v_sun).grid(row=1, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Checkbutton(f, text="Note GST claims with no GST on the bill", variable=self.v_gstc).grid(row=2, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Label(f, text="Holidays (one per line, YYYY-MM-DD)").grid(row=3, column=0, sticky="nw", pady=4)
        self.t_hol = tk.Text(f, width=24, height=6)
        self.t_hol.insert("1.0", "\n".join(s.get("holidays") or []))
        self.t_hol.grid(row=3, column=1, sticky="w", pady=4)

        # --- Policy
        f = ttk.Frame(nb, padding=10); nb.add(f, text="Grade limits")
        ttk.Label(f, text="Max Rs per day (0 = no limit). Adds a remark only.", foreground="#666").grid(
            row=0, column=0, columnspan=len(GRADES) + 1, sticky="w", pady=(0, 6))
        for j, g in enumerate(GRADES):
            ttk.Label(f, text=g, font=("", 10, "bold")).grid(row=1, column=j + 1, padx=6)
        self.pol = {}
        for i, (cat, cfg) in enumerate(CATEGORIES.items()):
            ttk.Label(f, text=cfg["label"]).grid(row=i + 2, column=0, sticky="w", pady=3)
            for j, g in enumerate(GRADES):
                v = tk.StringVar(value=str(s["policy"].get(g, {}).get(cat, 0)))
                ttk.Entry(f, textvariable=v, width=9, justify="right").grid(row=i + 2, column=j + 1, padx=6)
                self.pol[(g, cat)] = v

        b = ttk.Frame(self); b.pack(fill="x", padx=10, pady=(0, 10))
        ttk.Button(b, text="Save", command=self.save).pack(side="right")
        ttk.Button(b, text="Cancel", command=self.destroy).pack(side="right", padx=6)

    def save(self):
        s = self.s
        try:
            s["api_key"] = self.v_key.get().strip()
            s["model"] = self.v_model.get().strip()
            s["second_read_model"] = self.v_model2.get().strip()
            s["second_read_on_mismatch"] = self.v_second.get()
            s["workers"] = int(self.v_workers.get())
            s["usd_inr"] = float(self.v_inr.get())
            s["flag_sunday"] = self.v_sun.get()
            s["check_gst_column"] = self.v_gstc.get()
            hol = []
            for line in self.t_hol.get("1.0", "end").split():
                dt.date.fromisoformat(line.strip()); hol.append(line.strip())
            s["holidays"] = hol
            for (g, cat), v in self.pol.items():
                s["policy"].setdefault(g, {})[cat] = float(v.get() or 0)
        except ValueError as e:
            messagebox.showerror("Settings", f"Please check the values.\n{e}", parent=self)
            return
        settings.save(s)
        self.destroy()


class RulesWindow(tk.Toplevel):
    """Edit the rules in plain words. Saving shows how the tool understood them before anything changes."""

    def __init__(self, master, s):
        super().__init__(master)
        self.title("Rules")
        self.geometry("980x640")
        self.s, self.q = s, queue.Queue()
        self.grab_set()
        ttk.Label(self, wraplength=940, justify="left", text=(
            "Write the rules in plain English, then press Check rules. To add a rule, add a line, for example: "
            "\"If the claim is for a sanding machine or spray gun, put it on Hold for HR.\"")).pack(anchor="w", padx=12, pady=8)
        b = ttk.Frame(self); b.pack(side="bottom", fill="x", padx=12, pady=10)
        self.btn_save = ttk.Button(b, text="Save rules", command=self.save, state="disabled"); self.btn_save.pack(side="right")
        self.btn_check = ttk.Button(b, text="Check rules", command=self.check); self.btn_check.pack(side="right", padx=6)
        ttk.Button(b, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(b, text="Restore original rules", command=lambda: self.put(rules.DEFAULT_TEXT)).pack(side="left")
        p = ttk.Panedwindow(self, orient="horizontal"); p.pack(fill="both", expand=True, padx=12)
        lf = ttk.LabelFrame(p, text="Your rules"); p.add(lf, weight=3)
        self.t = tk.Text(lf, wrap="word", undo=True, width=60); self.t.pack(fill="both", expand=True)
        rf = ttk.LabelFrame(p, text="What the tool understood"); p.add(rf, weight=2)
        self.out = tk.Text(rf, wrap="word", width=40, bg="#f7f7f7", relief="flat"); self.out.pack(fill="both", expand=True)
        self.t.insert("1.0", s["rules_text"])
        self.t.edit_modified(False)
        self.t.bind("<<Modified>>", lambda e: self.btn_save.configure(state="disabled"))
        self.show(rules.describe(s["rules"]))

    def put(self, text):
        self.t.delete("1.0", "end"); self.t.insert("1.0", text)

    def show(self, text):
        self.out.configure(state="normal"); self.out.delete("1.0", "end"); self.out.insert("1.0", text); self.out.configure(state="disabled")

    def check(self):
        text = self.t.get("1.0", "end").strip()
        self.btn_check.configure(state="disabled"); self.btn_save.configure(state="disabled")
        self.show("Reading your rules…")
        self.t.configure(state="disabled")
        s = dict(self.s)

        def job():
            try:
                api = ClaudeAPI(s["api_key"])
                r = rules.compile_text(api, text, s["second_read_model"])
                if api.usage["calls"]:
                    UsageLog(os.path.join(settings.app_dir(), "usage.sqlite")).add("(rules check)", "Finished", 0, api.usage, 0)
                self.q.put((text, r, None))
            except Exception as e:
                self.q.put((text, None, str(e)))

        threading.Thread(target=job, daemon=True).start()
        self.after(150, self.poll)

    def poll(self):
        try:
            text, r, err = self.q.get_nowait()
        except queue.Empty:
            self.after(150, self.poll)
            return
        self.t.configure(state="normal")
        self.btn_check.configure(state="normal")
        if err:
            self.show(f"Could not check the rules, so nothing was changed.\n\n{err}")
            return
        self.pending = (text, r)
        self.show(rules.describe(r) + "\n\nIf this is right, press Save rules.")
        self.t.edit_modified(False)
        self.after_idle(lambda: self.btn_save.configure(state="normal"))

    def save(self):
        self.s["rules_text"], self.s["rules"] = self.pending
        settings.save(self.s)
        self.destroy()


class UsageWindow(tk.Toplevel):
    def __init__(self, master, s):
        super().__init__(master)
        self.title("Claude usage")
        self.geometry("900x420")
        log = UsageLog(os.path.join(settings.app_dir(), "usage.sqlite"))
        ttk.Label(self, text=f"This month: about Rs {log.month_usd() * s['usd_inr']:.2f}", font=("", 13, "bold")).pack(anchor="w", padx=12, pady=(10, 0))
        ttk.Label(self, text="Estimated from tokens used. The exact bill is at console.anthropic.com.", foreground="#666").pack(anchor="w", padx=12)
        cols = [("When", 140), ("Excel", 230), ("Result", 70), ("Bills", 55), ("API calls", 65), ("Reused", 60),
                ("Tokens in", 80), ("Tokens out", 80), ("Cost Rs", 65), ("Minutes", 60)]
        tv = ttk.Treeview(self, columns=[c for c, _ in cols], show="headings")
        for c, w in cols:
            tv.heading(c, text=c); tv.column(c, width=w, anchor="w" if w > 100 else "e")
        for at, x, st, n, calls, cached, i, o, usd, sec in log.rows():
            tv.insert("", "end", values=(at, x, st, n, calls, cached, f"{i:,}", f"{o:,}", f"{usd * s['usd_inr']:.2f}", f"{sec / 60:.1f}"))
        tv.pack(fill="both", expand=True, padx=12, pady=10)


class HoldWindow(tk.Toplevel):
    """Claims on hold with their bill images. Approve / Reject writes straight into the output Excel."""

    def __init__(self, master, st):
        super().__init__(master)
        self.title("Hold - Manual Review")
        self.geometry("1180x720")
        self.st, self.img, self.n, self.angle = st, None, 0, 0
        bar = ttk.Frame(self); bar.pack(side="bottom", fill="x", padx=10, pady=8)
        ttk.Label(bar, text="Remark").pack(side="left")
        self.v_note = tk.StringVar()
        ttk.Entry(bar, textvariable=self.v_note).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(bar, text="✓ Approve", command=lambda: self.decide("Approved")).pack(side="left")
        ttk.Button(bar, text="✗ Reject", command=lambda: self.decide("Rejected")).pack(side="left", padx=6)

        p = ttk.Panedwindow(self, orient="horizontal"); p.pack(fill="both", expand=True, padx=10, pady=(10, 0))
        left = ttk.Frame(p); p.add(left, weight=3)
        f = ttk.Frame(left); f.pack(fill="x")
        self.v_kind = tk.StringVar(value="All")
        ttk.Label(f, text="Show").pack(side="left")
        cb = ttk.Combobox(f, textvariable=self.v_kind, state="readonly", width=20, values=["All", "Only higher KM", "Everything else"])
        cb.pack(side="left", padx=6); cb.bind("<<ComboboxSelected>>", lambda e: self.fill())
        self.v_count = tk.StringVar(); ttk.Label(f, textvariable=self.v_count).pack(side="right")
        ttk.Label(left, text="Select several with Ctrl or Shift to decide them together. Click a heading to sort.", foreground="#666").pack(anchor="w")
        box = ttk.Frame(left); box.pack(fill="both", expand=True)
        self.tv = ttk.Treeview(box, columns=("name", "date", "km", "total"), show="headings", selectmode="extended")
        for c, t, w in (("name", "Employee", 220), ("date", "Claim date", 85), ("km", "Extra KM", 70), ("total", "Claim Rs", 75)):
            self.tv.heading(c, text=t, command=lambda c=c: self.sort(c)); self.tv.column(c, width=w, anchor="w" if c in ("name", "date") else "e")
        sb = ttk.Scrollbar(box, command=self.tv.yview); self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y"); self.tv.pack(side="left", fill="both", expand=True)
        self.tv.bind("<<TreeviewSelect>>", lambda e: self.show())
        self.key, self.rev = "date", False

        right = ttk.Frame(p); p.add(right, weight=5)
        self.info = tk.Text(right, height=11, wrap="word", bg="#f7f7f7", relief="flat", state="disabled"); self.info.pack(fill="x")
        nav = ttk.Frame(right); nav.pack(fill="x", pady=4)
        ttk.Button(nav, text="◀", width=3, command=lambda: self.step(-1)).pack(side="left")
        ttk.Button(nav, text="▶", width=3, command=lambda: self.step(1)).pack(side="left", padx=4)
        ttk.Button(nav, text="⟳ Rotate", command=self.rotate).pack(side="left")
        ttk.Button(nav, text="Open full size", command=lambda: self.bill() and open_file(self.bill()["path"])).pack(side="left", padx=4)
        self.v_bill = tk.StringVar(); ttk.Label(nav, textvariable=self.v_bill).pack(side="left", padx=6)
        self.pic = tk.Label(right, bg="#333", fg="white"); self.pic.pack(fill="both", expand=True)
        self.pic.bind("<Configure>", lambda e: self.after_idle(self.draw))
        self.size = None
        self.fill()

    def sort(self, c):
        self.rev = not self.rev if c == self.key else c == "km"
        self.key = c
        self.fill()

    def fill(self):
        kind = self.v_kind.get()
        rows = [(i, h) for i, h in enumerate(self.st["holds"]) if not h["done"] and
                (kind == "All" or (h["km_extra"] is not None and len(h["why"]) == 1) == (kind == "Only higher KM"))]
        val = {"name": lambda h: h["name"], "date": lambda h: h["day"], "km": lambda h: h["km_extra"] or 0,
               "total": lambda h: float(h["total"] or 0)}[self.key]
        rows.sort(key=lambda x: val(x[1]), reverse=self.rev)
        self.tv.delete(*self.tv.get_children())
        for i, h in rows:
            self.tv.insert("", "end", iid=str(i), values=(h["name"], h["day"], h["km_extra"] if h["km_extra"] is not None else "", h["total"]))
        self.v_count.set(f"{len(rows)} waiting")
        if rows:
            self.tv.selection_set(str(rows[0][0])); self.tv.focus(str(rows[0][0])); self.tv.see(str(rows[0][0]))
        else:
            self.show()

    def picks(self):
        return [self.st["holds"][int(i)] for i in self.tv.selection()]

    def bill(self):
        p = self.picks()
        return p[0]["bills"][self.n] if p and p[0]["bills"] else None

    def show(self):
        self.n = self.angle = 0
        p = self.picks()
        text = "No claims are waiting for review."
        if p:
            h = p[0]
            text = (f"{len(p)} claims selected. Showing the first one.\n" if len(p) > 1 else "") + \
                f"{h['name']}   {h['day']}   {h['id']}\nWhy on hold: " + "\n   ".join(h["why"]) + \
                f"\nMode: {h['mode']}   Manual KM: {h['km'][0]}   Google KM: {h['km'][1]}   Total claim: Rs {h['total']}" + \
                ("\n" + "\n".join(h["heads"]) if h["heads"] else "") + f"\nEmployee remark: {h['claim_remark']}"
        self.info.configure(state="normal"); self.info.delete("1.0", "end"); self.info.insert("1.0", text); self.info.configure(state="disabled")
        self.size = None
        self.draw()

    def step(self, d):
        p = self.picks()
        if p and p[0]["bills"]:
            self.n, self.angle, self.size = (self.n + d) % len(p[0]["bills"]), 0, None
            self.draw()

    def rotate(self):
        self.angle, self.size = (self.angle - 90) % 360, None
        self.draw()

    def draw(self):
        if not self.winfo_exists():
            return
        size = (max(self.pic.winfo_width(), 50), max(self.pic.winfo_height(), 50))
        if size == self.size:
            return
        self.size = size
        b = self.bill()
        self.img = None
        if not b:
            self.pic.configure(image="", text="No bill is needed for this claim" if self.picks() else ""); self.v_bill.set("")
            return
        self.v_bill.set(f"{self.n + 1} of {len(self.picks()[0]['bills'])}  {b['head']}: {b['read']}"[:110])
        try:
            im = ImageOps.exif_transpose(Image.open(b["path"])).convert("RGB")
            if self.angle:
                im = im.rotate(self.angle, expand=True)
            im.thumbnail((size[0] - 8, size[1] - 8))
            self.img = ImageTk.PhotoImage(im, master=self)
            self.pic.configure(image=self.img, text="")
        except Exception as e:
            self.pic.configure(image="", text=f"Cannot open image\n{e}")

    def decide(self, status):
        p = self.picks()
        if not p:
            return
        if len(p) > 1 and not messagebox.askyesno(APP_TITLE, f"Mark {len(p)} claims as {status}?", parent=self):
            return
        try:
            report.decide(self.st, p, status, self.v_note.get().strip())
        except PermissionError:
            messagebox.showwarning(APP_TITLE, "The result Excel is open. Close it in Excel and try again.", parent=self)
            return
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Could not save the decision.\n{e}", parent=self)
            return
        self.v_note.set("")
        self.fill()


def open_file(p):
    if sys.platform.startswith("win"):
        os.startfile(p)
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", p])


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("820x580")
        self.minsize(720, 500)
        self.s = settings.load()
        self.q = queue.Queue()
        self.stop_flag = threading.Event()
        self.worker = None

        pad = {"padx": 12, "pady": 6}
        top = ttk.Frame(self); top.pack(fill="x", **pad)
        ttk.Label(top, text=APP_TITLE, font=("", 15, "bold")).pack(side="left")
        ttk.Button(top, text="⚙ Settings", command=self.open_settings).pack(side="right")
        ttk.Button(top, text="Rules", command=lambda: RulesWindow(self, self.s)).pack(side="right", padx=6)
        ttk.Button(top, text="Usage", command=lambda: UsageWindow(self, self.s)).pack(side="right")

        f = ttk.LabelFrame(self, text="Inputs", padding=10); f.pack(fill="x", **pad)
        self.v_excel, self.v_imgs = tk.StringVar(value=self.s["last_excel"]), tk.StringVar(value=self.s["last_images"])
        for i, (lbl, v, cmd) in enumerate([("Expense Excel", self.v_excel, self.pick_excel),
                                           ("Bill images folder", self.v_imgs, self.pick_imgs)]):
            ttk.Label(f, text=lbl, width=18).grid(row=i, column=0, sticky="w", pady=4)
            ttk.Entry(f, textvariable=v).grid(row=i, column=1, sticky="ew", pady=4)
            ttk.Button(f, text="Browse…", command=cmd).grid(row=i, column=2, padx=(6, 0))
        f.columnconfigure(1, weight=1)

        b = ttk.Frame(self); b.pack(fill="x", **pad)
        self.btn_run = ttk.Button(b, text="▶  Run check", command=self.start)
        self.btn_run.pack(side="left")
        self.btn_stop = ttk.Button(b, text="Stop", command=self.stop, state="disabled")
        self.btn_stop.pack(side="left", padx=6)
        self.btn_open = ttk.Button(b, text="Open result", command=self.open_result, state="disabled")
        self.btn_open.pack(side="right")

        self.btn_hold = ttk.Button(b, text="Hold - Manual Review", command=self.open_hold)
        self.btn_hold.pack(side="right", padx=6)

        self.pb = ttk.Progressbar(self, mode="determinate"); self.pb.pack(fill="x", **pad)
        self.v_status = tk.StringVar(value="Ready")
        ttk.Label(self, textvariable=self.v_status).pack(anchor="w", padx=12)
        self.v_usage = tk.StringVar(value="Claude usage this run: none yet")
        ttk.Label(self, textvariable=self.v_usage, foreground="#1F3864").pack(anchor="w", padx=12)
        self.log = tk.Text(self, height=12, state="disabled", bg="#f7f7f7", relief="flat")
        self.log.pack(fill="both", expand=True, **pad)
        self.result = None
        self.api = None
        self.refresh_buttons()
        self.after(150, self.poll)
        if not self.s.get("api_key"):
            self.after(400, lambda: messagebox.showinfo(APP_TITLE, "First time: add your Claude API key in Settings."))

    def refresh_buttons(self):
        self.btn_run.configure(text="▶  Resume" if self.s["unfinished"] else "▶  Run check")
        st = report.load_state()
        n = sum(not h["done"] for h in st["holds"]) if st else 0
        self.btn_hold.configure(text=f"Hold - Manual Review ({n})", state="normal" if n else "disabled")

    def open_hold(self):
        w = HoldWindow(self, report.load_state())
        w.bind("<Destroy>", lambda e: e.widget is w and self.refresh_buttons())

    def open_settings(self):
        SettingsWindow(self, self.s)

    def pick_excel(self):
        p = filedialog.askopenfilename(title="Select expense Excel", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p:
            self.v_excel.set(p)
            self.s["unfinished"] = False
            self.refresh_buttons()

    def pick_imgs(self):
        p = filedialog.askdirectory(title="Select bill images folder")
        if p:
            self.v_imgs.set(p)
            self.s["unfinished"] = False
            self.refresh_buttons()

    def write(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", f"{dt.datetime.now():%H:%M:%S}  {msg}\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def start(self):
        excel, imgs = self.v_excel.get().strip(), self.v_imgs.get().strip()
        if not os.path.isfile(excel) or not os.path.isdir(imgs):
            messagebox.showwarning(APP_TITLE, "Select the Excel file and the images folder.")
            return
        if not self.s.get("api_key"):
            messagebox.showwarning(APP_TITLE, "Add your Claude API key in Settings first.")
            return
        base = os.path.splitext(os.path.basename(excel))[0]
        out = os.path.join(os.path.dirname(excel), f"{base}_CHECKED_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
        self.stop_flag.clear()
        self.btn_run.configure(state="disabled"); self.btn_stop.configure(state="normal")
        self.btn_open.configure(state="disabled")
        self.btn_hold.configure(state="disabled")
        self.write("Resuming: bills already read are reused" if self.s["unfinished"] else "Started")
        self.s.update(last_excel=excel, last_images=imgs, unfinished=True)
        settings.save(self.s)

        def job():
            from engine import Run, Stopped
            try:
                run = Run(excel, imgs, dict(self.s),
                          progress=lambda d, t, m="": self.q.put(("prog", d, t, m)),
                          log=lambda m: self.q.put(("log", m)), stop_flag=self.stop_flag)
                self.api = run.api
                run.go(out)
                self.q.put(("done", out))
            except Stopped:
                self.q.put(("stopped",))
            except PermissionError as e:
                self.q.put(("err", f"Cannot open or save the Excel. Close it in Excel and press Resume.\n{e}"))
            except Exception as e:
                if sys.stderr:  # None in the windowed exe
                    traceback.print_exc()
                self.q.put(("err", str(e)))

        self.worker = threading.Thread(target=job, daemon=True)
        self.worker.start()

    def stop(self):
        self.stop_flag.set()
        self.v_status.set("Stopping…")

    def show_usage(self):
        if self.api:
            u = self.api.usage
            self.v_usage.set(f"Claude usage this run: {u['calls']} calls, {u['cached']} reused free, "
                             f"{u['input_tokens'] + u['output_tokens']:,} tokens, about Rs {u['usd'] * self.s['usd_inr']:.2f}")

    def poll(self):
        self.show_usage()
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "stopped":
                    self.write("Stopped. Everything read so far is saved. Press Resume to continue.")
                    self.v_status.set("Stopped")
                    self.finish()
                elif m[0] == "prog":
                    _, d, t, msg = m
                    self.pb["maximum"] = max(t, 1); self.pb["value"] = d
                    self.v_status.set(msg)
                elif m[0] == "log":
                    self.write(m[1])
                elif m[0] == "done":
                    self.result = m[1]
                    self.write(f"Saved: {m[1]}")
                    self.s["unfinished"] = False
                    settings.save(self.s)
                    self.v_status.set("Finished")
                    self.finish()
                    self.btn_open.configure(state="normal")
                elif m[0] == "err":
                    self.write("ERROR: " + m[1])
                    self.v_status.set("Failed")
                    self.finish()
                    messagebox.showerror(APP_TITLE, m[1])
        except queue.Empty:
            pass
        self.after(150, self.poll)

    def finish(self):
        self.btn_run.configure(state="normal"); self.btn_stop.configure(state="disabled")
        self.refresh_buttons()

    def open_result(self):
        if self.result and os.path.exists(self.result):
            open_file(self.result)


if __name__ == "__main__":
    App().mainloop()
