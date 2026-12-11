"""Desktop UI (Tkinter). Pick Excel + images folder, Run, get the checked Excel."""
import os, sys, threading, queue, datetime as dt, traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import settings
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
        r = 0
        for lbl, w in [("Claude API key", ttk.Entry(f, textvariable=self.v_key, show="•", width=48)),
                       ("Main model", ttk.Combobox(f, textvariable=self.v_model, width=30,
                                                   values=["claude-haiku-5-5", "claude-sonnet-5-5"])),
                       ("Second-read model", ttk.Combobox(f, textvariable=self.v_model2, width=30,
                                                          values=["claude-sonnet-5-5", "claude-opus-5-5", "claude-haiku-5-5"])),
                       ("Parallel reads", ttk.Spinbox(f, from_=1, to=32, textvariable=self.v_workers, width=6))]:
            ttk.Label(f, text=lbl).grid(row=r, column=0, sticky="w", pady=4)
            w.grid(row=r, column=1, sticky="w", pady=4); r += 1
        ttk.Checkbutton(f, text="Re-read mismatched / unclear bills with second model",
                        variable=self.v_second).grid(row=r, column=0, columnspan=2, sticky="w", pady=4)

        # --- Tolerance & dates
        f = ttk.Frame(nb, padding=10); nb.add(f, text="Tolerance & Dates")
        self.v_tol_rs = tk.StringVar(value=str(s["tolerance_rs"]))
        self.v_tol_pct = tk.StringVar(value=str(s["tolerance_pct"]))
        self.v_grace = tk.StringVar(value=str(s["date_grace_days"]))
        self.v_sun = tk.BooleanVar(value=s["flag_sunday"])
        self.v_own = tk.StringVar(value=", ".join(s["own_vehicle_modes"]))
        rows = [("Amount tolerance (₹)", self.v_tol_rs), ("Amount tolerance (%)", self.v_tol_pct),
                ("Date grace (days)", self.v_grace), ("Own-vehicle modes (no bills)", self.v_own)]
        for i, (lbl, v) in enumerate(rows):
            ttk.Label(f, text=lbl).grid(row=i, column=0, sticky="w", pady=4)
            ttk.Entry(f, textvariable=v, width=24).grid(row=i, column=1, sticky="w", pady=4)
        ttk.Label(f, text="Tolerance used = higher of ₹ and % of claimed amount.", foreground="#666").grid(
            row=len(rows), column=0, columnspan=2, sticky="w")
        ttk.Checkbutton(f, text="Flag Sunday bills", variable=self.v_sun).grid(row=len(rows) + 1, column=0, sticky="w", pady=4)
        self.v_app = tk.BooleanVar(value=s.get("accept_app_screenshots", True))
        self.v_upi = tk.BooleanVar(value=s.get("accept_payment_screenshots", True))
        self.v_gstc = tk.BooleanVar(value=s.get("check_gst_column", True))
        ttk.Checkbutton(f, text="Accept app screenshots (Uber/Ola/Rapido/Porter)", variable=self.v_app).grid(row=len(rows) + 3, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Checkbutton(f, text="Accept UPI payment screenshots", variable=self.v_upi).grid(row=len(rows) + 4, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Checkbutton(f, text="Warn when GST column has bills without GST", variable=self.v_gstc).grid(row=len(rows) + 5, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Label(f, text="Holidays (one per line, YYYY-MM-DD)").grid(row=len(rows) + 2, column=0, sticky="nw", pady=4)
        self.t_hol = tk.Text(f, width=24, height=6)
        self.t_hol.insert("1.0", "\n".join(s.get("holidays") or []))
        self.t_hol.grid(row=len(rows) + 2, column=1, sticky="w", pady=4)

        # --- Policy
        f = ttk.Frame(nb, padding=10); nb.add(f, text="Policy limits")
        ttk.Label(f, text="Max ₹ per day (0 = no limit). Multi-day trips: limit × days.", foreground="#666").grid(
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
            s["tolerance_rs"] = float(self.v_tol_rs.get())
            s["tolerance_pct"] = float(self.v_tol_pct.get())
            s["date_grace_days"] = int(self.v_grace.get())
            s["flag_sunday"] = self.v_sun.get()
            s["accept_app_screenshots"] = self.v_app.get()
            s["accept_payment_screenshots"] = self.v_upi.get()
            s["check_gst_column"] = self.v_gstc.get()
            s["own_vehicle_modes"] = [m.strip() for m in self.v_own.get().split(",") if m.strip()]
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


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("720x500")
        self.minsize(640, 440)
        self.s = settings.load()
        self.q = queue.Queue()
        self.stop_flag = threading.Event()
        self.worker = None

        pad = {"padx": 12, "pady": 6}
        top = ttk.Frame(self); top.pack(fill="x", **pad)
        ttk.Label(top, text=APP_TITLE, font=("", 15, "bold")).pack(side="left")
        ttk.Button(top, text="⚙ Settings", command=self.open_settings).pack(side="right")

        f = ttk.LabelFrame(self, text="Inputs", padding=10); f.pack(fill="x", **pad)
        self.v_excel, self.v_imgs = tk.StringVar(), tk.StringVar()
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

        self.pb = ttk.Progressbar(self, mode="determinate"); self.pb.pack(fill="x", **pad)
        self.v_status = tk.StringVar(value="Ready")
        ttk.Label(self, textvariable=self.v_status).pack(anchor="w", padx=12)
        self.log = tk.Text(self, height=12, state="disabled", bg="#f7f7f7", relief="flat")
        self.log.pack(fill="both", expand=True, **pad)
        self.result = None
        self.after(150, self.poll)
        if not self.s.get("api_key"):
            self.after(400, lambda: messagebox.showinfo(APP_TITLE, "First time: add your Claude API key in Settings."))

    def open_settings(self):
        SettingsWindow(self, self.s)

    def pick_excel(self):
        p = filedialog.askopenfilename(title="Select expense Excel", filetypes=[("Excel", "*.xlsx *.xls")])
        if p:
            self.v_excel.set(p)

    def pick_imgs(self):
        p = filedialog.askdirectory(title="Select bill images folder")
        if p:
            self.v_imgs.set(p)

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
        self.write("Started")

        def job():
            from engine import Run
            try:
                run = Run(excel, imgs, dict(self.s),
                          progress=lambda d, t, m="": self.q.put(("prog", d, t, m)),
                          log=lambda m: self.q.put(("log", m)), stop_flag=self.stop_flag)
                run.go(out)
                self.q.put(("done", out))
            except Exception as e:
                self.q.put(("err", str(e), traceback.format_exc()))

        self.worker = threading.Thread(target=job, daemon=True)
        self.worker.start()

    def stop(self):
        self.stop_flag.set()
        self.v_status.set("Stopping… (bills read so far are saved and won't be charged again)")

    def poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "prog":
                    _, d, t, msg = m
                    self.pb["maximum"] = max(t, 1); self.pb["value"] = d
                    self.v_status.set(msg)
                elif m[0] == "log":
                    self.write(m[1])
                elif m[0] == "done":
                    self.result = m[1]
                    self.write(f"Saved: {m[1]}")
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

    def open_result(self):
        if self.result and os.path.exists(self.result):
            if sys.platform.startswith("win"):
                os.startfile(self.result)
            elif sys.platform == "darwin":
                os.system(f'open "{self.result}"')
            else:
                os.system(f'xdg-open "{self.result}"')


if __name__ == "__main__":
    App().mainloop()
