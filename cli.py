"""Command-line run (used for testing): python cli.py EXCEL IMAGES_DIR OUT.xlsx [--limit-emps N] [--no-second]"""
import sys, argparse, os
import settings
from engine import Run

ap = argparse.ArgumentParser()
ap.add_argument("excel"); ap.add_argument("images"); ap.add_argument("out")
ap.add_argument("--key-file"); ap.add_argument("--workers", type=int)
ap.add_argument("--only-emps", help="comma list of employee folder names to restrict to")
ap.add_argument("--no-second", action="store_true")
a = ap.parse_args()

s = settings.load()
if a.key_file:
    s["api_key"] = open(a.key_file).read().strip()
if a.workers:
    s["workers"] = a.workers
if a.no_second:
    s["second_read_on_mismatch"] = False

run = Run(a.excel, a.images, s, progress=lambda d, t, m="": print(f"\r{m}", end="", flush=True), log=print)
if a.only_emps:
    keep = {e.strip().upper() for e in a.only_emps.split(",")}
    orig_load = run.load
    def load():
        orig_load()
        run.bills = [b for b in run.bills if b["emp"] in keep]
        run.df = run.df[run.df["_key"].str.split("|").str[0].isin(keep)].copy()
        print(f"\nRestricted to {len(run.df)} rows, {len(run.bills)} bills")
    run.load = load
run.go(a.out)
print("\nSaved", a.out)
