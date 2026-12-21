"""Company rules. HR edits plain text; Claude turns it into exact values once, when it is saved.

Amounts, dates and KM are then checked by normal code (exact, free). Anything in the text that does not fit
one of the fixed values goes to `extra_rules`, which Claude applies to each claim during a run.
"""
import copy

DEFAULT_TEXT = """1. Duplicate bills: if the same bill is claimed by more than one employee, reject both entries.
2. Bill date: must be the same as the claim date. For outstation claims, any date from the From Date to the To Date (inclusive) is fine.
3. Unreadable bills: reject if the bill is blurry. Reject if the date is not mentioned on the bill.
4. Handwritten bills are accepted, except for items that need an original invoice: gold, silver, jewellery.
5. Car is Rs 8 per km and Bike is Rs 4 per km. No bill is needed.
6. If Manual KM is higher than Google KM, put the claim on Hold. Extra KM allowed: 0%.
7. MWA (Market Working Allowance) needs no bill.
8. Auto/rickshaw: no bill is needed up to Rs 800 per day. Above Rs 800 a bill is required.
9. Toll: a bill is always required.
10. Amount: approve if the claim is not more than Rs 15 above the bill total, or if the bill total is higher than the claim.
11. UPI payment screenshots are accepted. The claim remark must say what the money was spent on, otherwise Hold.
12. Sunday claims are allowed if attendance is marked for that day.
"""

DEFAULT_RULES = {
    "tolerance_rs": 15.0,
    "auto_no_bill_limit_per_day": 800.0,
    "car_rate_per_km": 8.0,
    "bike_rate_per_km": 4.0,
    "extra_km_allowed_percent": 0.0,
    "higher_km_action": "hold",
    "date_grace_days": 0,
    "toll_bill_required": True,
    "duplicate_action": "reject",
    "blurry_action": "reject",
    "missing_date_action": "reject",
    "handwritten_action": "accept",
    "upi_screenshot_action": "accept",
    "original_invoice_items": ["gold", "silver", "jewellery"],
    "extra_rules": [],
}

_A3 = {"type": "string", "enum": ["accept", "hold", "reject"]}
_N, _B, _L = {"type": "number"}, {"type": "boolean"}, {"type": "array", "items": {"type": "string"}}
_PROPS = {
    "tolerance_rs": _N, "auto_no_bill_limit_per_day": _N, "car_rate_per_km": _N, "bike_rate_per_km": _N,
    "extra_km_allowed_percent": _N, "higher_km_action": _A3, "date_grace_days": {"type": "integer"},
    "toll_bill_required": _B, "duplicate_action": _A3, "blurry_action": _A3, "missing_date_action": _A3,
    "handwritten_action": _A3, "upi_screenshot_action": _A3, "original_invoice_items": _L, "extra_rules": _L,
}
SCHEMA = {"type": "object", "properties": _PROPS, "required": list(_PROPS), "additionalProperties": False}

_PROMPT = """HR at an Indian company wrote the expense rules below. Convert them to the JSON fields.

- Each fixed field takes its value from the text. If the text says nothing about a field, use the default.
- *_action fields: what happens to the claim when that situation is found.
- date_grace_days: how many days a bill date may differ from the allowed dates.
- original_invoice_items: items for which a handwritten bill is not enough.
- extra_rules: every rule, or part of a rule, that the fixed fields cannot fully express, one complete sentence each,
  keeping HR's meaning. Include which action to take (approve, hold or reject).
- Do NOT put a rule in extra_rules if it only restates a fixed field or one of these behaviours, which the tool already has:
  outstation claims accept bill dates from From Date to To Date inclusive; car, bike and MWA need no bill;
  a bill total higher than the claim is fine; a UPI screenshot needs a claim remark saying what was bought, else hold;
  Sunday claims are allowed with a reminder to check attendance; duplicates are found across employees.

Defaults: {defaults}

<rules>
{text}
</rules>"""


def clean(r):
    """Fill gaps and coerce types, so a bad value can never reach the checks."""
    out = copy.deepcopy(DEFAULT_RULES)
    for k, default in DEFAULT_RULES.items():
        if k not in (r or {}):
            continue
        v = r[k]
        if k.endswith("_action"):
            if v in ("accept", "hold", "reject"):
                out[k] = v
        elif isinstance(default, bool):
            out[k] = bool(v)
        elif isinstance(default, list):
            out[k] = [str(x).strip() for x in v if str(x).strip()]
        else:
            n = float(v)
            if n < 0:
                raise ValueError(f"{k.replace('_', ' ')} cannot be negative")
            out[k] = int(n) if isinstance(default, int) else n
    return out


def compile_text(api, text, model):
    if text.strip() == DEFAULT_TEXT.strip():
        return copy.deepcopy(DEFAULT_RULES)
    import json
    prompt = _PROMPT.format(defaults=json.dumps(DEFAULT_RULES), text=text.strip())
    return clean(api.call(model, [{"type": "text", "text": prompt}], SCHEMA, max_tokens=8000, effort="medium"))


def describe(r):
    """What the tool understood, in plain words, for HR to confirm."""
    act = {"accept": "Accept", "hold": "Hold", "reject": "Reject"}
    lines = [
        f"Amount tolerance: Rs {r['tolerance_rs']:g}",
        f"Auto without bill: up to Rs {r['auto_no_bill_limit_per_day']:g} per day",
        f"Rate per km: Car Rs {r['car_rate_per_km']:g}, Bike Rs {r['bike_rate_per_km']:g}",
        f"Manual KM above Google KM (more than {r['extra_km_allowed_percent']:g}% extra): {act[r['higher_km_action']]}",
        "Bill date: " + ("exact dates only" if not r["date_grace_days"] else f"{r['date_grace_days']} day(s) either side allowed"),
        f"Toll bill required: {'Yes' if r['toll_bill_required'] else 'No'}",
        f"Same bill from two employees: {act[r['duplicate_action']]}",
        f"Blurry bill: {act[r['blurry_action']]}",
        f"No date on bill: {act[r['missing_date_action']]}",
        f"Handwritten bill: {act[r['handwritten_action']]}",
        f"UPI screenshot: {act[r['upi_screenshot_action']]}",
        "Original invoice needed for: " + (", ".join(r["original_invoice_items"]) or "nothing"),
    ]
    lines += ["", "Extra rules, checked by AI on every claim:"] + [f"  - {x}" for x in r["extra_rules"]] if r["extra_rules"] \
        else ["", "Extra rules: none"]
    return "\n".join(lines)
