"""Settings: defaults, load/save to a JSON file in the user's app-data folder."""
import json, os, copy

import rules

APP_NAME = "BillValidator"


def app_dir():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base, APP_NAME)
    os.makedirs(d, exist_ok=True)
    return d


# Category folder name -> Excel amount columns.
CATEGORIES = {
    "Business_entertainment": {
        "label": "Business Entertainment",
        "gst_col": "Business Entertainment GST",
        "nongst_col": "Business Entertainment Non-GST",
    },
    "food_expense": {
        "label": "Food",
        "gst_col": "Food Amount GST",
        "nongst_col": "Food Amount Non-GST",
    },
    "Hotel_expense": {
        "label": "Hotel",
        "gst_col": "Hotel Amount GST",
        "nongst_col": "Hotel Amount Non-GST",
    },
    "Local_conv": {
        "label": "Conveyance + Toll",
        # handled specially: toll always needs bills, conveyance only for public modes
        "toll_col": "Toll Tax Amount",
        "conv_col": "Conveyance Amount",
    },
    "miscellaneous_expense": {
        "label": "Postage / Printing",
        "cols": ["Postage and courier", "Printing and Stationary"],
    },
}

GRADES = ["G1", "G2", "G3"]

DEFAULTS = {
    "api_key": "",
    "model": "claude-haiku-5-5",
    "second_read_model": "claude-sonnet-5-5",
    "second_read_on_mismatch": True,
    "workers": 16,
    "max_image_px": 1280,
    "second_read_max_px": 1568,
    "usd_inr": 90.0,             # only for showing the estimated cost in rupees
    "rules_text": rules.DEFAULT_TEXT,
    "rules": rules.DEFAULT_RULES,
    # notes only, they never change the status
    "flag_sunday": True,
    "check_gst_column": True,
    "holidays": [],  # list of "YYYY-MM-DD"
    # daily limit per grade per category folder; 0 = no limit
    "policy": {g: {c: 0 for c in CATEGORIES} for g in GRADES},
    "last_excel": "", "last_images": "", "unfinished": False,
}


def settings_path():
    return os.path.join(app_dir(), "settings.json")


def load():
    s = copy.deepcopy(DEFAULTS)
    p = settings_path()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                user = json.load(f)
            for k, v in user.items():
                if k == "policy" and isinstance(v, dict):
                    for g, row in v.items():
                        s["policy"].setdefault(g, {})
                        s["policy"][g].update(row)
                else:
                    s[k] = v
        except Exception:
            pass
    s["rules"] = rules.clean(s["rules"])
    env_key = os.environ.get("ANTHROPIC_API_KEY")
    if env_key and not s["api_key"]:
        s["api_key"] = env_key
    return s


def save(s):
    with open(settings_path(), "w", encoding="utf-8") as f:
        json.dump(s, f, indent=2)
