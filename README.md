# Expense Bill Checker

Windows tool for HR: checks employee expense claims against their bill images using Claude.

**Use:** download `ExpenseBillChecker.exe` from Releases, open it, and add the Claude API key in Settings. Select the expense Excel (`.xlsx`) and the bill images folder (`EMPCODE/YYYY-MM-DD/category/*.jpg`), then press Run check.

**Result:** `<excel>_CHECKED_<time>.xlsx`, saved next to the Excel. The first sheet is unchanged. The second sheet has **Status** (Approved / Rejected / Hold - Manual Review) and **Reason for Rejection / Remarks** at the far right.

- **Rules**: edit the rules in plain English. "Check rules" shows how the tool understood them before you save.
- **Hold - Manual Review**: shows each held claim beside its bill. Approve or Reject updates the result Excel (close it in Excel first).
- **Stop / Resume**: bills already read are saved and not charged again.
- **Usage**: tokens and estimated cost for each run and for the month.

Settings, saved answers, usage and duplicate history are in `%APPDATA%\BillValidator`.

Tests (no API key needed): `python -m unittest discover tests`
