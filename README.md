# Expense Bill Checker

Windows tool for HR: matches field expense bill images against the monthly expense Excel using Claude vision.

**Use:** download `ExpenseBillChecker.exe` from Releases → open → ⚙ Settings → paste Claude API key → select the expense Excel and the bill images folder (`EMPCODE/YYYY-MM-DD/category/*.jpg`) → Run. Output `<excel>_CHECKED_<time>.xlsx` is saved next to the Excel.

Settings, cache and duplicate history live in `%APPDATA%\BillValidator`. Bills already read are never charged again.
