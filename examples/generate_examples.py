"""Regenerate the fictional worksheets and CSV examples locally."""
import csv
import json
from pathlib import Path
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent
PROFILE = {
    "version": 1,
    "plan": {"sheet": "Plan", "header_row": 1, "columns": {"id": "Vehicle", "date": "Date", "shift": "Shift", "unit": "Unit"}},
    "actual": {"sheet": "Actual", "header_row": 1, "columns": {"id": "Vehicle ID", "date": "Work date", "shift": "Shift", "unit": "Unit", "status": "Status"}},
    "keys": [{"field": "id", "type": "id"}, {"field": "date", "type": "date"}, {"field": "shift", "type": "shift"}],
    "compare_fields": ["unit"],
    "date_formats": ["%Y-%m-%d", "%d.%m.%Y"],
    "plan_night_date": "start",
    "actual_night_date": "start",
    "shift_aliases": {"day": ["day", "день", "дневная"], "night": ["night", "ночь", "ночная"]},
    "status_field": "status",
    "actual_present": ["present", "worked", "выход", "работал"],
    "actual_no_show": ["no-show", "невыход", "не вышел"],
}
PLAN = [
    ["Vehicle", "Date", "Shift", "Unit"],
    ["0001", "2027-01-02", "day", "Demo A"],
    ["VEH-002", "2027-01-02", "day", "Demo A"],
    ["VEH-003", "2027-01-02", "day", "Demo A"],
    ["VEH-004", "2027-01-02", "night", "Demo A"],
    ["VEH-005", "2027-01-02", "day", "Demo A"],
    ["VEH-006", "2027-01-02", "day", "Demo A"],
]
ACTUAL = [
    ["Vehicle ID", "Work date", "Shift", "Unit", "Status"],
    ["VEH-005", "02.01.2027", "day", "Demo B", "worked"],
    ["VEH-002", "02.01.2027", "day", "Demo A", "невыход"],
    ["0001", "02.01.2027", "день", "Demo A", "present"],
    ["VEH-007", "02.01.2027", "day", "Demo A", "worked"],
    ["VEH-004", "02.01.2027", "ночь", "Demo A", "worked"],
    ["VEH-006", "02.01.2027", "day", "Demo A", "pending"],
]

def main():
    for name, sheet, rows in (("plan", "Plan", PLAN), ("actual", "Actual", ACTUAL)):
        wb = Workbook()
        wb.active.title = sheet
        for row in rows:
            wb.active.append(row)
        wb.save(ROOT / f"{name}.xlsx")
        with (ROOT / f"{name}.csv").open("w", encoding="utf-8-sig", newline="") as out:
            csv.writer(out).writerows(rows)
    (ROOT / "profile.json").write_text(json.dumps(PROFILE, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    csv_profile = json.loads(json.dumps(PROFILE))
    for side in ("plan", "actual"):
        csv_profile[side]["sheet"] = "CSV"
    (ROOT / "profile-csv.json").write_text(json.dumps(csv_profile, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

if __name__ == "__main__":
    main()
