"""Regression cases built entirely from fictional records."""
from collections import Counter
import copy
import hashlib
import json
from pathlib import Path
import subprocess
import sys

import pytest
from openpyxl import Workbook, load_workbook
from sheetkeypilot.core import reconcile
from sheetkeypilot.io import Row, Table, load_table, write_report
from sheetkeypilot.workflow import run_reconciliation

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"
PROFILE = json.loads((EXAMPLES / "profile.json").read_text(encoding="utf-8"))
PLAN_HEADERS = ("Vehicle", "Date", "Shift", "Unit")
ACTUAL_HEADERS = ("Vehicle ID", "Work date", "Shift", "Unit", "Status")


def table(side, records, formula_fields=(), formats=None):
    headers = PLAN_HEADERS if side == "Plan" else ACTUAL_HEADERS
    return Table(Path(side + ".xlsx"), side, headers, tuple(
        Row(side + ".xlsx", side, index, dict(zip(headers, record)),
            formula_fields=formula_fields, number_formats=formats or {})
        for index, record in enumerate(records, 2)
    ))


def compare(plan, actual, profile=None):
    return reconcile(table("Plan", plan), table("Actual", actual), copy.deepcopy(profile or PROFILE))


def statuses(result):
    return Counter(f.status for f in result.findings)


def planned(vehicle="V-01", date="2027-01-02", shift="day", unit="Demo A"):
    return [vehicle, date, shift, unit]


def fact(vehicle="V-01", date="02.01.2027", shift="день", unit="Demo A", status="worked"):
    return [vehicle, date, shift, unit, status]


def test_demo_all_statuses():
    result = reconcile(load_table(EXAMPLES / "plan.xlsx", "Plan"),
                       load_table(EXAMPLES / "actual.xlsx", "Actual"), PROFILE)
    assert statuses(result) == {"confirmed": 2, "explicit_no_show": 1, "missing_actual": 1,
                                "extra_actual": 1, "conflict": 1, "unconfirmed": 1}
    assert all(f.reason for f in result.findings)


def test_order_independent():
    result = compare([planned("A"), planned("B")], [fact("B"), fact("A")])
    assert statuses(result) == {"confirmed": 2}
    assert all(f.plan_rows[0].row_number != f.actual_rows[0].row_number for f in result.findings)


def test_preserve_text_leading_zeros():
    result = compare([planned("0007"), planned("7")], [fact("7"), fact("0007")])
    assert statuses(result) == {"confirmed": 2}
    assert len({f.key for f in result.findings}) == 2


def test_empty_key_and_invalid_date():
    result = compare([planned(""), planned("V", date="32.13.2027")], [])
    assert statuses(result) == {"invalid": 2}


def test_duplicates_not_silently_matched():
    result = compare([planned("A"), planned("A"), planned("B")], [fact("A"), fact("B"), fact("B")])
    assert statuses(result) == {"duplicate": 2}
    assert sum(len(f.plan_rows) for f in result.findings) == 3
    assert sum(len(f.actual_rows) for f in result.findings) == 3


def test_missing_is_not_no_show():
    result = compare([planned("A"), planned("B")], [fact("A", status="невыход")])
    assert statuses(result) == {"missing_actual": 1, "explicit_no_show": 1}


def test_extra_actual():
    assert statuses(compare([], [fact()])) == {"extra_actual": 1}


def test_mismatching_comparison_fields():
    assert statuses(compare([planned()], [fact(unit="Demo B")])) == {"conflict": 1}


@pytest.mark.parametrize("data", [fact(unit=""), fact(status=""), fact(status="pending")])
def test_unconfirmed(data):
    assert statuses(compare([planned()], [data])) == {"unconfirmed": 1}


def test_night_shift_end_date_mapping():
    profile = copy.deepcopy(PROFILE)
    profile["actual_night_date"] = "end"
    result = compare([planned(shift="night")], [fact(date="03.01.2027", shift="ночь")], profile)
    assert statuses(result) == {"confirmed": 1}


@pytest.mark.parametrize("field,index", [("Vehicle ID", 0), ("Unit", 3), ("Status", 4)])
def test_formula_inputs_are_invalid(tmp_path, field, index):
    wb = Workbook()
    wb.active.title = "Actual"
    wb.active.append(ACTUAL_HEADERS)
    record = fact()
    record[index] = "=1+1"
    wb.active.append(record)
    file = tmp_path / "formula.xlsx"
    wb.save(file)
    actual = load_table(file, "Actual")
    assert field in actual.rows[0].formula_fields
    result = reconcile(table("Plan", []), actual, PROFILE)
    assert statuses(result) == {"invalid": 1}


def test_xlsx_formula_safe_export(tmp_path):
    output = tmp_path / "safe.xlsx"
    write_report(output, [{"User controlled": "=1+1", "Other": "+SUM(1,1)"}], {"Total": 1})
    wb = load_workbook(output, data_only=False)
    try:
        cells = [c for ws in wb.worksheets for row in ws for c in row if isinstance(c.value, str)]
        found = [c for c in cells if "1+1" in c.value or "SUM(1,1)" in c.value]
        assert len(found) == 2
        assert all(c.data_type != "f" for c in found)
    finally:
        wb.close()


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_input_immutable_and_output_protected(tmp_path):
    plan = EXAMPLES / "plan.xlsx"
    actual = EXAMPLES / "actual.xlsx"
    before = sha(plan), sha(actual)
    report = tmp_path / "report.xlsx"
    result = run_reconciliation(plan, actual, PROFILE, report)
    assert statuses(result)["confirmed"] == 2
    assert report.is_file()
    assert before == (sha(plan), sha(actual))
    report_hash = sha(report)
    with pytest.raises((ValueError, FileExistsError, OSError)):
        run_reconciliation(plan, actual, PROFILE, report)
    assert sha(report) == report_hash
    with pytest.raises((ValueError, FileExistsError, OSError)):
        run_reconciliation(plan, actual, PROFILE, plan)
    assert before == (sha(plan), sha(actual))


def test_cli_and_csv(tmp_path):
    args = [sys.executable, "-m", "sheetkeypilot", "check", "--plan", str(EXAMPLES / "plan.csv"),
            "--actual", str(EXAMPLES / "actual.csv"), "--profile", str(EXAMPLES / "profile-csv.json"),
            "--output", str(tmp_path / "cli.xlsx")]
    process = subprocess.run(args, cwd=ROOT, capture_output=True, text=True)
    assert process.returncode == 0, process.stdout + process.stderr
    assert (tmp_path / "cli.xlsx").is_file()
    assert subprocess.run(args, cwd=ROOT, capture_output=True).returncode == 2


def test_excel_simple_zero_padding():
    plan = table("Plan", [planned(7)], formats={"Vehicle": "0000"})
    actual = table("Actual", [fact("0007")])
    result = reconcile(plan, actual, PROFILE)
    assert statuses(result) == {"confirmed": 1}


def test_overlapping_status_aliases_rejected():
    profile = copy.deepcopy(PROFILE)
    profile["actual_present"].append("невыход")
    with pytest.raises(ValueError):
        compare([planned()], [fact()], profile)


def test_ambiguous_date_not_guessed():
    profile = copy.deepcopy(PROFILE)
    profile["date_formats"] = ["%d/%m/%Y", "%m/%d/%Y", "%Y-%m-%d"]
    result = compare([planned(date="2027-01-02")], [fact(date="01/02/2027", shift="day")], profile)
    assert statuses(result) == {"missing_actual": 1, "invalid": 1}


def test_unmatched_plan_formula_not_silently_accepted():
    plan = table("Plan", [planned(unit="=1+1")], formula_fields=("Unit",))
    result = reconcile(plan, table("Actual", []), PROFILE)
    assert statuses(result) == {"invalid": 1}


@pytest.mark.parametrize("index,field", [(0, "Vehicle ID"), (3, "Unit"), (4, "Status")])
def test_excel_error_value_invalid(tmp_path, index, field):
    wb = Workbook()
    wb.active.title = "Actual"
    wb.active.append(ACTUAL_HEADERS)
    record = fact()
    record[index] = "#DIV/0!"
    wb.active.append(record)
    file = tmp_path / "error.xlsx"
    wb.save(file)
    actual = load_table(file, "Actual")
    assert field in actual.rows[0].error_fields
    result = reconcile(table("Plan", []), actual, PROFILE)
    assert statuses(result) == {"invalid": 1}


def test_duplicate_json_property_rejected(tmp_path):
    from sheetkeypilot.workflow import load_profile
    path = tmp_path / "profile.json"
    payload = json.dumps(PROFILE).replace('"version": 1', '"version": 1, "version": 1')
    path.write_text(payload, encoding="utf-8")
    with pytest.raises(ValueError, match="Duplicate profile property"):
        load_profile(path)


def test_malformed_csv_shape_rejected(tmp_path):
    path = tmp_path / "bad.csv"
    path.write_text("ID,Status\n001,worked,unexpected\n", encoding="utf-8")
    with pytest.raises(ValueError):
        load_table(path, "CSV")
