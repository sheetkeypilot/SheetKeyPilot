"""Deterministic, explainable reconciliation of local tables."""
from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal
import json
import math
import re
import unicodedata
from typing import Any

from .io import Row, Table

STATUSES = ("confirmed", "explicit_no_show", "missing_actual", "extra_actual",
            "duplicate", "invalid", "unconfirmed", "conflict")
DEFAULT_SHIFTS = {"day": ["day", "день", "дневная"],
                  "night": ["night", "ночь", "ночная"]}
DEFAULT_PRESENT = ["present", "worked", "выход", "работал"]
DEFAULT_NO_SHOW = ["no-show", "невыход", "не вышел"]
FIELD_LIMIT = 32


class ProfileError(ValueError):
    """Invalid or inconsistent reconciliation profile."""


def _text(value: Any) -> str:
    if value is None:
        return ""
    return unicodedata.normalize("NFC", str(value)).strip()


def _token(value: Any) -> str:
    return _text(value).casefold()


def _require_str(value: Any, label: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ProfileError(f"{label} must be a non-empty string")
    return value.strip()


def _aliases(value: Any, label: str) -> list[str]:
    if not isinstance(value, list) or not value or len(value) > 100:
        raise ProfileError(f"{label} must contain 1–100 strings")
    return [_require_str(v, label) for v in value]


def validate_profile(profile: dict) -> dict:
    """Return a validated normalized copy of a version-1 JSON profile."""
    if not isinstance(profile, dict) or type(profile.get("version")) is not int or profile["version"] != 1:
        raise ProfileError("Profile must be an object with integer version=1")
    out: dict[str, Any] = {"version": 1}
    for side in ("plan", "actual"):
        spec = profile.get(side)
        if not isinstance(spec, dict):
            raise ProfileError(f"Missing {side} mapping")
        sheet = spec.get("sheet")
        if sheet is not None:
            sheet = _require_str(sheet, f"{side}.sheet")
        header = spec.get("header_row", 1)
        if type(header) is not int or not 1 <= header <= 500:
            raise ProfileError(f"{side}.header_row must be an integer 1–500")
        cols = spec.get("columns")
        if not isinstance(cols, dict) or not 1 <= len(cols) <= FIELD_LIMIT:
            raise ProfileError(f"{side}.columns must contain 1–{FIELD_LIMIT} mappings")
        normalized_cols: dict[str, str] = {}
        for k, v in cols.items():
            field = _require_str(k, f"{side} field")
            if field in normalized_cols:
                raise ProfileError(f"Duplicate canonical field: {field}")
            normalized_cols[field] = _require_str(v, f"{side}.{field} column")
        if len(set(normalized_cols.values())) != len(normalized_cols):
            raise ProfileError(f"{side} maps one source column to multiple fields")
        out[side] = {"sheet": sheet, "header_row": header, "columns": normalized_cols}

    keys = profile.get("keys")
    if not isinstance(keys, list) or not 1 <= len(keys) <= 8:
        raise ProfileError("keys must contain 1–8 key definitions")
    normalized_keys = []
    for item in keys:
        if not isinstance(item, dict):
            raise ProfileError("Each key definition must be an object")
        k = _require_str(item.get("field"), "key.field")
        kind = item.get("type")
        if kind not in ("id", "date", "shift", "text"):
            raise ProfileError(f"Unsupported key type for {k}: {kind}")
        normalized_keys.append({"field": k, "type": kind})
    key_fields = [x["field"] for x in normalized_keys]
    if len(set(key_fields)) != len(key_fields):
        raise ProfileError("Key fields must be unique")
    if sum(x["type"] == "date" for x in normalized_keys) > 1 or sum(x["type"] == "shift" for x in normalized_keys) > 1:
        raise ProfileError("At most one date key and one shift key are supported")
    out["keys"] = normalized_keys

    compare = profile.get("compare_fields", [])
    if not isinstance(compare, list) or len(compare) > 16:
        raise ProfileError("compare_fields must be a list of up to 16 strings")
    compare = [_require_str(x, "compare field") for x in compare]
    if len(set(compare)) != len(compare) or set(compare) & set(key_fields):
        raise ProfileError("Comparison fields must be unique and separate from keys")
    out["compare_fields"] = compare
    status = _require_str(profile.get("status_field", "status"), "status_field")
    if status in key_fields or status in compare:
        raise ProfileError("status_field must be separate from key and comparison fields")
    out["status_field"] = status

    for side in ("plan", "actual"):
        required = key_fields + compare + ([status] if side == "actual" else [])
        missing = [k for k in required if k not in out[side]["columns"]]
        if missing:
            raise ProfileError(f"{side} lacks mappings for: {', '.join(missing)}")
        night = profile.get(f"{side}_night_date", "start")
        if night not in ("start", "end"):
            raise ProfileError(f"{side}_night_date must be start or end")
        if night == "end" and not {"date", "shift"}.issubset({k["type"] for k in normalized_keys}):
            raise ProfileError("Night end-date normalization requires date and shift keys")
        out[f"{side}_night_date"] = night

    out["date_formats"] = _aliases(profile.get("date_formats", ["%Y-%m-%d", "%d.%m.%Y"]),
                                   "date_formats")
    # Require explicit day/month/year formats; avoid two-digit years, locale-dependent names and
    # silently guessed dates. Additional separators/directives supported only in this small subset.
    if len(out["date_formats"]) > 8:
        raise ProfileError("Use at most 8 date formats")
    for fmt in out["date_formats"]:
        if len(fmt) > 32 or sorted(re.findall(r"%[A-Za-z%]", fmt)) != ["%Y", "%d", "%m"]:
            raise ProfileError(f"Date format must explicitly contain %Y, %m, %d once: {fmt}")

    shifts = profile.get("shift_aliases", DEFAULT_SHIFTS)
    if not isinstance(shifts, dict) or set(shifts) != {"day", "night"}:
        raise ProfileError("shift_aliases must define day and night")
    out["shift_aliases"] = {k: _aliases(shifts[k], f"shift_aliases.{k}") for k in ("day", "night")}
    shift_sets = [{_token(x) for x in out["shift_aliases"][k]} for k in ("day", "night")]
    if shift_sets[0] & shift_sets[1]:
        raise ProfileError("Day and night aliases overlap")

    out["actual_present"] = _aliases(profile.get("actual_present", DEFAULT_PRESENT), "actual_present")
    out["actual_no_show"] = _aliases(profile.get("actual_no_show", DEFAULT_NO_SHOW), "actual_no_show")
    if {_token(x) for x in out["actual_present"]} & {_token(x) for x in out["actual_no_show"]}:
        raise ProfileError("Present and no-show aliases overlap")
    return out


def _normalize_id(value: Any, number_format: str) -> str:
    if value is None or isinstance(value, bool):
        raise ValueError("ID is empty or boolean")
    if isinstance(value, (int, float, Decimal)):
        # Excel's numeric ID values may have lost digits beyond 15 significant decimal digits.
        # Reject rather than claim a precise match. Only simple zero masks are interpreted.
        if isinstance(value, float) and not math.isfinite(value):
            raise ValueError("ID is non-finite")
        try:
            n = int(value)
        except (OverflowError, ValueError):
            raise ValueError("ID is not an integer") from None
        if n != value or abs(n) >= 10**15 or n < 0:
            raise ValueError("Numeric ID is fractional, negative or too long; store IDs as text")
        digits = str(n)
        if re.fullmatch(r"0{1,32}", number_format or ""):
            return digits.zfill(len(number_format))
        # Nontrivial formatting may hide meaningful ID information (literal prefixes, etc.).
        if number_format not in ("", "General", "0", "@"):
            raise ValueError("Numeric ID has unsupported formatting; store IDs as text")
        return digits
    if isinstance(value, (date, datetime)):
        raise ValueError("ID is a date, not an identifier")
    text = _text(value)
    if not text:
        raise ValueError("ID is empty")
    return text


def _normalize_date(value: Any, formats: list[str]) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if not isinstance(value, str) or not value.strip():
        raise ValueError("Date must be an Excel date or text in a configured format")
    parsed = set()
    for fmt in formats:
        try:
            parsed.add(datetime.strptime(value.strip(), fmt).date())
        except ValueError:
            continue
    if len(parsed) != 1:
        raise ValueError("Date is ambiguous" if parsed else "Date does not match configured formats")
    return parsed.pop()


def _value(row: Row, column: str) -> Any:
    if column in row.formula_fields:
        raise ValueError(f"{column}: formula not evaluated (paste values into a separate copy)")
    if column in getattr(row, "error_fields", ()):
        raise ValueError(f"{column}: Excel error value")
    return row.values.get(column)


def _key(row: Row, profile: dict, side: str) -> tuple[str, ...]:
    cols = profile[side]["columns"]
    values: list[str | date] = []
    date_index: int | None = None
    shift_index: int | None = None
    for i, spec in enumerate(profile["keys"]):
        field, kind = spec["field"], spec["type"]
        col = cols[field]
        try:
            value = _value(row, col)
            if kind == "id":
                normalized = _normalize_id(value, row.number_formats.get(col, ""))
            elif kind == "date":
                normalized = _normalize_date(value, profile["date_formats"])
                date_index = i
            elif kind == "shift":
                token = _token(value)
                hits = [k for k, aliases in profile["shift_aliases"].items()
                        if token in {_token(x) for x in aliases}]
                if len(hits) != 1:
                    raise ValueError("Unknown or empty shift alias")
                normalized = hits[0]
                shift_index = i
            else:
                normalized = _text(value)
                if not normalized:
                    raise ValueError("Empty text key")
            values.append(normalized)
        except (ValueError, OverflowError) as exc:
            raise ValueError(f"Key {field} ({col}): {exc}") from None
    if profile[f"{side}_night_date"] == "end" and shift_index is not None and values[shift_index] == "night":
        assert date_index is not None
        day = values[date_index]
        assert isinstance(day, date)
        try:
            values[date_index] = day - timedelta(days=1)
        except OverflowError:
            raise ValueError("Night shift start date is outside the supported range") from None
    return tuple(v.isoformat() if isinstance(v, date) else v for v in values)


@dataclass(frozen=True)
class Finding:
    status: str
    key: tuple[str, ...]
    plan_rows: tuple[Row, ...]
    actual_rows: tuple[Row, ...]
    reason: str


def _json(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, default=str, sort_keys=True)


def _raw(rows: tuple[Row, ...]) -> str:
    # Preserve the source values rather than overwriting them with normalized keys.
    return _json([{"row": row.row_number, "values": row.values,
                   "formulas": row.formula_fields, "errors": getattr(row, "error_fields", ())} for row in rows]) if rows else ""


def _refs(rows: tuple[Row, ...], attr: str) -> str:
    return ", ".join(str(x) for x in dict.fromkeys(getattr(row, attr) for row in rows))


@dataclass(frozen=True)
class Result:
    findings: tuple[Finding, ...]
    plan_count: int
    actual_count: int

    def records(self) -> list[dict[str, Any]]:
        return [
            {
                "Status": f.status,
                "Normalized key": _json(f.key) if f.key else "",
                "Reason": f.reason,
                "Plan file": _refs(f.plan_rows, "source"),
                "Plan sheet": _refs(f.plan_rows, "sheet"),
                "Plan rows": _refs(f.plan_rows, "row_number"),
                "Actual file": _refs(f.actual_rows, "source"),
                "Actual sheet": _refs(f.actual_rows, "sheet"),
                "Actual rows": _refs(f.actual_rows, "row_number"),
                "Plan raw values": _raw(f.plan_rows),
                "Actual raw values": _raw(f.actual_rows),
            }
            for f in self.findings
        ]

    def summary(self) -> dict[str, Any]:
        counts = Counter(f.status for f in self.findings)
        return {"plan_rows": self.plan_count, "actual_rows": self.actual_count,
                "findings": len(self.findings), **{s: counts[s] for s in STATUSES}}


def _group(table: Table, profile: dict, side: str) -> tuple[dict[tuple[str, ...], list[Row]], list[Finding]]:
    groups: dict[tuple[str, ...], list[Row]] = defaultdict(list)
    invalid = []
    for row in table.rows:
        try:
            key = _key(row, profile, side)
        except ValueError as exc:
            invalid.append(Finding("invalid", (), (row,) if side == "plan" else (),
                             (row,) if side == "actual" else (), str(exc)))
        else:
            groups[key].append(row)
    return groups, invalid


def _actual_label(row: Row, p: dict) -> tuple[str, str]:
    col = p["actual"]["columns"][p["status_field"]]
    raw = _value(row, col)
    token = _token(raw)
    if token in {_token(x) for x in p["actual_present"]}:
        return "present", _text(raw)
    if token in {_token(x) for x in p["actual_no_show"]}:
        return "no-show", _text(raw)
    return "unknown", _text(raw)


def _pair(key: tuple[str, ...], plan: tuple[Row, ...], actual: tuple[Row, ...], p: dict) -> Finding:
    def finding(status: str, reason: str) -> Finding:
        return Finding(status, key, plan, actual, reason)
    if len(plan) > 1 or len(actual) > 1:
        return finding("duplicate", f"Non-unique key: {len(plan)} plan row(s), {len(actual)} actual row(s); manual review required")
    try:
        for table_side, rows in (("plan", plan), ("actual", actual)):
            if rows:
                for f in p["compare_fields"]:
                    _value(rows[0], p[table_side]["columns"][f])
        if actual:
            actual_state, label = _actual_label(actual[0], p)
    except ValueError as exc:
        return finding("invalid", str(exc))
    if not actual:
        # A missing row is NOT an explicit no-show.
        return finding("missing_actual", "Planned record has no exact actual match; no-show is not established")
    if not plan:
        return finding("extra_actual", f"Actual record has no planned exact key; reported status: {label or '(blank)'}")
    mismatches = []
    blanks = []
    for field in p["compare_fields"]:
        lhs = _text(_value(plan[0], p["plan"]["columns"][field]))
        rhs = _text(_value(actual[0], p["actual"]["columns"][field]))
        if not lhs or not rhs:
            blanks.append(field)
        elif lhs != rhs:
            mismatches.append(field)
    if mismatches:
        return finding("conflict", f"Compared field(s) differ: {', '.join(mismatches)}; reported status: {label or '(blank)'}")
    if actual_state == "no-show":
        reason = "Actual status explicitly mapped to no-show"
        if blanks:
            reason += "; incomplete comparison fields: " + ", ".join(blanks)
        return finding("explicit_no_show", reason)
    if actual_state == "unknown":
        return finding("unconfirmed", f"Actual status unknown or empty: {label or '(blank)'}; manual review required")
    if blanks:
        return finding("unconfirmed", f"Comparison field(s) missing: {', '.join(blanks)}")
    return finding("confirmed", "Exact unique key; actual status mapped to present; comparison fields agree")


def reconcile(plan_table: Table, actual_table: Table, profile: dict) -> Result:
    """Match records by exact, typed composite key; refuse ambiguous matches.

    No fuzzy matching, inference from blank records, writes, or Excel calculation.
    Duplicate groups remain one finding with all source rows, not fabricated pairs.
    """
    p = validate_profile(profile)
    for side, table in (("plan", plan_table), ("actual", actual_table)):
        missing = set(p[side]["columns"].values()) - set(table.headers)
        if missing:
            raise ProfileError(f"{side} mapped column(s) not found: {', '.join(sorted(missing))}")
    pg, pi = _group(plan_table, p, "plan")
    ag, ai = _group(actual_table, p, "actual")
    findings = [
        _pair(key, tuple(pg.get(key, ())), tuple(ag.get(key, ())), p)
        for key in sorted(pg.keys() | ag.keys())
    ]
    findings.extend(pi)
    findings.extend(ai)
    # Every input row is represented exactly once; a group can represent multiple rows.
    return Result(tuple(findings), len(plan_table.rows), len(actual_table.rows))

