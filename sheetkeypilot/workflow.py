"""Shared, non-UI workflow for both CLI and GUI."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from .core import ProfileError, Result, reconcile, validate_profile
from .io import InputError, load_table, write_report

PROFILE_LIMIT = 1024 * 1024


def load_profile(path: str | Path) -> dict:
    file = Path(path).expanduser()
    if not file.is_file():
        raise InputError("Profile JSON file not found")
    if file.stat().st_size > PROFILE_LIMIT:
        raise InputError("Profile JSON exceeds 1 MiB")

    def pairs(items: list[tuple[str, Any]]) -> dict[str, Any]:
        obj: dict[str, Any] = {}
        for key, value in items:
            if key in obj:
                raise ProfileError(f"Duplicate profile property: {key}")
            obj[key] = value
        return obj

    try:
        # Reject duplicate JSON properties; a typo must not silently override a rule.
        payload = json.loads(file.read_text(encoding="utf-8-sig"), object_pairs_hook=pairs)
    except (UnicodeError, json.JSONDecodeError, RecursionError):
        raise ProfileError("Profile must be a valid UTF-8 JSON object") from None
    return validate_profile(payload)


def run_reconciliation(plan_path: str | Path, actual_path: str | Path,
                       profile: dict, output_path: str | Path) -> Result:
    """Read inputs, reconcile, and create one NEW report. Never edit inputs."""
    p = validate_profile(profile)
    output = Path(output_path).expanduser()
    if output.suffix.lower() != ".xlsx":
        raise InputError("Report output must be .xlsx")
    if output.exists() or output.is_symlink():
        raise InputError("Output already exists; choose a different filename")
    if output.resolve() in (Path(plan_path).expanduser().resolve(),
                            Path(actual_path).expanduser().resolve()):
        raise InputError("Report cannot replace an input file")
    plan = load_table(plan_path, p["plan"]["sheet"], p["plan"]["header_row"])
    actual = load_table(actual_path, p["actual"]["sheet"], p["actual"]["header_row"])
    result = reconcile(plan, actual, p)
    write_report(output, result.records(), result.summary(),
                 forbidden_paths=(plan.path, actual.path))
    return result

