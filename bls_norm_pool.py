"""Per-brand norm pool: the study-summary layer behind the norms database.

A study is rolled up to one record per (metric, response-option/box row):
control %, test %, lift, bases, significance, plus brand/methodology metadata.
Norms are derived by grouping these records by brand (family) and metric row —
the average of per-study lifts, with a distribution. Records are keyed by
(study_key, metric, row) so re-saving a study replaces its prior records.
"""

from __future__ import annotations

import json
import os
import re
from statistics import mean, median

_POOL_DIRNAME = "norm_database"
_POOL_FILENAME = "norm_pool.json"


def _pool_dir() -> str:
    base = os.environ.get("BLS_NORMS_DATA_DIR") or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, _POOL_DIRNAME)


def _pool_path() -> str:
    return os.path.join(_pool_dir(), _POOL_FILENAME)


def parse_study_metadata(study_name: str) -> dict:
    """Best-effort quarter/year pulled from the study name (methodology comes
    from the Meta classifier upstream)."""
    name = str(study_name or "")
    quarter = ""
    qmatch = re.search(r"Q\s?([1-4])", name, re.IGNORECASE) or re.search(r"\b([1-4])Q\b", name)
    if qmatch:
        quarter = f"Q{qmatch.group(1)}"
    year = ""
    ymatch = (
        re.search(r"\b(20\d{2})\b", name)
        or re.search(r"['’](\d{2})\b", name)
        or re.search(r"\b(\d{2})Q[1-4]\b", name, re.IGNORECASE)
    )
    if ymatch:
        digits = ymatch.group(1)
        year = digits if len(digits) == 4 else f"20{digits}"
    return {"quarter": quarter, "year": year}


def load_records() -> list[dict]:
    try:
        with open(_pool_path(), "r", encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, list) else []
    except (OSError, ValueError):
        return []


def _record_key(record: dict) -> tuple:
    return (record.get("study_key"), record.get("metric"), record.get("row"))


def save_records(new_records: list[dict]) -> int:
    """Append records, replacing any prior records for the same study/metric/row.
    Returns the total record count after the write."""
    existing = load_records()
    replaced_keys = {_record_key(r) for r in new_records}
    kept = [r for r in existing if _record_key(r) not in replaced_keys]
    combined = kept + new_records
    os.makedirs(_pool_dir(), exist_ok=True)
    with open(_pool_path(), "w", encoding="utf-8") as handle:
        json.dump(combined, handle, indent=1)
    return len(combined)


def remove_study(study_key: str) -> int:
    records = [r for r in load_records() if r.get("study_key") != study_key]
    os.makedirs(_pool_dir(), exist_ok=True)
    with open(_pool_path(), "w", encoding="utf-8") as handle:
        json.dump(records, handle, indent=1)
    return len(records)


def saved_study_keys(family: str | None = None) -> set[str]:
    return {
        r.get("study_key")
        for r in load_records()
        if family is None or r.get("family") == family
        if r.get("study_key")
    }


def families_in_pool() -> list[str]:
    return sorted({r.get("family", "") for r in load_records() if r.get("family")})


def aggregate(family: str | None = None) -> list[dict]:
    """Norm = average of per-study lifts, grouped by (metric, row) within a brand.
    Returns one entry per metric row with mean/median/min/max lift and study count."""
    rows: dict[tuple, list[dict]] = {}
    for record in load_records():
        if family is not None and record.get("family") != family:
            continue
        rows.setdefault((record.get("metric"), record.get("row")), []).append(record)

    def _avg(values):
        nums = [v for v in values if isinstance(v, (int, float))]
        return round(mean(nums), 1) if nums else 0

    out: list[dict] = []
    for (metric, row), recs in rows.items():
        lifts = [r["lift"] for r in recs if isinstance(r.get("lift"), (int, float))]
        if not lifts:
            continue
        orders = [r.get("order") for r in recs if isinstance(r.get("order"), int)]
        out.append({
            "metric": metric,
            "row": row,
            "order": min(orders) if orders else 999,
            "n_studies": len(recs),
            "mean_lift": round(mean(lifts), 1),
            "median_lift": round(median(lifts), 1),
            "min_lift": min(lifts),
            "max_lift": max(lifts),
            "n_significant": sum(1 for r in recs if r.get("significant")),
            "avg_control": _avg([r.get("control_pct") for r in recs]),
            "avg_test": _avg([r.get("test_pct") for r in recs]),
            "avg_control_n": _avg([r.get("control_n") for r in recs]),
            "avg_test_n": _avg([r.get("test_n") for r in recs]),
        })
    out.sort(key=lambda r: (r["metric"], r["order"], r["row"]))
    return out
