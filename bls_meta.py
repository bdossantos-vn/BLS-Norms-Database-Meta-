"""Meta study classification: family, methodology (SE/NE), and Meta scope.

Drives the study picker and norm metadata. Family + non-Meta rules are loaded
from ``meta_family_settings.json`` (with the defaults below as a fallback), so the
allowlist can be tuned without code changes.
"""

from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass

_SETTINGS_FILENAME = "meta_family_settings.json"

DEFAULT_META_FAMILY_SETTINGS: dict = {
    "non_meta_prefixes": ["Zillow"],
    "families": [
        {"name": "Ray-Ban Meta", "prefixes": ["RBMCP", "RBMA", "RBM"]},
        {"name": "Oakley Meta", "prefixes": ["OOM", "OM"]},
        {"name": "Meta Quest", "prefixes": ["MQCP", "MQA", "MQ"]},
        {"name": "Facebook", "prefixes": ["FoA FB", "FoA", "FB"]},
        {"name": "HoM", "prefixes": ["HoM"]},
        {"name": "MRDB", "prefixes": ["MRBD", "MRDB"]},
        {"name": "Meta Store", "prefixes": ["Meta Store"]},
        {"name": "Meta AI", "prefixes": ["Meta AI"]},
    ],
}

UNKNOWN_FAMILY = "Other Meta"
METHODOLOGY_SE = "SE"
METHODOLOGY_NE = "NE"
METHODOLOGY_UNKNOWN = "Unknown"


@dataclass(frozen=True)
class StudyClassification:
    is_meta: bool
    family: str
    methodology: str


def _settings_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), _SETTINGS_FILENAME)


def load_meta_family_settings() -> dict:
    """Load the family/scope config, falling back to the built-in defaults."""
    try:
        with open(_settings_path(), "r", encoding="utf-8") as handle:
            data = json.load(handle)
        if isinstance(data, dict) and data.get("families"):
            return data
    except (OSError, ValueError):
        pass
    return DEFAULT_META_FAMILY_SETTINGS


def _normalize(value: object) -> str:
    return str(value or "").strip()


def _matches_prefix(name: str, prefix: str) -> bool:
    """Word-boundary prefix match so 'OM' does not match 'OOM' or 'MOM'."""
    prefix = prefix.strip()
    if not prefix:
        return False
    pattern = r"^" + re.escape(prefix) + r"(?=\b|[\s'/_-])"
    return re.match(pattern, name, flags=re.IGNORECASE) is not None


def detect_methodology(survey_name: str) -> str:
    """Return SE / NE / Unknown based on tokens in the study name."""
    name = _normalize(survey_name)
    has_se = re.search(r"\bSE\b", name, flags=re.IGNORECASE) is not None
    has_ne = re.search(r"\bNE\b", name, flags=re.IGNORECASE) is not None
    if has_se and not has_ne:
        return METHODOLOGY_SE
    if has_ne and not has_se:
        return METHODOLOGY_NE
    return METHODOLOGY_UNKNOWN


def classify_study(survey_name: str, settings: dict | None = None) -> StudyClassification:
    """Classify a survey name into Meta scope, family, and methodology."""
    settings = settings or load_meta_family_settings()
    name = _normalize(survey_name)

    for prefix in settings.get("non_meta_prefixes", []):
        if _matches_prefix(name, prefix):
            return StudyClassification(False, UNKNOWN_FAMILY, detect_methodology(name))

    for family in settings.get("families", []):
        family_name = family.get("name", UNKNOWN_FAMILY)
        for prefix in family.get("prefixes", []):
            if _matches_prefix(name, prefix):
                return StudyClassification(True, family_name, detect_methodology(name))

    # Unrecognized prefix: treat as Meta (broad scope) but family unknown.
    return StudyClassification(True, UNKNOWN_FAMILY, detect_methodology(name))


def is_meta_study(survey_name: str, settings: dict | None = None) -> bool:
    return classify_study(survey_name, settings).is_meta
