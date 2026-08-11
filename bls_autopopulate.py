"""Auto-population engine for Meta BLS studies.

Meta studies share a tight, repeating metric vocabulary (BLOCK_DESCRIPTION).
This module normalizes those labels — stripping family tags (OM, RBM, MRBD, MQ,
FoA, WRBLS, B2S), `i`-prefixes, and whitespace — and matches them to a canonical
catalog so a study can be set up with no manual audit. Anything the catalog does
not recognize is returned with role ``review`` for one-time human assignment;
once assigned it is remembered, so each study type is audited at most once.

The catalog lives in ``meta_norm_catalog.json`` (falling back to the defaults
here). It is a PROPOSAL meant to be reviewed/edited — norm naming and grouping
are domain decisions.
"""

from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass

_CATALOG_FILENAME = "meta_norm_catalog.json"

# Roles a metric can take.
ROLE_NORM = "norm"          # contributes to norm tables / database
ROLE_FILTER = "filter"      # demographic / metadata cut, not a norm
ROLE_SCREENER = "screener"  # qualification question, excluded
ROLE_OPEN_END = "open_end"  # free-text, excluded from norms
ROLE_REVIEW = "review"      # unrecognized — needs one-time human decision

# Question types (mirror app QUESTION_TYPES).
TYPE_SCALE = "Scale / Likert"
TYPE_MULTI = "Multi-Select"
TYPE_SINGLE = "Single-Select"
TYPE_OPEN = "Open-End Text"

# Family tokens stripped from the start or end of a label before matching, so
# "Brand Sentiment OM" and "RBM Purchase Intent" reduce to the core metric.
_FAMILY_TOKENS = [
    "rbmcp", "rbma", "rbm", "oom", "om", "mqcp", "mqa", "mq", "mrbd", "mrdb",
    "foa b2s", "foa", "fb", "hom", "wrbls", "b2s", "meta",
]


@dataclass(frozen=True)
class MetricClassification:
    raw_label: str
    canonical: str          # canonical norm name (or normalized label if review)
    role: str
    question_type: str | None
    box_score: str | None   # e.g. "T2B" or None
    denominator: str | None
    source: str             # how it was classified (for transparency)


# Default canonical catalog. Each entry: canonical -> attributes.
# `aliases` are normalized strings that also map to this canonical metric.
DEFAULT_CATALOG: dict = {
    "norms": {
        "Brand Sentiment": {"type": TYPE_SCALE, "box": "T2B", "denominator": "Total answering",
                            "aliases": ["brand sentiment"]},
        "Purchase Intent": {"type": TYPE_SCALE, "box": "T2B", "denominator": "Total answering",
                            "aliases": ["purchase intent", "pi", "pi headset"]},
        "Brand Advocacy": {"type": TYPE_SCALE, "box": "T2B", "denominator": "Total answering",
                           "aliases": ["brand advocacy"]},
        "Brand Retention": {"type": TYPE_SCALE, "box": "T2B", "denominator": "Total answering",
                            "aliases": ["retention", "brand retention", "retention n12m",
                                        "stated retention n12m", "stated usage n12m",
                                        "usage likelihood"]},
        "Brand Awareness": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                            "aliases": ["brand awareness"]},
        "Awareness": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                      "aliases": ["awareness", "device awareness", "mq awareness"]},
        "Product Awareness": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                              "aliases": ["product awareness"]},
        "Feature Awareness": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                              "aliases": ["feature awareness"]},
        "Consideration": {"type": TYPE_MULTI, "box": None, "denominator": "Total sample",
                          "aliases": ["consideration", "device consideration", "mq consideration",
                                      "headset consideration"]},
        "Category Interest": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["category interest", "vr interest", "vr headset interest",
                                          "headset interest", "ai interest"]},
        "AI Glass Interest": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["ai glass interest", "ai glasses interest"]},
        "Leadership": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                       "aliases": ["leadership"]},
        "Perception: Tech Leadership": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                        "aliases": ["perception: tech leadership", "tech leadership"]},
        "Perception: Style Leadership": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                         "aliases": ["perception: style leadership", "style leadership"]},
        "Perception: Culture Relevance": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                          "aliases": ["perception: culture relevance", "culture relevance"]},
        "Brand Perceptions": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["brand perceptions"]},
        "Campaign Sentiment": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                               "aliases": ["campaign sentiment", "campaign effectiveness"]},
        "Content Sentiment": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["content sentiment"]},
        "Ad Recall": {"type": TYPE_SINGLE, "box": None, "denominator": "Total sample",
                      "aliases": ["ad recall", "ad recall - mq", "aided ad recall"]},
        # Brand/app relevance scale ("How relevant is <brand> to you").
        "Relevance": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                      "aliases": ["relevance", "app relevance", "fb relevance"]},
        # Content relevance scale ("<brand> has content relevant to me").
        "Content Relevance": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["content relevance", "mq content relevance", "gc relevance"]},
        # Facebook perception battery — each statement is its own distinct norm.
        "Perception: Changing": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                 "aliases": ["perceptions: changing", "perception - changing"]},
        "Perception: Content Relevance": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                          "aliases": ["perceptions: content relevance", "perception - content relevance"]},
        "Perception: Control": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                "aliases": ["perceptions: control", "perception - control"]},
        "Perception: Roots": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["perceptions: roots", "perception - roots"]},
        "Perception: Useful": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                               "aliases": ["perceptions: useful", "perception - useful"]},
        "Perception: Connection": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                   "aliases": ["perceptions: connection", "perception - connection",
                                               "perception - connections"]},
        "Perception: Campus": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                               "aliases": ["perceptions: campus"]},
        "Perception: Pokes": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["perceptions: pokes"]},
        # Meta Quest content / creator / title scales.
        "MQ Content Quality": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                               "aliases": ["mq content quality"]},
        "Creator Influence": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["creator influence", "creator impact", "content impact on purchase"]},
        "Content Influence": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["content impact on usage", "creator relevance",
                                          "social content relevance"]},
        "Game/App Purchase Intent": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                     "aliases": ["game_app purchase intent", "title purchase intent",
                                                 "game/app consideration"]},
        "Title Awareness": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                            "aliases": ["title awareness"]},
        "Title Exclusivity Awareness": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                                        "aliases": ["title exclusivity awareness"]},
        "Title Relevance": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                            "aliases": ["title relevance"]},
        "Title Recommendation": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                 "aliases": ["title recommendation"]},
        "Title Purchase Consideration": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                         "aliases": ["title purchase consideration"]},
        # Meta AI perception attributes — each its own scale norm. (Note: the
        # leading "Meta" is stripped during normalization, so keys are "ai ...".)
        "Meta AI Connections": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                                "aliases": ["ai connections"]},
        "Meta AI Creativity": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                               "aliases": ["ai creativity"]},
        "Meta AI Enhances": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                             "aliases": ["ai enhances"]},
        "Meta AI Growth": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                           "aliases": ["ai growth"]},
        "Meta AI Relevance": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                              "aliases": ["ai relevance"]},
        "Meta AI Trust": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                          "aliases": ["ai trust"]},
        "Meta AI Utility": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                            "aliases": ["ai utility"]},
        # Other recurring scale / multi norms.
        "Action Intent": {"type": TYPE_SCALE, "box": None, "denominator": "Total answering",
                          "aliases": ["action intent"]},
        "AI Leadership": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                          "aliases": ["ai leadership"]},
        # Recurring diagnostic norms (kept as norms per methodology), with label
        # variants merged so they aggregate into one norm.
        "Affiliate Usage": {"type": TYPE_SINGLE, "box": None, "denominator": "Total sample",
                            "aliases": ["affiliate usage"]},
        "Affiliate Reasons": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                              "aliases": ["affiliate reasons", "aff rsns"]},
        "Affiliate Motivators": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                                 "aliases": ["affiliate motivators"]},
        "Purchase Drivers": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                             "aliases": ["purchase motivators", "headset purchase motivators",
                                         "factors impact purchase", "feature impact on pi",
                                         "feature choice", "content importance"]},
        "Usage Reasons": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                          "aliases": ["usage reasons", "primary reason - usage", "usage primary reason"]},
        "Usage Barriers": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                           "aliases": ["usage barriers", "primary reason - non-usage", "non-usage rsn"]},
        "First Heard Source": {"type": TYPE_SINGLE, "box": None, "denominator": "Total answering",
                               "aliases": ["first aware", "first source", "first awareness"]},
        "Learnings": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                      "aliases": ["learnings", "learn next"]},
        "Influential Content": {"type": TYPE_MULTI, "box": None, "denominator": "Total answering",
                                "aliases": ["influential content", "infl content"]},
    },
    "filters": {
        "aliases": ["age", "gender", "country confirmation", "relationship status", "parent",
                    "student", "ownership", "product ownership", "mq ownership", "usage",
                    "product usage", "twitch user"],
    },
    "screeners": {
        "aliases": ["social content screener", "content screener", "media consumption",
                    "social content consumption"],
        "keywords": ["screener", "screening", "screen"],
    },
    "open_ends": {
        "aliases": ["campaign likes", "campaign dislikes", "likes", "dislikes"],
        # Only genuinely free-text labels here. Closed "reasons/motivators/barriers"
        # questions (which have countable options) are promoted to norms data-driven.
        "keywords": ["likes", "dislikes", " oe", "open end", "open-end", "verbatim", "transcript"],
    },
}


_OVERRIDES_FILENAME = "meta_overrides.json"


def _catalog_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), _CATALOG_FILENAME)


def _overrides_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), _OVERRIDES_FILENAME)


def load_overrides() -> dict:
    """User overrides keyed by normalized metric label. Each value is either
    {"action": "exclude"} or {"action": "norm", "canonical", "type", "box",
    "denominator"}. These take precedence over all auto-classification."""
    try:
        with open(_overrides_path(), "r", encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_override(label: str, override: dict | None) -> None:
    """Persist (or clear, when override is None) a reusable override rule for a
    metric label. Keyed by the normalized label so it applies to every study."""
    overrides = load_overrides()
    key = normalize_label(label)
    if not key:
        return
    if override is None:
        overrides.pop(key, None)
    else:
        overrides[key] = override
    with open(_overrides_path(), "w", encoding="utf-8") as handle:
        json.dump(overrides, handle, indent=2, sort_keys=True)


def clear_overrides() -> None:
    """Remove all override rules."""
    with open(_overrides_path(), "w", encoding="utf-8") as handle:
        json.dump({}, handle)


def load_catalog() -> dict:
    try:
        with open(_catalog_path(), "r", encoding="utf-8") as handle:
            data = json.load(handle)
        if isinstance(data, dict) and data.get("norms"):
            return data
    except (OSError, ValueError):
        pass
    return DEFAULT_CATALOG


def normalize_label(label: object) -> str:
    """Lowercase, trim, collapse whitespace, strip leading/trailing family tokens
    and a leading index `i`, so variants collapse to a comparable key."""
    text = re.sub(r"\s+", " ", str(label or "").strip().lower())
    if not text:
        return ""

    changed = True
    while changed:
        changed = False
        for token in _FAMILY_TOKENS:
            # leading token: "rbm purchase intent" -> "purchase intent"
            if text.startswith(token + " "):
                text = text[len(token) + 1:].strip()
                changed = True
            # trailing token: "brand sentiment om" -> "brand sentiment"
            if text.endswith(" " + token):
                text = text[: -(len(token) + 1)].strip()
                changed = True

    # leading index marker: "iawareness" -> "awareness", "iconsideration" -> "consideration"
    m = re.match(r"^i([a-z]{4,})$", text)
    if m:
        text = m.group(1)
    return text


def _build_lookups(catalog: dict) -> tuple[dict, dict]:
    """Return (alias -> (canonical, attrs)) for norms, and a role-alias map."""
    norm_lookup: dict[str, tuple[str, dict]] = {}
    for canonical, attrs in catalog.get("norms", {}).items():
        norm_lookup[normalize_label(canonical)] = (canonical, attrs)
        for alias in attrs.get("aliases", []):
            norm_lookup[normalize_label(alias)] = (canonical, attrs)

    role_lookup: dict[str, str] = {}
    for key, role in (("filters", ROLE_FILTER), ("screeners", ROLE_SCREENER), ("open_ends", ROLE_OPEN_END)):
        for alias in catalog.get(key, {}).get("aliases", []):
            role_lookup[normalize_label(alias)] = role
    return norm_lookup, role_lookup


# --- Signature matching (fallback when the label is generic / typo'd) ---------
# Response-option archetypes: a normalized option-set fingerprint -> implied
# question type. Used both to set the type and to disambiguate question-text
# rules. Matching is on normalized option tokens, so typos like "Quite likley"
# are tolerated as long as enough anchor options are present.
_SCALE_ARCHETYPES = [
    ("sentiment", TYPE_SCALE, {"love it", "like it", "neutral", "dislike it", "hate it"}),
    ("agreement", TYPE_SCALE, {"strongly agree", "somewhat agree", "somewhat disagree", "strongly disagree"}),
    ("likelihood", TYPE_SCALE, {"very likely", "quite likely", "moderately likely", "not at all likely"}),
    ("lead_follow", TYPE_SCALE, {"leads much more often", "leads somewhat more often",
                                 "follows somewhat more often", "follows more often"}),
    ("interest", TYPE_SCALE, {"very interested", "somewhat interested", "moderately interested",
                              "not that interested", "not at all interested"}),
]

# Question-text keyword rules. Each: (required substrings -> canonical norm).
# First rule whose ALL substrings appear (in normalized text) wins, so order
# from most specific to most general.
_QUESTION_TEXT_RULES: list[tuple[list[str], str]] = [
    (["recommend", "friends and family"], "Brand Advocacy"),
    (["how do you feel about"], "Brand Sentiment"),
    (["relevant in culture"], "Perception: Culture Relevance"),
    (["stylish", "lead"], "Perception: Style Leadership"),
    (["fashionable", "lead"], "Perception: Style Leadership"),
    (["lead or follow", "technolog"], "Perception: Tech Leadership"),
    (["features", "heard of"], "Feature Awareness"),
    (["features", "aware"], "Feature Awareness"),
    (["would you consider"], "Consideration"),
    (["consider", "next 12 months"], "Consideration"),
    (["likely", "purchase"], "Purchase Intent"),
    (["purchasing", "next 12 months"], "Purchase Intent"),
    (["aware of"], "Brand Awareness"),
    (["heard of"], "Awareness"),
]


def _normalize_options(options) -> set[str]:
    out: set[str] = set()
    for opt in options or []:
        text = re.sub(r"\s+", " ", str(opt or "").strip().lower())
        if text:
            out.add(text)
    return out


def detect_scale_archetype(options) -> tuple[str | None, str | None]:
    """Return (archetype_name, implied_type) from a response-option set, or
    (None, None). A match needs at least 3 anchor options present (typo-tolerant)."""
    norm_opts = _normalize_options(options)
    for name, qtype, anchors in _SCALE_ARCHETYPES:
        if len(norm_opts & anchors) >= 3:
            return name, qtype
    return None, None


def signature_classify(
    raw_label: str,
    question_text: str | None,
    options,
    catalog: dict | None = None,
) -> MetricClassification | None:
    """Classify by question-text keywords + option archetype, ignoring the label."""
    catalog = catalog or load_catalog()
    norm_lookup, _ = _build_lookups(catalog)
    text = re.sub(r"\s+", " ", str(question_text or "").strip().lower())
    archetype, implied_type = detect_scale_archetype(options)

    if text:
        for needles, canonical in _QUESTION_TEXT_RULES:
            if all(n in text for n in needles):
                attrs = norm_lookup.get(normalize_label(canonical), (canonical, {}))[1]
                qtype = attrs.get("type") or implied_type
                return MetricClassification(
                    raw_label, canonical, ROLE_NORM, qtype, attrs.get("box"),
                    attrs.get("denominator", "Total answering"),
                    f"signature (text{'+'+archetype if archetype else ''})",
                )
    return None


def classify_metric(
    raw_label: str,
    question_text: str | None = None,
    options=None,
    catalog: dict | None = None,
) -> MetricClassification:
    catalog = catalog or load_catalog()
    norm_lookup, role_lookup = _build_lookups(catalog)
    key = normalize_label(raw_label)

    if not key:
        return MetricClassification(raw_label, "", ROLE_REVIEW, None, None, None, "empty label")

    # 1. exact / alias norm match on the label
    if key in norm_lookup:
        canonical, attrs = norm_lookup[key]
        return MetricClassification(
            raw_label, canonical, ROLE_NORM, attrs.get("type"), attrs.get("box"),
            attrs.get("denominator"), "catalog norm",
        )

    # 2. exact role alias (filter / screener / open-end)
    if key in role_lookup:
        role = role_lookup[key]
        qtype = TYPE_OPEN if role == ROLE_OPEN_END else None
        return MetricClassification(raw_label, raw_label, role, qtype, None, None, "catalog role")

    # 3. keyword fallbacks for screeners / open-ends
    for alias_key, role in (("screeners", ROLE_SCREENER), ("open_ends", ROLE_OPEN_END)):
        for kw in catalog.get(alias_key, {}).get("keywords", []):
            if kw.strip() and kw in (" " + key + " "):
                qtype = TYPE_OPEN if role == ROLE_OPEN_END else None
                return MetricClassification(raw_label, raw_label, role, qtype, None, None,
                                            f"keyword '{kw.strip()}'")

    # 4. signature fallback: question text + option archetype (handles typo'd /
    #    generic labels like "Brand Question 7")
    sig = signature_classify(raw_label, question_text, options, catalog)
    if sig is not None:
        return sig

    # 5. unrecognized
    return MetricClassification(raw_label, raw_label, ROLE_REVIEW, None, None, None, "no match")


def _is_yes_no(options) -> bool:
    vals = {normalize_label(v) for v in (options or []) if normalize_label(v)}
    return bool(vals) and vals <= {"yes", "no", "y", "n"}


def classify_question(
    label: str,
    question_text: str | None,
    options,
    has_defined_options: bool = True,
    is_embedded: bool = False,
    catalog: dict | None = None,
) -> tuple[str, str, str | None, str | None, str | None]:
    """Full auto-population decision for one survey variable.

    Returns (status, canonical, question_type, box_score, denominator) where status is one of:
      norm:catalog            recognized as a known canonical norm
      norm:promoted           closed but unrecognized -> norm using its own label
      excluded:oe             open-end / free text (never a norm)
      excluded:embedded-yesno embedded Yes/No branching flag (never a norm)
      excluded:filter         demographic / metadata cut
      excluded:screener       qualification question

    Hard gates (OE, embedded Yes/No) run BEFORE any norm logic, except a user
    override always wins.
    """
    catalog = catalog or load_catalog()

    # User override wins over everything (the escape hatch for missing/excluded).
    override = load_overrides().get(normalize_label(label))
    if override:
        if override.get("action") == "exclude":
            return ("excluded:override", label, None, None, None)
        if override.get("action") == "norm":
            return ("norm:override", override.get("canonical") or label,
                    override.get("type") or TYPE_MULTI, override.get("box"),
                    override.get("denominator") or "Total answering")

    # Gate 1: open-end / free text — never a norm.
    if not has_defined_options:
        return ("excluded:oe", label, None, None, None)

    # Gate 2: embedded Yes/No branching flag — never a norm.
    if is_embedded and _is_yes_no(options):
        return ("excluded:embedded-yesno", label, None, None, None)

    classification = classify_metric(label, question_text, options, catalog)
    if classification.role == ROLE_OPEN_END:
        return ("excluded:oe", classification.canonical, None, None, None)
    if classification.role == ROLE_FILTER:
        return ("excluded:filter", classification.canonical, None, None, None)
    if classification.role == ROLE_SCREENER:
        return ("excluded:screener", classification.canonical, None, None, None)
    if classification.role == ROLE_NORM:
        return ("norm:catalog", classification.canonical,
                classification.question_type, classification.box_score,
                classification.denominator or "Total answering")

    # Survived the gates and is closed but unrecognized -> promote to its own norm.
    archetype, implied_type = detect_scale_archetype(options)
    question_type = implied_type or TYPE_MULTI
    box_score = "T2B" if archetype else None
    return ("norm:promoted", label, question_type, box_score, "Total answering")


def classify_study(block_descriptions: list[str], catalog: dict | None = None) -> list[MetricClassification]:
    catalog = catalog or load_catalog()
    seen: set[str] = set()
    results: list[MetricClassification] = []
    for label in block_descriptions:
        norm_key = normalize_label(label)
        if norm_key in seen:
            continue
        seen.add(norm_key)
        results.append(classify_metric(label, catalog))
    return results
