"""Snowflake helpers adapted from the BLS Smart Tables Tool."""

from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass, field
from datetime import datetime

import pandas as pd
import streamlit as st


SNOWFLAKE_RESPONDENT_ID_COLUMN = "__snowflake_respondent_id__"

_SURVEYS_QUERY = (
    "SELECT DISTINCT SURVEY_NAME, SURVEY_KEY "
    "FROM SNOWFLAKE_EDW.EDW.RPT_QUALTRICS__SURVEY_RESPONSE "
    "ORDER BY SURVEY_NAME"
)
_SURVEY_DATA_QUERY = (
    "SELECT * FROM SNOWFLAKE_EDW.EDW.RPT_QUALTRICS__SURVEY_RESPONSE "
    "WHERE SURVEY_KEY = '{key}'"
)

DEFAULT_BLACKLIST_PREFIXES = [
    "Q_RelevantID",
    "Q_DuplicateRespondent",
]
_QUALTRICS_RID_COLUMN_CANDIDATES = [
    "RESPONSE_KEY",
    "RID",
    "RESPONSEID",
    "RESPONSE_ID",
    "QUALTRICS_RID",
    "QUALTRICS_RESPONSE_ID",
]
SNOWFLAKE_DEFAULT_VARIABLE_BLACKLIST = [
    "StartDate",
    "EndDate",
    "IPAddress",
    "RecipientEmail",
    "RecipientFirstName",
    "RecipientLastName",
    "Status",
    "Duration",
    "Duration (in seconds)",
    "RecordedDate",
    "ResponseId",
    "ResponseSet",
    "LocationLatitude",
    "LocationLongitude",
    "UserLanguage",
    "Finished",
    "Progress",
    "DistributionChannel",
    "ExternalReference",
    "Q_RecaptchaScore",
    "Q_RecaptchaStatus",
    "Q_RecaptchaError",
    "gc",
    "rid",
    "c_key",
    "Q_AmbiguousTextPresent",
    "Q_AmbiguousTextQuestions",
    "Q_StraightliningCount",
    "Q_StraightliningPercentage",
    "Q_StraightliningQuestions",
    "Q_UnansweredPercentage",
    "Q_UnansweredQuestions",
    "SURVEY_RESPONSE_ID",
    "SURVEY_KEY",
    "SURVEY_STATUS",
    "SURVEY_PROGRESS",
    "DURATION_IN_SECONDS",
    "IS_FINISHED",
    "SURVEY_RESPONSE_RECORDED_AT",
    "START_DATETIME",
    "START_DATE",
    "END_DATETIME",
    "END_DATE",
    "LOCATION_LATITUDE",
    "LOCATION_LONGITUDE",
    "DISTRIBUTION_CHANNEL",
    "USER_LANGUAGE",
    "Q_RELEVANTIDDUPLICATE",
    "Q_RELEVANTIDDUPLICATESCORE",
    "Q_RELEVANTIDFRAUDSCORE",
    "Q_RELEVANTIDLASTSTARTDATE",
    "IS_QUESTION_DELETED",
    "DW_LOAD_DATETIME",
    "DW_MODIFIED_DATETIME",
    "EMBEDDED_DATA",
    *_QUALTRICS_RID_COLUMN_CANDIDATES,
]

_SF_RESPONSE_ID_COL = "SURVEY_RESPONSE_ID"
_SF_RESPONSE_KEY_COL = "RESPONSE_KEY"
_SF_SURVEY_KEY_COL = "SURVEY_KEY"
_SF_QUESTION_KEY_COL = "QUESTION_KEY"
_SF_QUESTION_TEXT_COL = "QUESTION_TEXT"
_SF_BLOCK_DESCRIPTION_COL = "BLOCK_DESCRIPTION"
_SF_OPTION_TEXT_COL = "QUESTION_OPTION_TEXT"
_SF_SUB_QUESTION_KEY_COL = "SUB_QUESTION_KEY"
_SF_SUB_QUESTION_TEXT_COL = "SUB_QUESTION_TEXT"
_SF_EMBEDDED_JSON_COL = "EMBEDDED_DATA"
_SF_ANSWER_VALUE_COLUMNS = (
    _SF_OPTION_TEXT_COL,
    "ANSWER_TEXT",
    "RESPONSE_VALUE",
    "ANSWER_VALUE",
    "QUESTION_OPTION_VALUE",
)
_SF_EMBEDDED_KEY_CANDIDATES = [
    "EMBEDDED_DATA_KEY",
    "EMBEDDED_KEY",
    "EMBEDDED_VARIABLE",
    "EMBEDDED_VARIABLE_NAME",
]
_SF_EMBEDDED_VALUE_CANDIDATES = [
    "EMBEDDED_DATA_VALUE",
    "EMBEDDED_VALUE",
    "EMBEDDED_VARIABLE_VALUE",
]
_QUALTRICS_RID_LABELS = {
    "rid",
    "responsekey",
    "response key",
    "response_key",
    "responseid",
    "response id",
    "response_id",
    "qualtrics rid",
    "qualtrics_rid",
    "qualtrics response id",
    "qualtrics_response_id",
}
_SF_LONG_FORMAT_SCHEMA_COLUMNS = {
    _SF_RESPONSE_ID_COL,
    _SF_RESPONSE_KEY_COL,
    _SF_SURVEY_KEY_COL,
    "SURVEY_ID",
    "SURVEY_NAME",
    "SURVEY_STATUS",
    "SURVEY_PROGRESS",
    _SF_QUESTION_KEY_COL,
    "QUESTION_ID",
    _SF_QUESTION_TEXT_COL,
    "QUESTION_TYPE",
    "QUESTION_DESCRIPTION",
    "QUESTION_EXPORT_TAG",
    _SF_BLOCK_DESCRIPTION_COL,
    "QUESTION_OPTION_ID",
    "QUESTION_OPTION_KEY",
    _SF_OPTION_TEXT_COL,
    _SF_EMBEDDED_JSON_COL,
    "QUESTION_OPTION_VALUE",
    _SF_SUB_QUESTION_KEY_COL,
    _SF_SUB_QUESTION_TEXT_COL,
    "ANSWER_TEXT",
    "ANSWER_VALUE",
    "RESPONSE_VALUE",
}
_SF_ROW_ATTRIBUTE_EXCLUDED_PREFIXES = (
    "ANSWER_",
    "CHOICE_",
    "OPTION_",
    "QUESTION_",
    "RECIPIENT_",
    "RESPONSE_",
    "SURVEY_",
)
_MULTI_SELECT_DELIMITER = ";"


@dataclass
class SnowflakeIngestionResult:
    raw_df: pd.DataFrame
    cleaned_df: pd.DataFrame
    question_labels: dict[str, str]
    cell_column: str | None
    removed_columns: list[str]
    log_lines: list[str]
    completed_at: str
    question_text_labels: dict[str, str]
    # Columns the auto-population gate must always exclude from norms:
    # open_end_columns = questions with no defined response options (free text),
    # embedded_columns = variables sourced from Qualtrics EMBEDDED_DATA.
    open_end_columns: set = field(default_factory=set)
    embedded_columns: set = field(default_factory=set)


def normalize_text(value) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if re.fullmatch(r"-?\d+\.0", text):
        return text[:-2]
    return text


def unique_preserving_order(values: list[str]) -> list[str]:
    seen = set()
    result = []
    for value in values:
        key = normalize_text(value)
        if not key or key in seen:
            continue
        seen.add(key)
        result.append(key)
    return result


def _session_is_alive(session) -> bool:
    try:
        session.sql("SELECT 1").collect()
        return True
    except Exception:
        return False


@st.cache_resource(show_spinner=False, validate=_session_is_alive)
def get_snowflake_session():
    """Return a Snowflake Snowpark session, or None if credentials are unavailable."""
    try:
        from snowflake.snowpark.context import get_active_session

        return get_active_session()
    except Exception:
        pass

    if os.environ.get("GCP_PROJECT"):
        from google.cloud import secretmanager

        client = secretmanager.SecretManagerServiceClient()
        project = os.environ["GCP_PROJECT"]

        def _get_secret(name: str) -> str:
            resource = f"projects/{project}/secrets/{name}/versions/latest"
            response = client.access_secret_version(request={"name": resource})
            return response.payload.data.decode("UTF-8")

        connection_params: dict[str, object] = {
            "account": _get_secret("SNOWFLAKE_ACCOUNT"),
            "user": _get_secret("SNOWFLAKE_USER"),
            "warehouse": _get_secret("SNOWFLAKE_WAREHOUSE"),
            "database": _get_secret("SNOWFLAKE_DATABASE"),
            "schema": _get_secret("SNOWFLAKE_SCHEMA"),
            "role": _get_secret("SNOWFLAKE_ROLE"),
            "client_session_keep_alive": True,
        }

        try:
            from cryptography.hazmat.primitives import serialization

            pem_bytes = _get_secret("SNOWFLAKE_PRIVATE_KEY").encode("utf-8")
            private_key = serialization.load_pem_private_key(pem_bytes, password=None)
            connection_params["private_key"] = private_key.private_bytes(
                encoding=serialization.Encoding.DER,
                format=serialization.PrivateFormat.PKCS8,
                encryption_algorithm=serialization.NoEncryption(),
            )
        except Exception:
            connection_params["password"] = _get_secret("SNOWFLAKE_PASSWORD")
    else:

        def _local(key: str) -> str:
            try:
                return st.secrets.get(key, os.environ.get(key, ""))
            except Exception:
                return os.environ.get(key, "")

        connection_params = {
            "account": _local("SNOWFLAKE_ACCOUNT"),
            "user": _local("SNOWFLAKE_USER"),
            "warehouse": _local("SNOWFLAKE_WAREHOUSE"),
            "database": _local("SNOWFLAKE_DATABASE"),
            "schema": _local("SNOWFLAKE_SCHEMA"),
            "role": _local("SNOWFLAKE_ROLE"),
            "client_session_keep_alive": True,
        }

        private_key_raw = _local("SNOWFLAKE_PRIVATE_KEY")
        private_key_path = _local("SNOWFLAKE_PRIVATE_KEY_PATH")
        password = _local("SNOWFLAKE_PASSWORD")

        if private_key_raw or private_key_path:
            from cryptography.hazmat.primitives import serialization

            if private_key_raw:
                pem_bytes = private_key_raw.encode("utf-8")
            else:
                with open(os.path.expanduser(private_key_path), "rb") as key_file:
                    pem_bytes = key_file.read()
            private_key = serialization.load_pem_private_key(pem_bytes, password=None)
            connection_params["private_key"] = private_key.private_bytes(
                encoding=serialization.Encoding.DER,
                format=serialization.PrivateFormat.PKCS8,
                encryption_algorithm=serialization.NoEncryption(),
            )
        elif password:
            connection_params["password"] = password
        else:
            connection_params["authenticator"] = "externalbrowser"

    try:
        from snowflake.snowpark import Session

        return Session.builder.configs(connection_params).create()
    except Exception:
        return None


@st.cache_data(ttl=300)
def load_available_surveys(_session) -> pd.DataFrame:
    """Return distinct SURVEY_NAME / SURVEY_KEY pairs from the BLS Snowflake view."""
    return _session.sql(_SURVEYS_QUERY).to_pandas()


def build_survey_options(surveys_df: pd.DataFrame) -> dict[str, str]:
    """Map display label 'Survey Name [KEY]' to SURVEY_KEY."""
    result: dict[str, str] = {}
    for _, row in surveys_df.iterrows():
        name = str(row.get("SURVEY_NAME", "")).strip()
        raw_key = row.get("SURVEY_KEY")
        key = (
            str(raw_key).strip()
            if raw_key is not None and str(raw_key).strip() not in ("", "None", "nan")
            else ""
        )
        label = f"{name} [{key}]" if key else f"{name} [no key]"
        result[label] = key
    return result


def run_survey_query(session, survey_key: str) -> pd.DataFrame:
    """Query all rows for a specific SURVEY_KEY."""
    safe_key = survey_key.replace("'", "''")
    return session.sql(_SURVEY_DATA_QUERY.format(key=safe_key)).to_pandas()


def _blacklist_match_key(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", normalize_text(value).lower())


def _is_internal_respondent_column(column: object) -> bool:
    return normalize_text(column) == SNOWFLAKE_RESPONDENT_ID_COLUMN


def _remove_blacklisted_columns(
    df: pd.DataFrame,
    blacklist: list[str],
    blacklist_prefixes: list[str] | None = None,
    whitelist_columns: list[str] | None = None,
) -> tuple[pd.DataFrame, list[str]]:
    blacklist_lookup = {_blacklist_match_key(value) for value in blacklist}
    prefix_lookup = [_blacklist_match_key(value) for value in (blacklist_prefixes or [])]
    whitelist_lookup = {_blacklist_match_key(value) for value in (whitelist_columns or [])}
    removed = []
    for column in df.columns:
        if _is_internal_respondent_column(column):
            continue
        normalized = _blacklist_match_key(column)
        if normalized in whitelist_lookup:
            continue
        if normalized in blacklist_lookup or any(normalized.startswith(prefix) for prefix in prefix_lookup):
            removed.append(column)
    cleaned_df = df.drop(columns=removed, errors="ignore")
    return cleaned_df, removed


def _resolve_cell_column(columns: list[str]) -> str | None:
    matches = [column for column in columns if normalize_text(column).lower() == "cell"]
    return matches[0] if matches else None


def _is_snowflake_long_format(df: pd.DataFrame) -> bool:
    upper_cols = {str(column).upper() for column in df.columns}
    has_respondent_key = _SF_RESPONSE_ID_COL in upper_cols or _SF_RESPONSE_KEY_COL in upper_cols
    has_answer_value = any(column in upper_cols for column in _SF_ANSWER_VALUE_COLUMNS)
    return has_respondent_key and _SF_QUESTION_KEY_COL in upper_cols and has_answer_value


def _humanize_snowflake_attribute_label(column: str) -> str:
    normalized = normalize_text(column)
    return normalized.replace("_", " ").title() if normalized else ""


def _first_non_empty(values: pd.Series) -> object:
    for value in values:
        if normalize_text(value):
            return value
    return None


def _find_existing_column(columns: list[str], candidates: list[str]) -> str | None:
    column_lookup = {normalize_text(column).upper(): column for column in columns}
    for candidate in candidates:
        match = column_lookup.get(candidate)
        if match:
            return match
    return None


def _build_snowflake_respondent_ids(df: pd.DataFrame, respondent_keys: list[str]) -> pd.Series:
    if len(respondent_keys) == 1:
        return df[respondent_keys[0]].map(normalize_text).rename(SNOWFLAKE_RESPONDENT_ID_COLUMN)
    return (
        df[respondent_keys]
        .map(normalize_text)
        .agg("::".join, axis=1)
        .rename(SNOWFLAKE_RESPONDENT_ID_COLUMN)
    )


def _resolve_snowflake_respondent_keys(df: pd.DataFrame) -> list[str]:
    response_key_col = _find_existing_column(list(df.columns), [_SF_RESPONSE_KEY_COL])
    if response_key_col:
        return [response_key_col]

    rid_col = _find_existing_column(list(df.columns), _QUALTRICS_RID_COLUMN_CANDIDATES)
    if rid_col:
        return [rid_col]

    respondent_keys = [_SF_RESPONSE_ID_COL]
    if _SF_SURVEY_KEY_COL in df.columns:
        respondent_keys = [_SF_SURVEY_KEY_COL, _SF_RESPONSE_ID_COL]
    return respondent_keys


def _is_qualtrics_rid_label(value: object) -> bool:
    normalized = normalize_text(value).replace("-", " ").replace("_", " ").lower()
    compact = normalized.replace(" ", "")
    return normalized in _QUALTRICS_RID_LABELS or compact in _QUALTRICS_RID_LABELS


def _extract_qualtrics_rid_from_columns(
    df: pd.DataFrame,
    respondent_keys: list[str],
) -> pd.Series | None:
    rid_col = _find_existing_column(list(df.columns), _QUALTRICS_RID_COLUMN_CANDIDATES)
    if not rid_col:
        return None

    rid_values = df.groupby(respondent_keys, sort=False)[rid_col].agg(_first_non_empty)
    if rid_values.map(normalize_text).eq("").all():
        return None
    return rid_values.map(normalize_text).rename(SNOWFLAKE_RESPONDENT_ID_COLUMN)


def _extract_qualtrics_rid_from_embedded_pairs(
    df: pd.DataFrame,
    respondent_keys: list[str],
) -> pd.Series | None:
    key_col = _find_existing_column(list(df.columns), _SF_EMBEDDED_KEY_CANDIDATES)
    value_col = _find_existing_column(list(df.columns), _SF_EMBEDDED_VALUE_CANDIDATES)
    if not key_col or not value_col:
        return None

    embedded_source = df[[*respondent_keys, key_col, value_col]].copy()
    embedded_source[key_col] = embedded_source[key_col].map(normalize_text)
    rid_source = embedded_source[embedded_source[key_col].map(_is_qualtrics_rid_label)]
    if rid_source.empty:
        return None

    rid_values = rid_source.groupby(respondent_keys, sort=False)[value_col].agg(_first_non_empty)
    if rid_values.map(normalize_text).eq("").all():
        return None
    return rid_values.map(normalize_text).rename(SNOWFLAKE_RESPONDENT_ID_COLUMN)


def _build_snowflake_respondent_ids_with_qualtrics_rid(
    df: pd.DataFrame,
    respondent_keys: list[str],
    respondent_index: pd.Index,
) -> pd.Series:
    fallback_ids = _build_snowflake_respondent_ids(
        respondent_index.to_frame(index=False),
        respondent_keys,
    )
    fallback_ids.index = respondent_index

    rid_values = _extract_qualtrics_rid_from_columns(df, respondent_keys)
    if rid_values is None:
        rid_values = _extract_qualtrics_rid_from_embedded_pairs(df, respondent_keys)
    if rid_values is None:
        return fallback_ids

    rid_values = rid_values.reindex(respondent_index).map(normalize_text)
    return rid_values.where(rid_values != "", fallback_ids).rename(SNOWFLAKE_RESPONDENT_ID_COLUMN)


def _build_wide_snowflake_respondent_ids(df: pd.DataFrame) -> pd.Series | None:
    rid_col = _find_existing_column(list(df.columns), _QUALTRICS_RID_COLUMN_CANDIDATES)
    if rid_col:
        rid_values = df[rid_col].map(normalize_text)
        if not rid_values.eq("").all():
            return rid_values.rename(SNOWFLAKE_RESPONDENT_ID_COLUMN)

    upper_columns = {normalize_text(column).upper() for column in df.columns}
    if _SF_RESPONSE_ID_COL not in upper_columns:
        return None

    response_id_col = next(
        column for column in df.columns if normalize_text(column).upper() == _SF_RESPONSE_ID_COL
    )
    if _SF_SURVEY_KEY_COL in upper_columns:
        survey_key_col = next(
            column for column in df.columns if normalize_text(column).upper() == _SF_SURVEY_KEY_COL
        )
        return (
            df[[survey_key_col, response_id_col]]
            .map(normalize_text)
            .agg("::".join, axis=1)
            .rename(SNOWFLAKE_RESPONDENT_ID_COLUMN)
        )
    return df[response_id_col].map(normalize_text).rename(SNOWFLAKE_RESPONDENT_ID_COLUMN)


def _clean_snowflake_question_text(value: object) -> str:
    return re.sub(r"\s*-\s*Label\s*$", "", normalize_text(value), flags=re.IGNORECASE).strip()


def _snowflake_key_part(value: object) -> str:
    text = normalize_text(value)
    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]
    return text


def _snowflake_analysis_variable_key(question_key: object, sub_question_key: object = None) -> str:
    parent_key = _snowflake_key_part(question_key)
    statement_key = _snowflake_key_part(sub_question_key)
    if not parent_key:
        return statement_key
    if not statement_key or statement_key.lower() == parent_key.lower():
        return parent_key
    if statement_key.lower().startswith(parent_key.lower()):
        return statement_key
    return f"{parent_key}_{statement_key}"


def _snowflake_row_analysis_variable_key(row: pd.Series) -> str:
    return _snowflake_analysis_variable_key(
        row.get(_SF_QUESTION_KEY_COL),
        row.get(_SF_SUB_QUESTION_KEY_COL),
    )


def _snowflake_parent_display_label(row: pd.Series) -> str:
    for column in [_SF_BLOCK_DESCRIPTION_COL, _SF_QUESTION_TEXT_COL]:
        if column not in row.index:
            continue
        label = _clean_snowflake_question_text(row.get(column))
        if label:
            return label
    return ""


def _compose_snowflake_statement_label(parent_label: str, statement_label: str) -> str:
    parent = _clean_snowflake_question_text(parent_label)
    statement = _clean_snowflake_question_text(statement_label)
    if statement and parent and statement.lower() != parent.lower():
        return f"{statement} ({parent})"
    return statement or parent


def _snowflake_row_display_label(row: pd.Series) -> str:
    statement_label = _clean_snowflake_question_text(row.get(_SF_SUB_QUESTION_TEXT_COL))
    return _compose_snowflake_statement_label(
        _snowflake_parent_display_label(row),
        statement_label,
    )


def _snowflake_row_question_text_label(row: pd.Series) -> str:
    parent_text = _clean_snowflake_question_text(row.get(_SF_QUESTION_TEXT_COL))
    statement_text = _clean_snowflake_question_text(row.get(_SF_SUB_QUESTION_TEXT_COL))
    if statement_text and parent_text and statement_text.lower() not in parent_text.lower():
        return f"{parent_text} - {statement_text}"
    return statement_text or parent_text


def _snowflake_response_value(row: pd.Series) -> str:
    for column in _SF_ANSWER_VALUE_COLUMNS:
        if column not in row.index:
            continue
        value = normalize_text(row.get(column))
        if value:
            return value
    return ""


def _extract_snowflake_question_labels(df: pd.DataFrame) -> dict[str, str]:
    if _SF_QUESTION_KEY_COL not in df.columns:
        return {}

    question_labels: dict[str, str] = {}
    for _, row in df.iterrows():
        key = _snowflake_row_analysis_variable_key(row)
        if not key:
            continue
        label = _snowflake_row_display_label(row) or key
        question_labels.setdefault(key, label)
    return question_labels


def _extract_snowflake_question_text_labels(df: pd.DataFrame) -> dict[str, str]:
    if _SF_QUESTION_KEY_COL not in df.columns or _SF_QUESTION_TEXT_COL not in df.columns:
        return {}

    question_texts: dict[str, str] = {}
    for _, row in df.iterrows():
        key = _snowflake_row_analysis_variable_key(row)
        if not key:
            continue
        text = _snowflake_row_question_text_label(row)
        if text:
            question_texts.setdefault(key, text)
    return question_texts


def _dedupe_snowflake_attribute_column(column: str, existing_columns: set[str]) -> str:
    candidate = normalize_text(column) or "Embedded Variable"
    if candidate not in existing_columns:
        existing_columns.add(candidate)
        return candidate

    base_candidate = f"{candidate}_embedded"
    candidate = base_candidate
    suffix = 2
    while candidate in existing_columns:
        candidate = f"{base_candidate}_{suffix}"
        suffix += 1
    existing_columns.add(candidate)
    return candidate


def _serialize_embedded_value(value: object) -> str:
    if isinstance(value, (dict, list)):
        return json.dumps(value, sort_keys=True)
    return normalize_text(value)


def _parse_snowflake_embedded_data(value: object) -> dict[str, str]:
    if isinstance(value, dict):
        payload = value
    else:
        text = normalize_text(value)
        if not text:
            return {}
        try:
            payload = json.loads(text)
        except (TypeError, ValueError):
            return {}

    if not isinstance(payload, dict):
        return {}

    parsed: dict[str, str] = {}
    for key, raw_value in payload.items():
        column = normalize_text(key)
        if not column:
            continue
        parsed[column] = _serialize_embedded_value(raw_value)
    return parsed


def _extract_snowflake_embedded_json_attributes(
    df: pd.DataFrame,
    respondent_keys: list[str],
    existing_columns: set[str],
) -> tuple[pd.DataFrame, dict[str, str]]:
    embedded_col = _find_existing_column(list(df.columns), [_SF_EMBEDDED_JSON_COL])
    respondent_index = df.groupby(respondent_keys, sort=False).size().index
    if not embedded_col:
        return pd.DataFrame(index=respondent_index), {}

    values_by_respondent: dict[object, dict[str, str]] = {
        index_value: {} for index_value in respondent_index
    }
    key_order: list[str] = []

    for _, row in df[[*respondent_keys, embedded_col]].iterrows():
        respondent_key = (
            row[respondent_keys[0]]
            if len(respondent_keys) == 1
            else tuple(row[key] for key in respondent_keys)
        )
        parsed = _parse_snowflake_embedded_data(row[embedded_col])
        if not parsed:
            continue
        respondent_values = values_by_respondent.setdefault(respondent_key, {})
        for embedded_key, embedded_value in parsed.items():
            if embedded_key not in key_order:
                key_order.append(embedded_key)
            if embedded_key not in respondent_values or not normalize_text(respondent_values[embedded_key]):
                respondent_values[embedded_key] = embedded_value

    if not key_order:
        return pd.DataFrame(index=respondent_index), {}

    rename_map: dict[str, str] = {}
    embedded_labels: dict[str, str] = {}
    for embedded_key in key_order:
        deduped_column = _dedupe_snowflake_attribute_column(embedded_key, existing_columns)
        rename_map[embedded_key] = deduped_column
        embedded_labels[deduped_column] = _humanize_snowflake_attribute_label(embedded_key)

    rows = []
    for index_value in respondent_index:
        source_values = values_by_respondent.get(index_value, {})
        rows.append({
            rename_map[embedded_key]: source_values.get(embedded_key, "")
            for embedded_key in key_order
        })
    return pd.DataFrame(rows, index=respondent_index), embedded_labels


def _extract_snowflake_embedded_key_value_attributes(
    df: pd.DataFrame,
    respondent_keys: list[str],
    existing_columns: set[str],
) -> tuple[pd.DataFrame, dict[str, str]]:
    key_col = _find_existing_column(list(df.columns), _SF_EMBEDDED_KEY_CANDIDATES)
    value_col = _find_existing_column(list(df.columns), _SF_EMBEDDED_VALUE_CANDIDATES)
    respondent_index = df.groupby(respondent_keys, sort=False).size().index
    if not key_col or not value_col:
        return pd.DataFrame(index=respondent_index), {}

    embedded_source = df[[*respondent_keys, key_col, value_col]].copy()
    embedded_source[key_col] = embedded_source[key_col].map(normalize_text)
    embedded_source = embedded_source[embedded_source[key_col] != ""]
    if embedded_source.empty:
        return pd.DataFrame(index=respondent_index), {}

    embedded_df = (
        embedded_source.groupby([*respondent_keys, key_col], sort=False)[value_col]
        .agg(_first_non_empty)
        .unstack(key_col)
    )
    embedded_labels: dict[str, str] = {}
    rename_map: dict[str, str] = {}
    for column in embedded_df.columns:
        deduped_column = _dedupe_snowflake_attribute_column(str(column), existing_columns)
        rename_map[column] = deduped_column
        embedded_labels[deduped_column] = _humanize_snowflake_attribute_label(str(column))

    return embedded_df.rename(columns=rename_map), embedded_labels


def _is_snowflake_respondent_attribute_candidate(column: str) -> bool:
    upper_column = normalize_text(column).upper()
    if not upper_column:
        return False
    if upper_column in _SF_LONG_FORMAT_SCHEMA_COLUMNS:
        return False
    if upper_column in _SF_EMBEDDED_KEY_CANDIDATES or upper_column in _SF_EMBEDDED_VALUE_CANDIDATES:
        return False
    if any(upper_column.startswith(prefix) for prefix in _SF_ROW_ATTRIBUTE_EXCLUDED_PREFIXES):
        return False
    return True


def _extract_snowflake_respondent_attributes(
    df: pd.DataFrame,
    respondent_keys: list[str],
    existing_columns: set[str],
) -> tuple[pd.DataFrame, dict[str, str]]:
    respondent_index = df.groupby(respondent_keys, sort=False).size().index
    attributes = pd.DataFrame(index=respondent_index)
    attribute_labels: dict[str, str] = {}

    for column in df.columns:
        if not _is_snowflake_respondent_attribute_candidate(column):
            continue

        grouped = df.groupby(respondent_keys, sort=False)[column]
        unique_counts = grouped.nunique(dropna=True)
        if (unique_counts > 1).any():
            continue

        values = grouped.agg(_first_non_empty)
        if values.map(normalize_text).eq("").all():
            continue

        deduped_column = _dedupe_snowflake_attribute_column(str(column), existing_columns)
        attributes[deduped_column] = values
        attribute_labels[deduped_column] = _humanize_snowflake_attribute_label(str(column))

    return attributes, attribute_labels


def _pivot_snowflake_long_to_wide(
    df: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, str]]:
    df = df.copy()
    df.columns = [str(column).upper() for column in df.columns]

    question_labels = _extract_snowflake_question_labels(df)
    question_text_labels = _extract_snowflake_question_text_labels(df)
    analysis_key_col = "__BLS_ANALYSIS_VARIABLE__"
    answer_value_col = "__BLS_ANSWER_VALUE__"
    df[analysis_key_col] = df.apply(_snowflake_row_analysis_variable_key, axis=1)
    df[answer_value_col] = df.apply(_snowflake_response_value, axis=1)
    df = df[df[analysis_key_col].map(normalize_text) != ""]

    # Open-end detection: a question with no defined response options anywhere in
    # the source (QUESTION_OPTION_TEXT always empty) is free text -> never a norm.
    open_end_columns: set[str] = set()
    if _SF_OPTION_TEXT_COL in df.columns:
        has_option = (
            df.assign(__bls_has_opt=df[_SF_OPTION_TEXT_COL].map(lambda v: bool(normalize_text(v))))
            .groupby(analysis_key_col)["__bls_has_opt"]
            .max()
        )
        open_end_columns = {str(key) for key, present in has_option.items() if not present}

    def _join_responses(values: pd.Series) -> object:
        parts = [normalize_text(value) for value in values if normalize_text(value)]
        return _MULTI_SELECT_DELIMITER.join(parts) if parts else None

    respondent_keys = _resolve_snowflake_respondent_keys(df)
    wide_df = (
        df.groupby([*respondent_keys, analysis_key_col], sort=False)[answer_value_col]
        .agg(_join_responses)
        .unstack(analysis_key_col)
    )
    respondent_ids = _build_snowflake_respondent_ids_with_qualtrics_rid(df, respondent_keys, wide_df.index)
    wide_df.insert(0, SNOWFLAKE_RESPONDENT_ID_COLUMN, respondent_ids)

    existing_columns = {str(column) for column in wide_df.columns}
    json_attrs, json_attr_labels = _extract_snowflake_embedded_json_attributes(
        df,
        respondent_keys,
        existing_columns,
    )
    key_value_attrs, key_value_labels = _extract_snowflake_embedded_key_value_attributes(
        df,
        respondent_keys,
        existing_columns,
    )
    column_attrs, column_attr_labels = _extract_snowflake_respondent_attributes(
        df,
        respondent_keys,
        existing_columns,
    )
    if not json_attrs.empty:
        wide_df = wide_df.join(json_attrs)
        question_labels.update(json_attr_labels)
    if not key_value_attrs.empty:
        wide_df = wide_df.join(key_value_attrs)
        question_labels.update(key_value_labels)
    if not column_attrs.empty:
        wide_df = wide_df.join(column_attrs)
        question_labels.update(column_attr_labels)

    embedded_columns = set(json_attr_labels) | set(key_value_labels)

    wide_df = wide_df.reset_index(drop=True)
    wide_df.columns.name = None
    wide_df.attrs["question_text_labels"] = question_text_labels
    wide_df.attrs["open_end_columns"] = open_end_columns
    wide_df.attrs["embedded_columns"] = embedded_columns
    return wide_df, question_labels


def ingest_snowflake_dataframe(
    df: pd.DataFrame,
    source_name: str,
    blacklist: list[str] | None = None,
    whitelist_columns: list[str] | None = None,
) -> SnowflakeIngestionResult:
    """Adapt a Snowflake survey dataframe into respondent-level survey data."""
    blacklist = unique_preserving_order(blacklist or SNOWFLAKE_DEFAULT_VARIABLE_BLACKLIST)
    completed_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    raw_df = df.copy()
    raw_df.columns = [str(column) for column in raw_df.columns]
    raw_df = raw_df.reset_index(drop=True)

    log_lines = [f"Loaded from Snowflake: `{source_name}`."]
    if _is_snowflake_long_format(raw_df):
        log_lines.append("Prepared Snowflake survey responses as one record per respondent.")
        wide_df, question_labels = _pivot_snowflake_long_to_wide(raw_df)
        question_text_labels = dict(wide_df.attrs.get("question_text_labels", {}))
    else:
        wide_df = raw_df
        question_labels = {column: column for column in wide_df.columns}
        question_text_labels = question_labels.copy()
        respondent_ids = _build_wide_snowflake_respondent_ids(wide_df)
        if respondent_ids is not None:
            wide_df[SNOWFLAKE_RESPONDENT_ID_COLUMN] = respondent_ids

    no_tech_df, removed_columns = _remove_blacklisted_columns(
        wide_df,
        blacklist,
        DEFAULT_BLACKLIST_PREFIXES,
        whitelist_columns,
    )
    log_lines.append(f"Removed {len(removed_columns)} blacklisted column(s).")

    cell_column = _resolve_cell_column(list(no_tech_df.columns))
    if no_tech_df.empty:
        raise ValueError("No data returned from Snowflake query.")

    question_labels = {
        column: question_labels.get(column, column)
        for column in no_tech_df.columns
    }
    question_text_labels = {
        column: question_text_labels.get(column, question_labels.get(column, column))
        for column in no_tech_df.columns
    }
    log_lines.append(
        f"Final dataset contains {len(no_tech_df):,} respondent rows and {len(no_tech_df.columns):,} columns."
    )

    final_columns = set(no_tech_df.columns)
    open_end_columns = set(wide_df.attrs.get("open_end_columns", set())) & final_columns
    embedded_columns = set(wide_df.attrs.get("embedded_columns", set())) & final_columns

    return SnowflakeIngestionResult(
        raw_df=raw_df,
        cleaned_df=no_tech_df,
        question_labels=question_labels,
        cell_column=cell_column,
        removed_columns=removed_columns,
        log_lines=log_lines,
        completed_at=completed_at,
        question_text_labels=question_text_labels,
        open_end_columns=open_end_columns,
        embedded_columns=embedded_columns,
    )
