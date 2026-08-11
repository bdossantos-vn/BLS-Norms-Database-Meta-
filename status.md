# Status

## Current State

- Streamlit app calculates norm tables from Snowflake survey data.
- Snowflake setup bulk-loads checked projects from `SNOWFLAKE_EDW.EDW.RPT_QUALTRICS__SURVEY_RESPONSE` from the first tab, groups them by exact QNR text plus response-option overlap, then opens a unique-question assignment review for the selected project-type group; manual workbook upload is no longer the active intake path.
- Saved datasets and saved-dataset history have been reset to an empty state.
- App shell now uses the VN / Smart Tables visual theme and branded header.
- Snowflake setup and norm mapping now live on the Survey Question Audit page rather than the sidebar.
- Each app page includes Back and Next page buttons for workflow navigation.
- Saved-norm review mode shows only the Next path from the audit page and moves between Norm tables and Saved datasets.
- Survey Question Audit prompts for missing project metadata fields, but those fields are not included in norm table output.
- Survey Question Audit includes question type, exact-match norm assignment confidence, editable norm dropdowns, filter-only/exclude decisions, and NA exclusion.
- Selected Snowflake projects are sorted into project-type groups before assignment so 100% QNR-overlap projects can be audited together.
- Bulk Snowflake loads only pre-assign exact `10/10` matches when question text and response options match a previously saved project with no conflicting saved setup; lower-confidence questions must be reviewed before saved datasets are created.
- Raw respondent rows are no longer previewed on the audit page.
- Standard survey platform/system columns default to `NA` in the audit table.
- Scale-like response options use Smart Tables-style ordering in audit summaries and norm tables.
- Survey Question Audit can add optional T2B, T3B, B2B, and B3B rows for scale norms.
- Survey Question Audit has bulk buttons for applying or clearing box-score selections across Scale / Likert rows.
- Saved or suggested norm/benchmark names that include T2B, T3B, B2B, or B3B pre-check the matching box score.
- Saved dataset rules are checked during audit so matching questions reuse prior box-score selections by source variable, question label, or norm/benchmark label.
- Audit box-score selections that conflict with previous saved norms are flagged and require confirmation before the audit mapping or dataset can be saved.
- Selected box-score rows replace the full scale in norm tables for that question.
- Norm audit decisions are stored in `norm_mapping_settings.json`.
- Saved NA aliases are stored in `na_alias_settings.json` and reused on future Snowflake projects.
- Question type audit decisions are stored in `question_type_settings.json`.
- Box-score audit decisions are stored in `box_score_settings.json`.
- Snowflake survey data is reshaped into respondent-level rows with question columns.
- Survey Question Audit uses the Snowflake project selected from `RPT_QUALTRICS__SURVEY_RESPONSE`.
- Response-option counting now follows the Smart Tables exact-match plus common multi-select delimiter matching pattern.
- Norm calculations run at the response-option level.
- Norm tables use audited norm/benchmark variable labels as table headings rather than QNR question text.
- Norm tables always show the saved norms database; active Snowflake projects only add save-to-database controls.
- Norm tables are limited to Response option, Control, Test, Lift, and Significance result.
- Control and Test percentages are rounded to whole percentages with no decimals.
- Lift is rounded to whole percentage points with no decimals.
- On-screen norm tables render as BLS-style white tables with black text.
- Norm tables include one denominator-labeled Base size row per metric and do not include response-option selected-count columns.
- Norm tables can be filtered by saved respondent-level fields such as Project, Brand, Client, Industry, Country, Year, Quarter, Gender, and Age when available, with a reset button to return to total control vs test. Metadata filters use exact metadata fields, so Brand does not use brand sentiment.
- Saved Norm tables recalculate from all filtered saved respondent-level datasets as one appended read, summing counts and denominators before percentages, lift, and significance.
- Norm tables page includes an explicit save-to-norms-database step that writes local dataset workbooks, a manifest, and an aggregate saved norms workbook.
- Saved norms storage is anchored to the app directory by default and can be moved to shared persistent storage with `BLS_NORMS_DATA_DIR`.
- Saved datasets are also backed up in `uploaded_datasets/` with app-ready norm workbooks and norm-setting backups.
- Saved datasets create an initial baseline restore point, and saves, replacements, rule edits, deletes, and restores create version-history restore points under `uploaded_datasets/norm_history/`.
- Saved datasets page can remove active datasets and restore previous saved-dataset states from version history.
- If the working `norm_database/` is missing or partial on startup/refresh, the app restores missing data from `uploaded_datasets/`.
- GitHub autocommit can push `uploaded_datasets/` after dataset saves, edits, deletes, and restores when `[github_autocommit]` Streamlit secrets are configured. Without that external backup, Streamlit Cloud restarts can lose recent saved datasets.
- Dataset saves and saved-rule edits use a write lock and atomic manifest writes for cross-session protection.
- Duplicate projects are detected by Snowflake `SURVEY_KEY` or respondent ID overlap when an ID field is available; 80% or higher overlap is flagged and requires replacement rather than duplicate saving.
- Audit and Saved datasets pages allow the respondent ID variable to be selected when auto-detection misses it.
- Duplicate datasets are flagged during Snowflake review with a Dataset already added to norms notification.
- Saved datasets page can edit previous dataset rules and regenerate saved norm tables when standards change.
- Newly saved dataset workbooks include cleaned respondent data and rule sheets for recalculation.
- Snowflake question metadata supplies readable labels when available.
- The app no longer shows a separate Response labels tab.
- Significance output uses simple labels: Significant, Not significant, or Not tested.
- Denominator decisions are stored in `denominator_settings.json`.
- Denominator settings display variable/mapped norm labels instead of QNR question text.

## Denominator Settings

<!-- denominator-settings:start -->
| Norm question | Denominator |
| --- | --- |
| Age | Total answering |
| Brand Advocacy | Total answering |
| Brand Retention | Total answering |
| Brand Sentiment | Total answering |
| Category Interest | Total answering |
| Gender | Total answering |
| OM Feature Awareness | Total answering |
| P_Culture | Total answering |
| P_Tech Leadership | Total answering |
| P_Tech Style | Total answering |
| Purchase Intent | Total answering |
| WRBLS Awareness | Total answering |
| WRBLS BR Awareness | Total answering |
| WRBLS Consideration | Total sample |
| WRBLS Leadership | Total answering |
| awareness | Total answering |
| consideration | Total sample |
<!-- denominator-settings:end -->
