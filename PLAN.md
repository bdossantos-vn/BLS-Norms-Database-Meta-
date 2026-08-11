# BLS Norms Database (Meta) — Build Plan

Living plan for rebuilding the app around a phased rollout and a simplified
information architecture. Decisions captured here are agreed; open items are
flagged at the bottom.

## Vision

A Meta-only Brand Lift Study (BLS) norms tool. Pull Qualtrics survey data from
Snowflake, standardize each study's metrics, and compare any study's lift against
the body of Meta studies ("the norm").

## Scope

- **Source:** `SNOWFLAKE_EDW.EDW.RPT_QUALTRICS__SURVEY_RESPONSE`
  (long format; `RESPONSE_KEY` = respondent, `CELL` = `control`/`test`,
  `BLOCK_DESCRIPTION` = clean metric label).
- **In scope:** all Meta families — RBM, OM/OOM, MQ/MQA/MQCP, FoA/FB, HoM,
  RBMCP, MRBD, Meta Store, Meta AI. **Excluded:** non-Meta (Zillow).

## Agreed decisions

1. **Norm definition = average of per-study lifts.** Each study contributes one
   lift value per metric row; the norm is the mean across studies, shown with a
   distribution (median, quartiles, study count). Pooled control/test stays
   available as a secondary view only.
2. **Methodology (SE/NE):** one combined norm set, with **methodology as a
   filter dimension** (not separate norm databases). Parse SE/NE from study name.
3. **Phase 1 audit gate:** any unmapped/new question blocks the dashboard until
   audited. Fully-mapped study types pass straight through.
4. **Information architecture:** full re-IA to **3 workflow pages + 1 settings
   page** (see below).
5. **Settings home:** one dedicated, low-prominence Settings page holding all
   standardization config.

## Target information architecture

Replaces today's 4 co-equal tabs (Survey Question Audit / Denominators /
Norm tables / Saved datasets).

1. **Dashboard** *(new — default landing)* — pick a Meta study → Control/Test/Lift
   tables + control/test charts. Phase 2 adds study-vs-norm comparison overlay.
2. **Add Studies** *(= today's "Survey Question Audit", renamed + de-cluttered)* —
   Snowflake picker → audit gate → save. Metadata/sync clutter collapsed.
   Phase 3 hosts the auto-ingest review queue.
3. **Norms Database** *(merge "Norm tables" + "Saved datasets")* — top: aggregated
   norm view (avg-of-study lift + distribution, filters incl. methodology / brand /
   quarter / family / year / country); bottom: manage saved studies (list, version,
   replace, delete).
4. **Settings** *(demoted, low-prominence)* — all standardization JSONs:
   denominators, box scores, question types, norm mappings, NA aliases,
   response-choice maps.

Principle: **pages = stages of one workflow** (look at a study → bring studies in
→ compare against the body of studies), config pushed to the edge. Stable across
phases — no nav re-architecture per phase.

## Data model change (the one structural shift)

Today the saved DB pools all respondents into one combined Control/Test/Lift.
Avg-of-study-lifts requires a new persisted **study-summary layer**:

> Per **study × norm-metric row** → one record: `control_pct`, `test_pct`, `lift`,
> `control_n`, `test_n`, `significant`, plus metadata (`brand`, `family`,
> `methodology` SE/NE, `quarter`, `year`, `country`).

Norm = aggregate over those study-level records (mean/median/quartiles/count),
filterable. Additive: respondent-level workbooks remain the source of truth; each
study rolls up to summary rows, and norms aggregate the summaries.

## Phased roadmap

### Phase 1 — Single-study dashboard
- Meta family allowlist filter on the study picker; show `Family › Name › n` + SE/NE badge. (DONE: `bls_meta.py`)
- IA shell: Dashboard / Add Studies / Norms Database / Settings. (DONE)
- **Auto-population (replaces the manual per-study audit):** `bls_autopopulate.py`
  normalizes each study's `BLOCK_DESCRIPTION` metrics (strips family tags + `i`-prefix)
  and maps them to the canonical catalog in `meta_norm_catalog.json`. Granularity is
  **precise** — distinct metrics stay separate; only pure family/wording variants merge.
  RBM/OM studies = 100% auto-classified; unrecognized metrics → one-time `review`.
  Catalog is a reviewable/editable proposal (norm naming is a domain decision).
- **Signature fallback (DONE):** when a label is generic/typo'd (`Brand Question 1-12`),
  classify from question-text keywords + response-option archetype (sentiment /
  likelihood / agreement / lead-follow), typo-tolerant. Recovered 10/12 norms in a
  fully generic-labeled study.
- Single-study render path: pivot + auto-population for one `SURVEY_KEY` → existing
  BLS tables + charts, scoped to that study. (NEXT)
- TODO: data-driven question-type detection for `review` metrics; clean catalog-review
  surface; clear the legacy hidden standardization settings once the catalog is approved.

### Phase 2 — Multiple studies + the norm  (BUILT)
- DONE: per-brand norm pool (`bls_norm_pool.py`) — study-summary records, avg-of-study
  lift grouped by brand, replace-on-resave. Dashboard save button. Norms Database page
  with per-brand bulk-add (brand-by-brand), averaged norms table, saved-study list, remove.
- DONE: override/exceptions surface (`meta_overrides.json`) consulted by `classify_question`.
- TODO: study-vs-norm comparison overlay on the Dashboard; richer norm distribution UI.

**Phase 2A — single-study save**
- Write the study-summary layer on save (one record per study × metric row).
- Save studies into the database **one at a time** from the Add Studies flow.
- Norms Database aggregate view in the **app's existing Norm tables style** — per
  metric: avg control % / avg test % as control/test bars + an avg-lift bubble,
  with significance shown as a count ("12 of 14 significant"). No box-plot /
  distribution-strip visual. Filterable by methodology / family / quarter / etc.
- Study-vs-norm comparison overlay on Dashboard.

**Phase 2B — bulk add**
- Multi-select studies → audit/auto-map → batch save into the summary layer.
- Reuses the 2A summary-layer writer and the existing bulk loader.

### Phase 3 — Auto-ingest
- Scheduled diff of Snowflake `SURVEY_KEY`s vs saved; auto-process studies whose
  questions are 100% known.
- Review queue (in Add Studies) for new/ambiguous questions; nothing un-audited
  enters silently.
- No norm-eligibility filtering — all studies (incl. small-N and `TEST`) contribute.

## Per-brand norm scoping (confirmed)

- Norms are computed **per brand/family**, not pooled across all Meta. Each of the
  8 families (Ray-Ban Meta, Oakley Meta, Meta Quest, Facebook, HoM, MRDB, Meta Store,
  Meta AI) is its own comparable norm pool — the same metric is benchmarked only
  within a brand, never across families (their metric vocabularies are nearly disjoint).
- Delivered as **one app with a family selector** (not separate apps): pick a brand →
  dashboard + norms scope to it; a study compares to its own brand's norm.
- Implementation: the per-study summary records already carry `family`; norm
  aggregation groups by `family`. No new pipeline — it's the brand dimension as the
  primary scope.
- Caveat: MRDB, Meta Store, and Meta AI currently have 1 study each, so their norm is
  that single study until more accrue. Ray-Ban / Oakley / Quest / Facebook are robust now.

## Confirmed details

- **Norm row granularity:** aggregate lift at the **box-score row** level
  (e.g. Purchase Intent **T2B**), not the full scale.
- **Family allowlist mapping:** `MRBD` = the "MRDB" family; `FoA`/`FB` = "Facebook".
  Full allowlist: RBM, OM/OOM, MQ/MQA/MQCP, FoA/FB, HoM, RBMCP, MRBD, Meta Store,
  Meta AI. Exclude only non-Meta (Zillow).
- **Norm eligibility:** **include everything** — no minimum sample floor, and
  `… TEST …` named studies contribute to norms too. (No auto-exclusion or N cutoff.)
