---
sessionId: session-261213-092157-zz6q
---

# Requirements

### Goal
Build an offline-first hobby-analysis tool around personal deck results, add an optional public-meta comparison, and provide a Star Wars-inspired Tkinter application for testing the workflows. Keep the existing CLI and report workflow usable.

### Personal analysis
- Import user-selected Karabast opponent-stat CSVs as snapshots associated with a user-specified deck. The screenshot shows opponent leader/base, wins, losses and a percentage; the actual file could not be opened, so verify its exact headers, encoding and semantics before finalizing the importer. Do not treat the screenshot as a CSV.
- For this application, interpret every Karabast win/loss count as individual game outcomes, regardless of whether play was BO1 or BO3. Do not derive match outcomes from these aggregates; label this as an application assumption, not verified source semantics.
- Show total recorded results, win share among recorded wins and losses, opponent frequency, and breakdowns by leader, base and available aspects. Provide filters, sortable tables, CSV exports and existing PNG charts. Label frequencies as the user's opponents, not the overall meta.
- Show sample sizes and uncertainty; report an undefined rate for zero results. Do not infer draws, opponents, game dates, decklist changes or match outcomes from the Karabast aggregates.
- Preserve snapshots without silently adding repeated or potentially overlapping cumulative exports. Analyze one snapshot by default; require explicit confirmation before aggregating snapshots asserted to be disjoint.

### Public comparison and boundaries
- Support a user-selected HRI weekly CSV as an optional, separately attributed tournament benchmark, subject to verifying its actual schema, license and definitions. Compare only compatible matchup fields and explicitly show dataset date, population, sample size, format and outcome definitions; otherwise explain why comparison is unavailable.
- No scraping, automatic login, account credentials, background network access, or redistributed datasets. Richer match histories, decklist/card analytics and provider-approved account integrations are future extensions, contingent on actual data and permissions.

# Technical Design

### Existing implementation
- `swu/analysis/full.py` reads and concatenates CSVs, coercing invalid counts to zero; `swu/analysis/common.py` and `swu/cards.py` provide name/base normalization and catalog lookups. Some lookups fall back to a first name or substring and can misidentify leaders.
- `kabastCSVprocessing.py` owns plotting and dialogs; `swu/reporting.py` orchestrates reports. Its current “meta” is only a personal-data filter. `swu/database.py` manages a replaceable, separately stored SWU API card catalog.

### Data and contracts
- Add a separate per-user `analysis.sqlite3`, with independent schema versioning and transactional imports; do not modify or couple its lifecycle to `card_catalog.sqlite3`. Store deck identity, import source, filename, SHA-256, import time, optional user-supplied snapshot date, raw fields, validated aggregates and normalization status. Never store credentials.
- Model a snapshot as cumulative/unknown unless the user explicitly confirms another scope. Exact duplicate content for the same source and deck is idempotent and reported to the user; differing snapshots can still overlap and are never assumed additive. Preserve every accepted snapshot; analysis defaults to one explicitly selected snapshot.
- Expose dialog-free services along these lines: `import_karabast(path, deck_id, observed_at=None) -> ImportResult`, `summarize_snapshot(snapshot_id, filters=None) -> AnalysisResult`, and `import_hri_csv(path) -> ImportResult`. Karabast snapshots use the fixed `game` outcome unit; report results include source, selection, counts, warnings and denominator definitions. CLI commands wrap these services; no services create Tk windows.
- Strictly validate required columns and non-negative integer counts before committing. Recompute the rate from counts; treat any source percentage as informational and flag discrepancies. Report encoding, missing-column and malformed-row errors with actionable context rather than silently replacing values with zero.
- Retain original opponent names and base descriptors. Resolve exact, unambiguous leader/subtitle matches against `swu.cards`; preserve unknown or ambiguous matches and permit explicit, persisted corrections. Preserve 28/30-HP and named-base distinctions instead of collapsing them when that would change the grouping; revalidate corrections after catalog updates.
- Calculate group rates from summed wins and losses, not averages of row percentages. Show a clearly labeled 95% Wilson interval for decided results, with an independence caveat and low-sample warnings; do not present it as a causal or predictive guarantee.
- Keep HRI data in separate benchmark tables with source URL, import date, period, license/attribution, population, outcome definitions and original rows. Verify current HRI dump schema and CC BY 4.0 terms before implementing its adapter. For comparable same-orientation matchups, show personal and HRI statistics side by side, not merged or double-counted; never invent missing denominators or transform incompatible formats into apparent matches. A match-level HRI benchmark is incompatible with Karabast game counts.

### File structure
- Add `swu/analysis/imports.py`, `swu/analysis/storage.py`, `swu/analysis/statistics.py` and `swu/analysis/meta.py` for parsing, persistence, calculations and HRI adaptation.
- Add `swu/cli.py` for snapshot import/list/analysis/export and HRI import/comparison commands; document their concrete flags in `README.md`.
- Add `swu/gui.py` as an import-safe Tkinter desktop entry point that reuses the same services without network access or account handling.
- Update `swu/analysis/full.py`, `swu/analysis/common.py`, `swu/reporting.py` and `kabastCSVprocessing.py` to reuse validated services where appropriate, preserve the current entry point and rename the existing filtered report so it is not mistaken for external meta. The GUI and CLI must not expose a conflicting Karabast match/game assertion.
- Extend `tests/test_analysis_workflows.py` and add focused import, storage, statistics, CLI and HRI adapter tests using synthetic, non-private fixtures.

### Architecture
```mermaid
graph LR
KarabastCSV --> Importer
Importer --> PersonalDB
CardDB --> Analysis
PersonalDB --> Analysis
HRICSV --> HRIImporter
HRIImporter --> MetaDB[Benchmark tables]
MetaDB --> Analysis
Analysis --> CLI
Analysis --> GUI
Analysis --> Reports
```
Personal and benchmark tables reside in `analysis.sqlite3`; card data remains in its existing separate database. A future Tkinter client can call the same services.

# Testing

### Automated validation
- Inspect the supplied CSV when readable and derive an anonymized fixture; until then, do not claim its compatibility. Test quoted names, UTF-8/BOM and explicit encoding failures, unknown columns, absent fields, invalid/negative counts, inconsistent percentages and zero results.
- Verify exact duplicate detection, same-deck cumulative snapshots, confirmed-disjoint aggregation, cross-deck identity, transaction rollback, offline reopen and card-catalog refresh without personal-data loss.
- Test subtitle collisions, accents, ambiguous and unknown leaders, preserved base variants, manual corrections and revalidation after catalog changes.
- Check weighted totals, filters, zero denominators, small samples, Wilson intervals and output labels against known examples. Exercise the existing report entry point headlessly and confirm imports do not create Tk windows.
- Test HRI import with schema-accurate synthetic fixtures after inspecting a real dump; verify attribution, period and outcome metadata, orientation, differing populations and refusal to compare missing or incompatible fields. Run the full unittest suite without requiring network access or personal data.

# Delivery Steps

### ✓ Step 1: Validate and normalize Karabast exports
A dialog-free importer validates opponent-stat rows without inventing results.
- Inspect the supplied raw CSV when readable and document verified headers, encoding and result semantics.
- Implement the Karabast adapter and explicit validation errors in `swu/analysis/imports.py`.
- Improve `swu/analysis/common.py` and catalog matching to preserve raw names, base distinctions and ambiguous identities.
- Add synthetic parser and lookup tests, including malformed inputs and screenshot-representative names.

### ✓ Step 2: Persist personal deck snapshots safely
Personal imports survive restarts without being confused with the card catalog or silently double-counted.
- Implement independently versioned `analysis.sqlite3` storage in `swu/analysis/storage.py` with transactional writes and provenance.
- Associate each snapshot with an explicit deck and optional observation date; retain original rows and user corrections.
- Detect exact duplicates per source and deck; keep different snapshots separate unless the user confirms they are disjoint.
- Test duplicate handling, rollback, offline reopen and isolation from card-catalog replacement.

### ✓ Step 3: Calculate reliable personal matchup statistics
A selected snapshot produces traceable personal summaries and matchup breakdowns.
- Implement weighted totals, leader/base/aspect filters, opponent frequency, sample sizes and labeled uncertainty in `swu/analysis/statistics.py`.
- Return undefined rates for empty denominators and preserve unknown or unresolved identities in summaries.
- Adapt `swu/analysis/full.py` to use the validated analysis path without losing supported report behavior.
- Add known-answer tests for aggregation, filtering, zero samples and overlapping snapshots.

### ✓ Step 4: Expose programmatic reports and command-line workflows
Users can import, select and analyze personal snapshots without a GUI.
- Add `swu/cli.py` commands for import, snapshot selection, summaries and CSV output.
- Adapt `swu/reporting.py` and `kabastCSVprocessing.py` to reuse calculations and retain existing PNG generation and entry-point compatibility.
- Rename the current selected-opponents “meta” view to distinguish it from external comparison.
- Document commands and limitations in `README.md`; test CLI behavior and headless report generation.

### ✓ Step 5: Add optional attributed public-meta comparison
Users can import a verified HRI dump and compare only compatible tournament and personal statistics.
- Verify HRI's current weekly CSV schema, CC BY 4.0 scope and attribution requirements before implementing `swu/analysis/meta.py`.
- Import benchmark rows and provenance into separate analysis-database tables, preserving period and result definitions.
- Add CLI comparison and report output with sample sizes, population differences and explicit incompatibility reasons.
- Test with schema-accurate synthetic fixtures and no live-network dependency; document remaining data-rights and coverage limits.

### ✓ Step 6: Add a styled Tkinter testing application
Users can exercise personal snapshots, public benchmark comparison and local card-catalog access through a Star Wars-inspired desktop interface.
- Add import-safe `swu/gui.py`; start Tk only from `python -m swu.gui` and do not replace the legacy plot entry point.
- Reuse snapshot, statistics, HRI comparison and card-catalog services; expose explicit file selection, deck/result-unit assertions, snapshot selection, filtering and CSV export.
- Show warnings, sample sizes, Wilson intervals, attribution and incompatibility reasons; keep personal and benchmark results distinct.
- Keep long-running local imports off the UI thread, marshal results/errors to the main thread, and avoid network or credential handling.
- Add isolated GUI tests for callbacks and data paths, and document launch, offline setup and limitations in `README.md`.

### ✓ Step 7: Refine GUI imports, catalog exploration, and HRI workflow
Make personal imports self-explanatory, make the full local catalog useful for exploration, and keep HRI optional and secondary.
- Record import date automatically; explain result-unit assertions and remove misleading disjoint-snapshot confirmation.
- Discover valid Karabast files in a default user directory while retaining explicit file selection and never importing or aggregating without clear user action.
- Automatically load an existing card catalog, expose searchable filters and all retained card fields, and persist configurable column visibility.
- Rework HRI presentation around selecting existing benchmark data, with user-supplied imports as optional setup.
- Add isolated GUI tests and document the revised workflows and configuration.

### ✓ Step 8: Improve GUI navigation, filtering, and personal analysis
Make scrolling and filtering intuitive, restore filtered snapshot charting, and protect catalog printing distinctions.
- Bind mouse-wheel input to scrollable widgets and add right-click spreadsheet-style filters with persisted selections.
- Default deck names from import filenames and allow editing an existing snapshot's deck identity safely.
- Restore chart generation from a saved snapshot using active leader/base/aspect filters and persistent analysis selections.
- Inspect catalog identity fields and represent related variants together only when their shared card identity is reliable, retaining all original printing details.
- Add GUI and service tests for interactions, persistence, conflicts, chart failures, and printing identity safeguards; document the controls and run the complete suite.

### ✓ Step 9: Batch imports and live chart preview
Import multiple deck files as independent snapshots and display filtered charts in a separate non-modal window.
- Add multi-file import with per-file outcomes and no implicit aggregation.
- Reuse existing chart generation for live preview and optional image export.
- Refresh previews when snapshot or filters change while keeping Tk operations on the main thread.
- Test batch errors, duplicate files, chart refresh/export behavior, and document the workflow.

### ✓ Step 10: Add explicit HRI benchmark retrieval
Allow a user to request a current HRI benchmark for the selected personal deck, reusing validated benchmark import and comparison services.
- Verify HRI's current manifest, fixed versioned files, and metadata before adding retrieval.
- Retrieve only after clear user confirmation, with bounded downloads, validation, and no Tk work on the worker thread.
- Preserve attribution and keep tournament results separate from personal results.

### ✓ Step 11: Improve filter search and card-text discovery
Make filter choices quicker to find and expose searchable card text from the local catalog.
- Add text search to the column chooser and filter option dialogs.
- Confirm whether imported card text is retained in source JSON or database fields.
- Add wildcard search with `*` across normalized and retained source fields.

### ✓ Step 12: Verify and document benchmark and text search workflows
- Add mocked download, validation, cancellation, wildcard, card-text, and GUI coverage.
- Document network confirmation, comparison constraints, card text storage, and wildcard syntax.
- Run focused tests, the full suite, and compilation.

### ✓ Step 13: Refresh the GUI visual theme

### ✓ Step 14: Combine selected deck-iteration snapshots
Allow users to analyze explicitly selected independent snapshots together as a temporary shared view while preserving each saved dataset.
- Add combined snapshot calculations and row selection in `swu/analysis/statistics.py`, with weighted totals, filters, warnings and provenance.
- Extend reports and `swu/gui.py` with explicit multi-snapshot selection, overlap/unit safeguards, combined charting and CSV exports; keep HRI, rename and unit editing single-snapshot-only.
- Persist combined-view filter selections separately from each single-snapshot selection and make chart workers discard stale combined results.
- Add service, report and GUI tests for weighted aggregation, confirmation/cancellation, filtering, provenance, charts and returning to a single snapshot; document the workflow in `README.md`.
- Run focused tests, the full suite and compilation.

### ✓ Step 15: Improve card legality, printing groups, and chart viewing
Add configurable format legality to the catalog, consolidate reliable printing variants in the viewer, rename the snapshot tab, and improve multi-chart display.
- Add offline, editable per-format legality rules with dated initial suspension data; distinguish Premier rotation, suspended identities, reprints and unknown status.
- Group only reliable card name/subtitle identities with compatible signatures, preserving set/card-number pairs, individual printings and an ungrouped view.
- Rename Personal Snapshot to Deck Snapshot and display multiple fit-scaled charts concurrently while preserving full-resolution exports and stale-render safeguards.
- Apply the centralized SWU theme and aspect colors to plots; add focused legality, grouping and GUI tests and document the new controls.
- Run focused tests, the full suite and compilation.

### ✓ Step 16: Display linked public deck lists
Let users open a current public deck list in a separate window without treating it as historical performance data.
- Add `swu/decklists.py` to validate supported public deck links, encode QR data locally, retrieve through the documented SWU API with bounded timeouts/responses, validate sections, and resolve exact card IDs against the local catalog; support the supplied JSON and text deck exports, matching text identities conservatively.
- Add a non-modal window from Deck Snapshot with per-snapshot link preferences, explicit online refresh, source link, QR, section tables, counts, errors, and offline JSON/text loading.
- Preserve IDs and quantities, show unresolved identities explicitly, and keep leader/base/main/sideboard (including optional second leader) separate.
- Add synthetic service and GUI tests for valid/invalid links, JSON, catalog matching, network failures, persistence and stale asynchronous work; document provider/network/privacy limitations.
- Test the supplied public deck link only after explicit user action; run focused tests, the full suite and compilation.

### ✓ Step 17: Treat Karabast results as game outcomes
Remove the confusing Karabast match-versus-game choice while keeping HRI compatibility checks honest.
- Migrate existing Karabast snapshot unit metadata to `game` transactionally without changing counts, source provenance, or non-Karabast records.
- Enforce `game` for new Karabast imports and prevent contradictory unit edits; remove confusing GUI/CLI controls and explain the BO1/BO3-independent game-count assumption.
- Keep combined snapshots guarded against overlap and prevent comparison of game counts to match-level HRI benchmarks, with an actionable explanation and no unnecessary download.
- Add migration, import, aggregation, GUI, CLI, and HRI regression tests; run the focused tests, full suite, and compilation.

### ✓ Step 18: Filter current deck lists without extra retrieval confirmation
Make the linked-deck viewer easier to use by allowing table filters and removing the redundant fetch confirmation.
- Fetch a deck only after the user presses the retrieval button, without an additional confirmation prompt; retain the visible network/privacy disclosure.
- Add searchable, multiselect filters to deck-list table columns and a clear-filters action; filters affect visible rows only.
- Preserve full deck data and totals across filtering, retain filters through refresh, and clear stale rows when the link changes or loading fails.
- Add GUI regression tests, update `README.md`, and run focused tests, the full suite, and compilation.

### ✓ Step 19: Make deck card text readable
Keep complete card rules text accessible in the deck-list viewer without squeezing it into a fixed-height table row.
- Display a compact single-line text preview in the table and full wrapped text in a scrollable detail pane for the selected row.
- Keep detail selection tied to the correct card through sorting, filtering, refreshes, and duplicate rows; clear stale details on invalidation.
- Add GUI regression coverage and document selecting a row to read its complete card text.
- Run focused deck-view tests, the full suite, and compilation.

### ✓ Step 20: Scroll throughout the chart window
Make wheel scrolling work when the pointer is over chart content or other parts of the chart-preview window, not only over its scrollbar.
- Route wheel events from dynamically created chart widgets through their toplevel and use the chart window as a fallback scroll area.
- Choose the most specific scroll target in the window under the pointer without relying on focus or scrolling a background window.
- Preserve table scrolling and support vertical, Shift-horizontal, and Linux wheel events without double processing.
- Add Tk regression coverage for chart descendants, window controls, redraws, window overlap, and existing table scrolling.
- Run focused GUI tests, the full suite, and compilation.

### ✓ Step 21: Use descriptions above live plots
Display human-readable plot descriptions in the live chart gallery rather than raw PNG filenames.
- Map all current chart filenames to accurate labels, including the game-share heatmap, and provide a readable fallback for unknown chart names.
- Preserve internal chart keys, selection behavior, and PNG export filenames.
- Add GUI regression coverage for gallery labels, fallback behavior, chart selection, and exports.
- Run focused live-chart GUI tests, the full suite, and compilation.

### ✓ Step 22: Filter snapshots from the plot window
Make shared snapshot filtering accessible from the live chart window.
- Reuse existing leader, base, aspect and matchup filters plus the existing clear action.
- Parent filter dialogs to the window that opened them and reject stale selections.
- Keep both windows synchronized and preserve existing filter persistence and chart refresh behavior.
- Add GUI regression coverage, update `README.md`, and run focused tests, the full suite and compilation.

### ✓ Step 23: Clarify and refresh HRI benchmarks
Make HRI data acquisition understandable and accessible independently of snapshot compatibility.
- Explain Holocron Rating Index and its weekly data; add a one-press, explicit online library refresh and HRI data-page link.
- Make local file import discoverable with exact filenames; select newly imported data and clarify comparison prerequisites.
- Reuse bounded validated downloads and transactional imports; do not contact the network at startup or imply Karabast game counts match HRI match counts.
- Add GUI coverage for refresh, manual imports, errors, duplicate/concurrency handling, browser link, and comparison guards; update `README.md`.
- Run focused GUI/HRI tests, the full suite, and compilation.

### ✓ Step 24: Show overall deck statistics and maximize startup
Show overall deck performance in the highlighted Deck Snapshot area and open SWULab maximized by default.
- Add a compact overall/filtered results table beside the existing explanations, using existing analysis calculations.
- Keep breakdowns, warnings, exports and live chart filtering unchanged; handle empty results and stale states clearly.
- Prefer a maximized normal window with a screen-sized geometry fallback where native maximization is unsupported.
- Add real-Tk regression tests for selected, filtered, empty, combined and reset states, plus maximization behavior.
- Update `README.md`; run focused GUI tests, the full unittest suite and compilation.

### ✓ Step 25: Improve HRI comparisons and attribution
Compare the currently selected deck snapshot with clearly attributed HRI tournament data and remove redundant front-page notices.
- Support compatible game-level or match-level comparisons using HRI's corresponding counts; show overall reference and exact matchup comparisons without combining personal and HRI results.
- Associate comparisons with a successfully loaded current deck list, offering explicit HRI-backed leader/base choices only when identity is unavailable or ambiguous.
- Show Holocron Rating Index source and CC BY 4.0 attribution in the library, comparison results, and exports; remove the front-page offline/network notices.
- Add service, GUI, and export tests for units, identity, zero/missing data, stale results, attribution, and errors; update `README.md` and run focused tests, the full suite, and compilation.