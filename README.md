# SWULab

An offline-first hobby-analysis desktop application and toolkit for Star Wars Unlimited deck results and card data.

## Full-Capability Report: `kabastCSVprocessing.py`

This script processes Karabast opponent-stat CSVs and generates win-rate reports and visualizations. Its Tk dialogs start only when `main()` runs; importing the module is safe for programmatic use.

### Features

- **Validated CSV Import**: Requires opponent leader/base and non-negative Wins/Losses counts; malformed counts are not silently changed to zero.
- **Careful Catalog Matching**: Matches exact, unambiguous leader identities and preserves unknown or colliding names rather than guessing.
- **Explicit Multi-File Confirmation**: Multiple exports can overlap; the GUI asks for confirmation, and programmatic callers must explicitly set `confirm_disjoint=True`.
- **Visual Reports**: Generates detailed visualizations in the `plots/` directory:
  - **Full Dataset Report**: Analysis of all matches in the selected CSVs.
  - **Selected Opponents Report**: A personal-data subset for selected leaders, with persistent selection across runs (saved in `meta_leaders.json` for compatibility). It is not a public or tournament meta report.
- **Aspect-Based Analysis**: Provides deep dives into win rates by leader, base, and deck aspect combinations.
- **Custom Styling**: Visualizations use the desktop application's navy, slate, gold, and aspect palette, with "hatching" patterns for aspect identification.

### Generated Plots

For both the Full and Selected Opponents reports, the following visualizations are produced:
- `win_rate_by_leader.png`: Win rate for each leader.
- `win_rate_by_leader_aspect.png`: Win rate broken down by leader and their base aspect.
- `win_rate_by_deck_aspect.png`: Win rate by the combination of leader and base aspects.
- `aspect_matchup_heatmap.png`: Heatmap showing performance of different aspect combinations against each other.
- `popularity_vs_winrate.png`: A bubble chart showing the relationship between how often a deck is played and its success rate.

## Requirements

### Analysis Script (`kabastCSVprocessing.py`)
- Python 3.x
- `pandas` (CSV analysis)
- `matplotlib` (plot generation)
- `tkinter` (usually included with Python)
- `qrcode[pil]` (online deck-link retrieval and local QR display; install with `python -m pip install "qrcode[pil]"`)


## Usage (Desktop Report)

1. Run the analysis script:
   ```bash
   python kabastCSVprocessing.py
   ```
2. A file selection dialog will appear. Select the CSV(s) you wish to analyze.
3. If you selected multiple files, confirm only if they represent disjoint results; cumulative or potentially overlapping exports should be analyzed separately.
4. Once the full report is generated, a second dialog lets you select leaders for the **Selected Opponents Report**.
5. Results will be saved in the `plots/` folder, organized by the filename(s) of the source data.

## Personal Snapshot Analysis (Programmatic and CLI)

Karabast CSVs are imported as immutable, user-selected snapshots associated with a deck you name. The analysis database is independent of the card catalog and stored by default at `%LOCALAPPDATA%\SWU\analysis.sqlite3` on Windows. Imports are offline; no account credentials, automatic logins, scraping, or background requests are used.

The importer requires columns corresponding to `OpponentLeader`, `OpponentBase`, `Wins`, and `Losses`. Optional percentage columns such as `WinPercent` are informational: the application recomputes win share from Wins divided by Wins plus Losses and warns about discrepancies. A zero denominator has an undefined rate. For analysis, the application treats every Karabast win/loss count as an **individual game outcome**, regardless of whether play was BO1 or BO3. This is an application assumption, not verified source semantics: the counts do not identify match outcomes or draws, so the tool does not derive them. The supplied screenshot appears to show these fields, but the original CSV could not be opened by the file viewer, so its exact headers and encoding have **not** been verified; do not treat the screenshot as a CSV or assume the adapter is certified for that specific export.

Example command-line workflow (use `--database PATH` on each command to select another personal-analysis database):

```powershell
python -m swu.cli import-karabast --file "C:\data\opponent-stats.csv" --deck "Hemlock Blue" --observed-at 2026-12-13
python -m swu.cli list-snapshots --deck "Hemlock Blue"
python -m swu.cli analyze-snapshot --snapshot-id 1
python -m swu.cli analyze-snapshot --snapshot-id 1 --leader "Darth Vader | Dark Lord" --aspect Aggression
python -m swu.cli export-snapshot --snapshot-id 1 --table opponent-frequency --output "C:\reports\opponent-frequency.csv"
```

Personal commands are `import-karabast`, `list-snapshots`, `analyze-snapshot`, and `export-snapshot`. Use `--help` on a command for all flags. Karabast imports always record the fixed `game` outcome unit; there is no match/game override. `import-karabast` accepts `--encoding` for a known alternate encoding, optional `--observed-at`, and `--confirm-disjoint` to record an explicit user assertion; it does not automatically aggregate snapshots. Analysis always names one `--snapshot-id` and supports repeatable `--leader`, `--base`, and `--aspect` filters. CSV exports include the snapshot source, selection, sample counts, rate denominator, frequency definition, warnings, and Wilson interval bounds.

Opponent frequency is calculated within your selected snapshot from its reported game wins and losses; it is not overall meta share and does not count distinct people. The rate denominator is game Wins + game Losses; draws and match outcomes are not inferred. A 95% Wilson interval is shown with an independence caveat and low-sample warnings; it is descriptive, not a causal or predictive guarantee. Each exact duplicate import for the same source and deck is idempotent and reported; different snapshots remain separate by default. Existing analysis databases migrate Karabast unit metadata to `game` without changing stored counts or provenance.

### Optional HRI Tournament Comparison

The **Holocron Rating Index (HRI)** publishes weekly tournament data on its [data page](https://hri.gg/data). The adapter supports the verified version-4 `archetype_matchup_pair_stats.csv` table and can join `archetype_cards.csv` and `metas.csv` reference files.

- **Refresh in the GUI:** Open **HRI Data Library** and press **Download latest weekly data**. This explicit one-press request needs no selected snapshot and imports the latest validated files as a separate benchmark; it does not compare automatically.
- **Import downloaded files:** Open the data page, download `archetype_matchup_pair_stats.csv` and any optional `archetype_cards.csv`, `metas.csv`, and `manifest.json` from the same weekly version, then choose **Choose downloaded HRI files…**. The matchup file is required; manual import is offline.
- **Data scope and rights:** Original rows and metadata stay separate from personal snapshots. Downloads are bounded and schema/count/license/attribution checked. The HRI weekly dump is licensed under CC BY 4.0; this does not automatically apply to other HRI services or resources. Credit the source as **Holocron Rating Index (hri.gg)** and link to [HRI data](https://hri.gg/data).

The CLI remains offline and imports files you supply.

```powershell
python -m swu.cli import-karabast --file "C:\data\opponent-stats.csv" --deck "Vader Blue"
python -m swu.cli import-hri --file "C:\data\archetype_matchup_pair_stats.csv" --cards-file "C:\data\archetype_cards.csv" --metas-file "C:\data\metas.csv" --manifest-file "C:\data\manifest.json"
python -m swu.cli list-hri
python -m swu.cli list-hri-metas --benchmark-id 1
python -m swu.cli compare-hri --snapshot-id 1 --benchmark-id 1 --meta-id 11 --personal-leader "Darth Vader | Dark Lord of the Sith" --personal-base "Data Vault" --personal-format premier --output "C:\reports\hri-comparison.csv"
```

HRI commands are `import-hri`, `list-hri`, `list-hri-metas`, and `compare-hri`. The CLI comparison takes the personal leader, base, format, and selected HRI period explicitly; the GUI uses the selected snapshot and a loaded current deck list when its leader/base resolve unambiguously, otherwise it offers exact HRI leader/base choices. The selected period supplies the format reference. The sample commands assume a fresh analysis database; add the same `--database PATH` to every command when using a custom database. Comparisons use exact HRI card identities in the same orientation (your deck as HRI side A/row, opponent as side B/column) and the selected format/period. HRI `total_wins`, `total_losses`, and `total_draws` are match results; the separate `game_wins` and `game_losses` are used for game-level personal snapshots. Match draws remain visible and are excluded from the decided-result rate. Unknown periods, mappings, outcome units, missing denominators, reverse-only orientation, and HP-collapsed base identities produce an explicit unavailable reason rather than a guessed comparison.

The GUI's HRI comparison follows the selected snapshot in **Deck Snapshot → Compare with HRI**. It shows personal and tournament rates, Wilson intervals, and sample sizes side by side; it never pools the populations. Karabast uses game counts on both sides, while established match-level sources use HRI match totals and show draws separately. The overall HRI reference is a derived, weighted sum of exact named-base, non-mirror side-A rows; it is not an official HRI overall archetype rate and excludes category-only or unresolved opponent bases. Specific comparisons appear only for exact same-orientation opponent archetypes present in both datasets. A loaded current deck list can provide leader/base identity, but it may differ from the historical deck; without a resolvable list, choose exact HRI identities from the selectors rather than typing them. The comparison shows the HRI period, format, population, outcome definitions, sample sizes, source URL, and this required credit: **Holocron Rating Index (hri.gg)**, licensed under **CC BY 4.0** for the weekly dump. HRI data may not cover all events or play; interpret the different populations and uncertainty accordingly. No HRI data is bundled or distributed with the project.

## SWULab Desktop Application

Launch the SWULab Tkinter application with:

```powershell
python -m swu.gui
```

The main window is named **SWULab | Deck Analysis**, opens maximized, and displays an original navy, gold, and six-aspect shield emblem as its application icon and header logo. The artwork is generated locally rather than copied from official logos or card art. The interface uses six color-coded aspect badges in its legend, aspect filters, and unambiguous single-aspect breakdown rows; aspect names remain visible, and mixed or unknown values stay neutral. **Deck Snapshot** scans `%LOCALAPPDATA%\SWU\imports` for valid Karabast CSVs; use **Add CSV to folder…** to select and copy another file there. **Import multiple…** lets you select several CSVs at once; each is validated and imported as an independent snapshot using its filename stem as the deck name. The batch reports added snapshots, exact duplicates, and per-file errors separately; batch import never aggregates automatically. Use **Combine snapshots…** only when you explicitly want a temporary combined view and can confirm that the selected outcomes do not overlap. The filename stem also fills in the deck name for single-file imports; edit it before importing or select an existing snapshot, change its name, and choose **Save name for selected snapshot**. Renames affect only that snapshot; a rename that would create an exact duplicate for the destination deck is refused. The import timestamp is recorded automatically; no source/observation date is requested or inferred. Snapshots remain separately stored and exact duplicate imports for the same deck are reported without adding a second record.

The application treats Karabast wins and losses as individual game outcomes, regardless of BO1 or BO3. This is an explicit analysis assumption, not a claim about semantics verified from the unavailable raw export; match outcomes and draws are not inferred. HRI comparisons use HRI game totals for game snapshots and HRI match totals for match snapshots. Select the snapshot and HRI period; a loaded current deck list supplies leader/base identity when possible, and otherwise exact HRI identity choices are available without manual text entry.

In **Deck Snapshot**, the **Overall and filtered deck stats** table shows wins, losses, decided games, win share, and a 95% Wilson interval for the entire selected snapshot(s) and the current filters side by side. With no filters, both rows are equal; zero decided games have an undefined rate and interval. Use the Leader, Base, and Aspect multiselect controls to filter the selected snapshot; select multiple values within a category to match any of them, while active categories combine together. Choices are saved per snapshot. **Clear filters** resets the selected snapshot's analysis and breakdown filters without changing other snapshots. Right-click a breakdown heading for an Excel-style checked-value menu with Select all and Deselect all. Filtering the category column changes the analysis and charts; filters on derived numeric/statistic columns affect only the visible breakdown table, not the underlying summary or plot. The breakdown's **95% Wilson (low, then high)** heading sorts by the displayed lower endpoint first and the upper endpoint second; this is independent of sorting by win share, and undefined intervals remain last. Mouse-wheel scrolling follows the pointer over tables and filter/column-selection dialogs; Shift+wheel scrolls horizontally where supported. **View live plots…** opens the chart suite in a separate, non-modal window so the main analysis remains accessible. The preview refreshes when the selected snapshot or analysis filters change. Select several chart types together, choose one or two columns, and the images resize to fit; **Export selected chart…** and **Export all PNGs…** still save the original full-resolution images. **Export plot files…** retains the original file workflow and writes the chart suite under a uniquely named subfolder. An aspect heatmap is omitted when aspect identities are unresolved, and the status area explains that limitation. Empty filter results clear the previous preview instead of leaving stale plots visible; errors such as an unwritable export location are shown in the status area.

The live plot window also has Leader, Base, Aspect, and Opponent filters plus **Clear filters**. These open the same searchable multiselect dialogs as the main snapshot view, update the selected snapshot's saved filter state, and refresh the live plot preview.

### Combining deck iterations

Use **Combine snapshots…** to select multiple saved iterations for one temporary analysis view. The app asks you to confirm that the selected files contain distinct, non-overlapping outcomes; it blocks identical file contents and known result-unit conflicts, but cannot detect partial overlap in different exports. No snapshot rows are merged or changed, and selecting snapshots never combines them automatically. Combined totals and group rates are calculated from summed wins and losses, not averaged percentages; the summary and CSV export identify all included snapshot IDs and their source filenames. Analysis filters are saved separately for each combination, and live/exported plots use the same selected snapshots and filters. Choose **Show one snapshot** to return to a single iteration; renaming and HRI comparison remain single-snapshot operations.

### Current deck lists

Select one saved snapshot and choose **View deck list…** to open a separate window. Enter an HTTPS public deck link and **Save link** to remember it for that snapshot, then press **Get current deck…** to make the request; the button action is the user’s explicit request, so no additional confirmation dialog interrupts the workflow. The window explains that the link is sent to SWU API and that an unlisted link may be accessible to others. **Open source** opens the linked site in your browser, and **Show link QR** generates a QR code locally. The link is stored in the GUI preferences file, not in the snapshot or card database; clear the entry and save to remove it. Only links are saved: the displayed list represents the source at retrieval time, not necessarily the deck used for past results. Combined snapshot views do not have a single linked deck.

When you press the retrieval button, the app sends a locally generated QR containing the link to the public [SWU API QR decoder](https://api.swuapi.com/qr), which retrieves the deck from the provider. The API documents SWUDB, SWUBase and SWU Forge support; the supplied SWUDB example was tested, while other providers' current link formats and availability have not been independently verified. An unlisted link can grant access to anyone who receives it, including SWU API; do not enter credentials or sensitive links. No request occurs on startup or without pressing the retrieval button. Provider access, availability and reuse rights remain subject to their terms; no artwork is downloaded or bundled.

Alternatively **Open JSON or text…** opens the supplied SWUDB-style JSON (`metadata`, `leader`, `base`, `deck`, `sideboard`) or a UTF-8 text export with `Leader`, `Base`, `MainDeck` and `Sideboard` sections and `count | name | optional subtitle` rows. Right-click any table heading to open a searchable, Excel-style multiselect filter; selected values within a column are combined, and filters across columns narrow the visible rows together. Use **Clear filters** to restore the full list. Filtering changes only the table: section totals and saved source data remain unchanged, and filter choices remain available across a refresh while the deck window stays open. If the link changes or loading fails, the displayed rows are cleared so stale deck information cannot reappear. The table shows section totals, source IDs, counts, type, cost, aspects, match status and a compact single-line text preview. Select a row to read its complete card text in the wrapped, scrollable pane below the table; when local card text is unavailable, the pane says so explicitly. JSON IDs are resolved against the separately stored local catalog; text exports have no printing IDs and never invent one. Missing or conflicting matches remain explicitly unresolved. No automatic import, deck analytics or historical deck version is inferred.

**HRI Benchmark** first lists saved tournament benchmarks and supports optional side-by-side comparison; personal analysis does not require HRI. The local-file importer is hidden under optional setup and should only be used when you have suitable HRI weekly files. Comparisons display attribution, license, population, sample sizes, and any incompatibility reasons; personal and HRI results are never pooled. **Card Catalog** loads the existing local SQLite catalog automatically when present. Search covers normalized and original source fields; Type, Set, and Aspect toolbar filters allow multiple checked values, which are ORed within each field and ANDed across fields. Grouped printings match individual retained Set and Aspect values. **Clear filters** resets catalog search and all catalog value filters without changing column visibility or grouping. **Show / hide columns…** offers every field retained for each printing and saves the selection to `%LOCALAPPDATA%\SWU\gui_preferences.json` (next to the card database). Right-click any catalog heading to open a searchable checkbox filter with Select all/Deselect all; these selections persist. Large value lists show the first 500 matches and can be narrowed with search. **Group matching printings** is on by default and groups only records sharing a stable source card ID and matching card identity/text fields. The grouped row shows printing count/IDs and aggregates its set/number values; the `Printings` column preserves each printing's complete catalog/source record plus set, collector number, variant and rarity details. Turn grouping off to inspect each original printing row. The SQLite database is unchanged and no printing is discarded or merged. Missing or stale column preferences fall back to the defaults. Long file validation/imports, catalog reads, and plotting run away from the Tk event loop; errors are shown in the status area. No login, credentials, scraping, or network access are part of this interface. The original `kabastCSVprocessing.py` report popup remains available.


In **Card Catalog**, the search field covers normalized and retained source fields, including front/back card text. Plain queries match substrings; `*` matches any sequence, so `*deal*damage*` finds text containing “deal” followed later by “damage.” Use the searchable column chooser to find fields such as `FrontText`/`BackText`, and the searchable filter menus to narrow available values before selecting them.

### Card legality and printing variants

Format statuses are a local card-level reference, not a complete deck-construction rules engine. The initial reference was checked on **2026-12-13** against the official [Premier November 2026 update](https://starwarsunlimited.com/articles/premier-format-update-november-2026), [Eternal November 2026 update](https://starwarsunlimited.com/articles/eternal-format-update-november-2026), [Eternal April 2026 update](https://starwarsunlimited.com/articles/eternal-format-update-april-2026), [Eternally Unlimited](https://starwarsunlimited.com/articles/eternally-unlimited), [Icons 2027 first look](https://starwarsunlimited.com/articles/unlimited-icons), [Twin Suns 101](https://starwarsunlimited.com/articles/twin-suns-101), and [Made for Multiplayer](https://starwarsunlimited.com/articles/made-for-multiplayer). These rules are **not automatically updated**; check current official announcements and use **Configure format rules…** in the catalog to edit the reviewed date, Premier-eligible set codes, or a format's suspended identities. Preferences are stored with the GUI configuration at `%LOCALAPPDATA%\SWU\gui_preferences.json` by default.

- The initial Premier set pool is `JTL`, `LOF`, `SEC`, `LAW`, `ASH`, `HMW`, and `IC27`. It treats a card as Premier-legal when an exact name/subtitle identity has a printing in one of those sets, so an eligible reprint keeps older printings playable. The first three sets (`SOR`, `SHD`, `TWI`) are outside the current Premier pool unless reprinted in an eligible set; Twin Suns product cards such as `TS26` are also outside Premier.
- The initial Premier suspension list is Chimaera | A Frightening Reality, Koska Reeves | Warrior of Mandalore, Neel | The Cutest Boy, and Aggressive Negotiations. The initial Eternal suspension list is Data Vault (JTL #24); the November update says it remains suspended until Icons 2028 Edition. No Twin Suns suspension was identified in the checked official references on the review date. The interface uses the official term **Suspended** rather than “banned.”
- The initial Twin Suns and Eternal rules treat catalogued set printings as legal unless the exact identity is configured as suspended; the official Twin Suns starter-product cards in `TS26` are legal in Twin Suns and Eternal, not Premier. **Unknown** stays unknown when identity or set information is absent. Format checkboxes mean “legal in all selected formats”; right-click each legality column to filter exact statuses.
- The grouped catalog view combines printings only when name/subtitle and gameplay-relevant identity fields match. It keeps a paired `set · card # (variant)` list and the underlying individual printing details; conflicting type, aspect, or rules text remains separate. Turn off **Group matching printings** to inspect every row. Grouping changes only the viewer, not SQLite records.

## Reusable Modules

The scripts remain supported as command-line entry points, while reusable data and report logic now lives in the `swu` package:

- `swu.cards`: reads the local SQLite catalog and provides `CardCatalog.search(query, card_type=None, set_code=None)` for case-insensitive wildcard search across retained fields, as well as leader/base lookup construction. SQLite is the only supported catalog format.
- `swu.database`: creates the per-user SQLite catalog, preserves each source printing and its raw source fields, and records import/source/license-status metadata. Opening the catalog is offline; importing a downloaded SWU API export or fetching the API is explicit.
- `swu.analysis.imports`: dialog-free, strict CSV parsing and explicit identity resolution.
- `swu.analysis.storage`: independently versioned `analysis.sqlite3` snapshots, provenance, duplicates, and persisted identity corrections.
- `swu.analysis.statistics`: weighted single- and confirmed multi-snapshot summaries, filters, opponent-frequency tables, and Wilson intervals.
- `swu.analysis.meta`: validated offline HRI weekly-dump adapter, explicit bounded latest-dump retrieval, and compatibility-gated side-by-side comparison.
- `swu.analysis.full`: validated pandas-backed processing for the existing plot workflow.
- `swu.reporting`: dialog-free full/selected-opponents plotting orchestration, single/combined saved-snapshot chart generation to disk or in-memory PNGs, and personal-summary CSV exports with source provenance.
- `swu.decklists`: validated deck JSON/text parsing, explicit public-link retrieval and conservative local catalog resolution.
- `swu.cli`: offline personal snapshot import/list/analyze/export and HRI import/list/compare commands.
- `swu.gui`: import-safe SWULab Tkinter application; the branded window starts only with `python -m swu.gui`.

Example catalog and analysis use:

```python
from swu.cards import CardCatalog, build_lookups
from swu.analysis.imports import parse_karabast_csv
from swu.analysis.statistics import summarize_snapshot
from swu.analysis.storage import import_karabast

catalog = CardCatalog.from_database()
leaders = catalog.search("Vader", card_type="Leader")
leader_lookup, base_lookup = build_lookups(catalog.cards)
parsed = parse_karabast_csv("matches.csv", leader_lookup=leader_lookup, base_lookup=base_lookup)
snapshot = import_karabast(
    "matches.csv", "Hemlock Blue", leader_lookup=leader_lookup, base_lookup=base_lookup
)
summary = summarize_snapshot(snapshot.snapshot_id)
```

## Local Card Database

The SWU API full export is the sole supported and authoritative card-data source for this application. It is a third-party source, not an official publisher database, and its completeness has not been independently established. The SQLite database is stored in a writable per-user application-data directory (on Windows: `%LOCALAPPDATA%\SWU\card_catalog.sqlite3`). On first use, the application copies a bundled `card_catalog.sqlite3` if supplied; otherwise it creates an empty database. Python's built-in `sqlite3` module is used; no database server is required.

To import a downloaded full-export JSON file without networking, run:

```powershell
python -m swu.database import --file "C:\path\to\apiswuexport.json"
```

The import creates the per-user catalog if it does not already contain cards. If a catalog already has cards, import is refused unless `--replace` is specified. The command accepts `--database PATH` to choose another writable catalog location. To explicitly download and replace the catalog from the current [SWU API full export](https://api.swuapi.com/export/all), run `python -m swu.database refresh`; `refresh` also accepts `--url URL` for an alternate full-export endpoint. The importer validates the export envelope, counts, required card fields, and unique per-printing identifiers before replacing cards and sets in one transaction. Failed file reads, downloads, invalid exports, and interrupted writes leave existing card data intact. Variants remain separate rows even when they share the same printed set and number. Populated databases without recognized SWU API provenance are rejected during normal loading; explicitly import a full export with `--replace` to replace one.

Source records (including both-face fields when provided) and set records are retained alongside normalized fields used by the report workflow. Card text is stored in the `cards.catalog_json` normalized record and `cards.source_json` original API record rather than as standalone SQL columns; `Catalog.FrontText`, `Catalog.BackText`, and original source fields are exposed to catalog search and display. No database update is needed when those fields are already present in the imported export; an older export cannot provide text it did not contain. Local-file metadata records the absolute source path, file checksum, and export metadata; all imports mark the license status as **Unverified** and record the fact that rights holders have not been established by the import. Public API access and attribution do not establish permission to store or redistribute the data. Confirm the provider's terms and the relevant rights holders' permissions before using or distributing a database. No non-API card source is bundled or supported, and no card images are downloaded.

Importing the analysis scripts or `swu.gui` does not create a Tk window. The desktop interfaces start only when their `main()` functions are run. `python -m unittest discover -s tests -v` runs the automated tests, including CSV validation, snapshot storage, statistics, CLI export, card lookup, GUI workflows when a Tk display is available, and full/selected-opponents plot generation.

## Legal Disclaimer

This tool is in no way affiliated with Disney or Fantasy Flight Games. Star Wars characters, cards, logos, and art are property of Disney and/or Fantasy Flight Games.
