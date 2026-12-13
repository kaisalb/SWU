# SWU Data Analysis

A collection of tools for analyzing and visualizing match data from Star Wars Unlimited.

## Main Tool (Full Version): `kabastCSVprocessing.py`

This script processes match data exported from Karabast (in CSV format) to generate comprehensive win rate reports and visualizations. It uses a GUI for user-friendly file selection and meta-analysis configuration.

### Features

- **Multi-File Aggregation**: Select multiple CSV files (e.g., from different sessions or decks) to combine data.
- **Robust Leader/Base Recognition**: Automatically normalizes names, handling subtitles and accents using data from `all_cards.json`.
- **Visual Reports**: Generates detailed visualizations in the `plots/` directory:
  - **Full Dataset Report**: Analysis of all matches in the selected CSVs.
  - **Meta Report**: A focused analysis on a user-selected subset of leaders, with persistent selection across runs (saved in `meta_leaders.json`).
- **Aspect-Based Analysis**: Provides deep dives into win rates by leader, base, and deck aspect combinations.
- **Custom Styling**: Visualizations use Star Wars inspired color schemes and include unique "hatching" patterns for aspect identification.

### Generated Plots

For both the Full and Meta reports, the following visualizations are produced:
- `win_rate_by_leader.png`: Win rate for each leader.
- `win_rate_by_leader_aspect.png`: Win rate broken down by leader and their base aspect.
- `win_rate_by_deck_aspect.png`: Win rate by the combination of leader and base aspects.
- `aspect_matchup_heatmap.png`: Heatmap showing performance of different aspect combinations against each other.
- `popularity_vs_winrate.png`: A bubble chart showing the relationship between how often a deck is played and its success rate.

## Standalone Executable: `SWU_Deck_Stats.exe`

For users who do not have Python installed, a pre-compiled standalone executable is available in the `dist/` directory.

### Features
- **Zero Installation**: Run the tool directly without installing Python or any libraries.
- **All-in-One**: Bundles all necessary resources (like `all_cards_min.json` and `leader_subtitles_min.json`) into a single executable file.
- **Portability**: Perfect for sharing with other players or running on different machines.

### Usage (Executable)
1. Navigate to the `dist/` folder.
2. Run `SWU_Deck_Stats.exe`.
3. Follow the same steps as the Python scripts for file selection and meta report generation.

The executable in `dist/` is a prebuilt artifact and does not include subsequent source changes; rebuild it separately when you want those changes bundled.

#### Note on Windows Defender SmartScreen
Since this is a hobbyist tool and is not digitally signed, Windows may display a **"Windows protected your PC"** message when you first run the `.exe`. 
- To run anyway: Click **"More info"** then click **"Run anyway"**.

## Requirements

### Analysis Script (`kabastCSVprocessing.py`)
- Python 3.x
- `pandas` (CSV analysis)
- `matplotlib` (plot generation)
- `tkinter` (usually included with Python)
- `openpyxl` (required with `pandas` for Excel workbook import)

## Usage (Scripts)

1. Run the analysis script:
   ```bash
   python kabastCSVprocessing.py
   ```
2. A file selection dialog will appear. Select the CSV(s) you wish to analyze.
3. Once the full report is generated, a second dialog will appear asking you to select which leaders to include in the **Meta Analysis**.
4. Results will be saved in the `plots/` folder, organized by the filename(s) of the source data.

## Utility Scripts

- `xlsx_to_json.py`: Processes the `all_sets.xlsx` file (manually compiled from official data) to generate `all_cards.json`. It handles subtitle extraction, aspect identification, and card numbering for all sets including Spark of Rebellion (SOR) up to A Lawless Time (LAW).
- `list_leaders.py`: A simple utility to list all unique leaders found in `all_cards.json`.
- `debug_hatching.py`: A visualization script to test and verify the aspect-based hatching patterns used in the main reports.

## Reusable Modules

The scripts remain supported as command-line entry points, while reusable data and report logic now lives in the `swu` package:

- `swu.cards`: loads the JSON catalog and provides `CardCatalog.search(query, card_type=None, set_code=None)` for card review, as well as leader/base lookup construction.
- `swu.card_import`: converts workbook sheets to JSON through `convert_workbook(excel_file, output_file, subtitles_file, sheet_map)`. Missing optional sheets are reported and skipped. `xlsx_to_json.main(...)` exposes the same configurable paths while retaining the default script behavior.
- `swu.analysis.full`: pandas-backed CSV processing for the comprehensive report workflow.
- `swu.reporting`: dialog-free full/meta report orchestration that accepts an analysis result and a plotting callback.

Example catalog and analysis use:

```python
from swu.cards import CardCatalog, build_lookups
from swu.analysis.full import process_match_data

catalog = CardCatalog.from_json("all_cards.json")
leaders = catalog.search("Vader", card_type="Leader")
leader_lookup, base_lookup = build_lookups(catalog.cards)
matches = process_match_data(["matches.csv"], leader_lookup, base_lookup)
```

Importing the analysis script does not create a Tk window; its GUI starts only when `main()` is run. `python -m unittest discover -s tests -v` runs the automated tests, including workbook conversion and full/meta plot generation. The source distribution provides only the full analysis workflow; the prebuilt `dist/` executable is not rebuilt as part of source changes.

## Legal Disclaimer

This tool is in no way affiliated with Disney or Fantasy Flight Games. Star Wars characters, cards, logos, and art are property of Disney and/or Fantasy Flight Games.
