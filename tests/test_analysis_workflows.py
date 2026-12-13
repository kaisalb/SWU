import csv
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import kabastCSVprocessing as plot_module
from kabastCSVprocessing import generate_plots
from swu.analysis.full import process_match_data as process_full
from swu.analysis.imports import ImportValidationError
from swu.analysis.statistics import summarize_snapshot, summarize_snapshots
from swu.analysis.storage import import_karabast
from swu.cards import build_lookups
from swu.reporting import export_analysis_csv, generate_reports, plot_snapshot, plot_snapshots
from swu.theme import ASPECT_STYLES, PALETTE

PROJECT_ROOT = Path(__file__).resolve().parents[1]
CARD_DATA = [
    {
        "Name": "Darth Vader", "Subtitle": "Dark Lord", "Type": "Leader",
        "Set": "SOR", "Number": "005", "Aspects": ["Villainy", "Aggression"],
    },
    {
        "Name": "Luke Skywalker", "Subtitle": "Jedi Knight", "Type": "Leader",
        "Set": "SOR", "Number": "001", "Aspects": ["Heroism", "Vigilance"],
    },
    {"Name": "Cunning Base", "Type": "Base", "Aspects": ["Cunning"], "HP": "30"},
    {"Name": "Vigilance Base", "Type": "Base", "Aspects": ["Vigilance"], "HP": "30"},
]


def write_fixture(path):
    with path.open("w", encoding="utf-8", newline="") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=["OpponentLeader", "OpponentBase", "Wins", "Losses"])
        writer.writeheader()
        writer.writerows([
            {
                "OpponentLeader": "Darth Vader | Dark Lord",
                "OpponentBase": "30hp-cunning-base",
                "Wins": "3", "Losses": "2",
            },
            {
                "OpponentLeader": "Luke Skywalker | Jedi Knight",
                "OpponentBase": "30hp-vigilance-base",
                "Wins": "2", "Losses": "3",
            },
        ])


class AnalysisWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.csv_path = self.root / "matches.csv"
        write_fixture(self.csv_path)
        self.leaders, self.bases = build_lookups(CARD_DATA)

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_plot_palette_matches_the_shared_swu_theme(self):
        self.assertEqual(plot_module.SW_COLORS["Background"], PALETTE["background"])
        self.assertEqual(plot_module.SW_COLORS["Text"], PALETTE["text"])
        self.assertEqual(plot_module.SW_COLORS["Highlight"], PALETTE["gold"])
        for aspect, style in ASPECT_STYLES.items():
            self.assertEqual(plot_module.SW_COLORS[aspect], style["color"])
        self.assertEqual(plot_module.plt.rcParams["figure.facecolor"], PALETTE["background"])
        self.assertEqual(plot_module.plt.rcParams["axes.titlecolor"], PALETTE["gold"])

    def test_full_workflow_normalizes_lookup_data_and_reports(self):
        data = process_full([self.csv_path], self.leaders, self.bases)
        row = data.iloc[0]
        self.assertEqual(row["LeaderAspects"], ["Aggression", "Villainy"])
        self.assertEqual(row["BaseNorm"], "Cunning Base (30 HP)")
        self.assertEqual(row["BaseAspect"], "Cunning")
        self.assertEqual(row["Wins"], 3)
        self.assertEqual(row["Losses"], 2)
        self.assertEqual(row["DeckAspects"], "Aggression, Cunning, Villainy")

        self.assertEqual(len(data), 2)
        self.assertEqual(int(data["Wins"].sum()), 5)
        self.assertEqual(int(data["Losses"].sum()), 5)
        self.assertEqual(set(data["LeaderNorm"]), {
            "Darth Vader | Dark Lord", "Luke Skywalker | Jedi Knight",
        })

        plot_inputs = {}

        def capture_and_plot(frame, output_dir, prefix="", **kwargs):
            plot_inputs[prefix] = set(frame["LeaderNorm"])
            generate_plots(frame, output_dir, prefix=prefix, **kwargs)

        reports = generate_reports(
            data,
            self.root / "plots",
            "matches",
            capture_and_plot,
            selected_leaders=["Darth Vader | Dark Lord"],
        )
        self.assertEqual(set(reports), {"full", "selected_opponents"})
        self.assertEqual(Path(reports["selected_opponents"]).name, "selected_opponents_report")
        self.assertEqual(plot_inputs["Full Dataset: "], {
            "Darth Vader | Dark Lord", "Luke Skywalker | Jedi Knight",
        })
        self.assertEqual(plot_inputs["Selected Opponents: "], {"Darth Vader | Dark Lord"})
        expected_plots = {
            "win_rate_by_leader_aspect.png",
            "win_rate_by_deck_aspect.png",
            "win_rate_by_leader.png",
            "aspect_matchup_heatmap.png",
            "popularity_vs_winrate.png",
        }
        for report_dir in reports.values():
            self.assertEqual({path.name for path in Path(report_dir).glob("*.png")}, expected_plots)

    def test_entrypoint_imports_do_not_create_tk_windows(self):
        import_script = (
            "import tkinter; "
            "tkinter.Tk = lambda *args, **kwargs: (_ for _ in ()).throw(AssertionError('Tk created during import')); "
            "import kabastCSVprocessing"
        )
        result = subprocess.run(
            [sys.executable, "-c", import_script],
            cwd=PROJECT_ROOT,
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def test_full_workflow_rejects_invalid_counts_instead_of_coercing_them_to_zero(self):
        malformed_path = self.root / "invalid-count.csv"
        malformed_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\nDarth Vader | Dark Lord,Data Vault,invalid,0\n",
            encoding="utf-8",
        )

        with self.assertRaisesRegex(ImportValidationError, "row 2 field Wins"):
            process_full([malformed_path], self.leaders, self.bases)

    def test_multiple_exports_require_explicit_disjoint_confirmation(self):
        second_path = self.root / "second-matches.csv"
        write_fixture(second_path)

        with self.assertRaisesRegex(ValueError, "may overlap.*confirm_disjoint=True"):
            process_full([self.csv_path, second_path], self.leaders, self.bases)

        combined = process_full(
            [self.csv_path, second_path], self.leaders, self.bases, confirm_disjoint=True
        )
        self.assertEqual(len(combined), 4)
        self.assertEqual(int(combined["Wins"].sum()), 10)

    def test_saved_snapshot_can_be_filtered_and_plotted_with_original_chart_suite(self):
        imported = import_karabast(
            self.csv_path,
            "Hemlock Blue",
            database_path=self.root / "analysis.sqlite3",
            leader_lookup=self.leaders,
            base_lookup=self.bases,
        )
        summary = summarize_snapshot(imported.snapshot_id, database_path=self.root / "analysis.sqlite3")
        self.assertEqual(summary.rows_selected, 2)
        matchup = summarize_snapshot(
            imported.snapshot_id,
            filters={"opponent": ["Darth Vader | Dark Lord @ Cunning Base (30 HP)"]},
            database_path=self.root / "analysis.sqlite3",
        )
        self.assertEqual((matchup.rows_selected, matchup.wins, matchup.losses), (1, 3, 2))

        output = plot_snapshot(
            imported.snapshot_id,
            self.root / "snapshot-plots",
            filters={"leader": ["Darth Vader | Dark Lord"]},
            database_path=self.root / "analysis.sqlite3",
        )

        self.assertEqual(int(output["rows_plotted"]), 1)
        self.assertEqual(
            {path.name for path in Path(output["directory"]).glob("*.png")},
            {
                "win_rate_by_leader.png",
                "win_rate_by_leader_aspect.png",
                "win_rate_by_deck_aspect.png",
                "aspect_matchup_heatmap.png",
                "popularity_vs_winrate.png",
            },
        )

    def test_snapshot_plot_rejects_empty_filters_before_creating_charts(self):
        imported = import_karabast(
            self.csv_path,
            "Hemlock Blue",
            database_path=self.root / "analysis.sqlite3",
            leader_lookup=self.leaders,
            base_lookup=self.bases,
        )

        with self.assertRaisesRegex(ValueError, "No opponent rows match"):
            plot_snapshot(
                imported.snapshot_id,
                self.root / "empty-plots",
                filters={"leader": ["Not in this snapshot"]},
                database_path=self.root / "analysis.sqlite3",
            )
        self.assertFalse((self.root / "empty-plots").exists())

    def test_snapshot_plot_can_return_png_images_without_writing_files(self):
        database_path = self.root / "memory-analysis.sqlite3"
        imported = import_karabast(
            self.csv_path,
            "Hemlock Blue",
            database_path=database_path,
            leader_lookup=self.leaders,
            base_lookup=self.bases,
        )

        result = plot_snapshot(
            imported.snapshot_id,
            database_path=database_path,
        )

        self.assertIsNone(result["directory"])
        self.assertEqual(set(result["images"]), set(result["charts"]))
        self.assertEqual(len(result["charts"]), 5)
        self.assertTrue(all(image.startswith(b"\x89PNG\r\n\x1a\n") for image in result["images"].values()))
        self.assertEqual(list(self.root.glob("snapshot-*")), [])

    def test_combined_snapshots_export_provenance_and_render_the_chart_suite(self):
        analysis_path = self.root / "combined-analysis.sqlite3"
        first = import_karabast(
            self.csv_path, "Blue v1", database_path=analysis_path,
            leader_lookup=self.leaders, base_lookup=self.bases,
        )
        second_path = self.root / "blue-v2.csv"
        with second_path.open("w", encoding="utf-8", newline="") as csv_file:
            writer = csv.DictWriter(
                csv_file, fieldnames=["OpponentLeader", "OpponentBase", "Wins", "Losses"]
            )
            writer.writeheader()
            writer.writerows([
                {
                    "OpponentLeader": "Darth Vader | Dark Lord",
                    "OpponentBase": "30hp-cunning-base", "Wins": "5", "Losses": "0",
                },
                {
                    "OpponentLeader": "Luke Skywalker | Jedi Knight",
                    "OpponentBase": "30hp-vigilance-base", "Wins": "1", "Losses": "4",
                },
            ])
        second = import_karabast(
            second_path, "Blue v2", database_path=analysis_path,
            leader_lookup=self.leaders, base_lookup=self.bases,
        )
        summary = summarize_snapshots(
            (first.snapshot_id, second.snapshot_id),
            confirm_disjoint=True,
            database_path=analysis_path,
        )
        self.assertEqual((summary.wins, summary.losses), (11, 9))
        self.assertEqual(summary.snapshot_ids, (first.snapshot_id, second.snapshot_id))

        csv_path = export_analysis_csv(summary, self.root / "combined.csv")
        with csv_path.open(encoding="utf-8", newline="") as csv_file:
            exported = next(csv.DictReader(csv_file))
        self.assertEqual(exported["snapshot_id"], "")
        self.assertEqual(
            json.loads(exported["snapshot_ids"]),
            [first.snapshot_id, second.snapshot_id],
        )
        provenance = json.loads(exported["source_snapshots"])
        self.assertEqual(
            [source["source_filename"] for source in provenance],
            [self.csv_path.name, second_path.name],
        )

        output = plot_snapshots(
            summary.snapshot_ids,
            self.root / "combined-plots",
            confirm_disjoint=True,
            database_path=analysis_path,
        )
        self.assertEqual(output["rows_plotted"], 4)
        self.assertEqual(
            {path.name for path in Path(output["directory"]).glob("*.png")},
            {
                "win_rate_by_leader.png",
                "win_rate_by_leader_aspect.png",
                "win_rate_by_deck_aspect.png",
                "aspect_matchup_heatmap.png",
                "popularity_vs_winrate.png",
            },
        )

    def test_snapshot_plot_keeps_unresolved_identity_and_does_not_infer_aspects(self):
        unknown_csv = self.root / "unknown-opponent.csv"
        unknown_csv.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\nUnlisted Pilot,Unlisted Base,1,0\n",
            encoding="utf-8",
        )
        imported = import_karabast(
            unknown_csv,
            "Hemlock Blue",
            database_path=self.root / "unknown-analysis.sqlite3",
            leader_lookup={},
            base_lookup={},
        )

        result = plot_snapshot(
            imported.snapshot_id,
            self.root / "unknown-plots",
            database_path=self.root / "unknown-analysis.sqlite3",
        )

        self.assertEqual(result["rows_plotted"], 1)
        self.assertEqual(len(result["charts"]), 4)
        self.assertEqual(len(list(Path(result["directory"]).glob("*.png"))), 4)
        self.assertTrue(any("heatmap was omitted" in warning for warning in result["warnings"]))


if __name__ == "__main__":
    unittest.main()