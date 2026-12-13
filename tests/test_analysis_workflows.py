import csv
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from kabastCSVprocessing import generate_plots
from swu.analysis.full import process_match_data as process_full
from swu.cards import build_lookups
from swu.reporting import generate_reports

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

    def test_full_workflow_normalizes_lookup_data_and_reports(self):
        data = process_full([self.csv_path], self.leaders, self.bases)
        row = data.iloc[0]
        self.assertEqual(row["LeaderAspects"], ["Aggression", "Villainy"])
        self.assertEqual(row["BaseNorm"], "Cunning Base")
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
        self.assertEqual(plot_inputs["Full Dataset: "], {
            "Darth Vader | Dark Lord", "Luke Skywalker | Jedi Knight",
        })
        self.assertEqual(plot_inputs["Meta: "], {"Darth Vader | Dark Lord"})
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


if __name__ == "__main__":
    unittest.main()