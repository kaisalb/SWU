import contextlib
import csv
import io
import json
import tempfile
import unittest
from pathlib import Path

from swu.cli import main


class AnalysisCliTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.analysis_path = self.root / "analysis.sqlite3"
        self.card_path = self.root / "missing-card-catalog.sqlite3"
        self.csv_path = self.root / "opponents.csv"
        self.csv_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses,WinPercent\n"
            "Darth Vader | Dark Lord,30hp-cunning-base,3,1,75\n",
            encoding="utf-8",
        )

    def tearDown(self):
        self.temp_dir.cleanup()

    def run_cli(self, arguments):
        stdout = io.StringIO()
        stderr = io.StringIO()
        with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
            status = main(arguments)
        return status, stdout.getvalue(), stderr.getvalue()

    def test_import_list_analyze_and_export_snapshot_workflows(self):
        status, output, _ = self.run_cli([
            "import-karabast", "--file", str(self.csv_path), "--deck", "Hemlock Blue",
            "--database", str(self.analysis_path), "--card-database", str(self.card_path),
        ])
        self.assertEqual(status, 0)
        imported = json.loads(output)
        snapshot_id = imported["snapshot_id"]
        self.assertFalse(imported["duplicate"])
        self.assertEqual(imported["row_count"], 1)
        self.assertEqual(imported["outcome_unit"], "game")

        status, output, _ = self.run_cli([
            "list-snapshots", "--database", str(self.analysis_path), "--deck", "Hemlock Blue",
        ])
        self.assertEqual(status, 0)
        self.assertEqual(json.loads(output)[0]["snapshot_id"], snapshot_id)

        status, output, _ = self.run_cli([
            "analyze-snapshot", "--database", str(self.analysis_path),
            "--snapshot-id", str(snapshot_id), "--leader", "Darth Vader | Dark Lord",
        ])
        self.assertEqual(status, 0)
        analysis = json.loads(output)
        self.assertEqual((analysis["wins"], analysis["losses"], analysis["outcomes"]), (3, 1, 4))
        self.assertIn("not overall meta share", analysis["frequency_definition"])

        export_path = self.root / "reports" / "totals.csv"
        status, output, _ = self.run_cli([
            "export-snapshot", "--database", str(self.analysis_path),
            "--snapshot-id", str(snapshot_id), "--table", "totals", "--output", str(export_path),
        ])
        self.assertEqual(status, 0)
        self.assertTrue(export_path.is_file())
        with export_path.open("r", encoding="utf-8", newline="") as exported:
            rows = list(csv.DictReader(exported))
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["snapshot_id"], str(snapshot_id))
        self.assertEqual(rows[0]["wins"], "3")
        self.assertIn("Wins", rows[0]["denominator_definition"])
        self.assertIn("Wilson", rows[0]["warnings"])
        self.assertIn("Exported totals", output)

    def test_import_does_not_offer_an_outcome_unit_override(self):
        stderr = io.StringIO()
        with contextlib.redirect_stderr(stderr), self.assertRaises(SystemExit) as error:
            main([
                "import-karabast", "--file", str(self.csv_path), "--deck", "Deck",
                "--database", str(self.analysis_path), "--outcome-unit", "match",
            ])

        self.assertEqual(error.exception.code, 2)
        self.assertIn("unrecognized arguments: --outcome-unit", stderr.getvalue())
        self.assertFalse(self.analysis_path.exists())

        stderr = io.StringIO()
        with contextlib.redirect_stderr(stderr), self.assertRaises(SystemExit) as error:
            main(["set-outcome-unit", "--snapshot-id", "1", "--outcome-unit", "match"])
        self.assertEqual(error.exception.code, 2)
        self.assertIn("invalid choice", stderr.getvalue())

    def test_invalid_csv_returns_actionable_error_without_persisting_a_snapshot(self):
        invalid_path = self.root / "bad.csv"
        invalid_path.write_text("OpponentLeader,OpponentBase,Wins\nLuke,Base,one\n", encoding="utf-8")

        status, _, error = self.run_cli([
            "import-karabast", "--file", str(invalid_path), "--deck", "Deck",
            "--database", str(self.analysis_path), "--card-database", str(self.card_path),
        ])

        self.assertEqual(status, 2)
        self.assertIn("missing required columns", error)
        self.assertFalse(self.analysis_path.exists())


if __name__ == "__main__":
    unittest.main()