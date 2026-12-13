import sqlite3
import tempfile
import unittest
from pathlib import Path

from swu.analysis.statistics import revalidate_identity_corrections, summarize_snapshot
from swu.analysis.storage import import_karabast, set_identity_correction
from swu.cards import build_lookups
from swu.database import import_export


CARDS = [
    {
        "Name": "Darth Vader", "Subtitle": "Dark Lord", "Type": "Leader",
        "Aspects": ["Villainy", "Aggression"],
    },
    {
        "Name": "Luke Skywalker", "Subtitle": "Jedi Knight", "Type": "Leader",
        "Aspects": ["Heroism", "Vigilance"],
    },
    {"Name": "Cunning Base", "Type": "Base", "Aspects": ["Cunning"], "HP": "30"},
    {
        "Name": "Cunning Force Base", "Type": "Base", "Aspects": ["Cunning"], "HP": "28",
    },
    {"Name": "Vigilance Base", "Type": "Base", "Aspects": ["Vigilance"], "HP": "30"},
]

CSV_TEXT = (
    "OpponentLeader,OpponentBase,Wins,Losses,WinPercent\n"
    '"Darth Vader | Dark Lord",30hp-cunning-base,9,1,90\n'
    '"Darth Vader | Dark Lord",28hp-cunning-force-base,0,1,0\n'
    '"Luke Skywalker | Jedi Knight",30hp-vigilance-base,0,0,0\n'
    "Unknown Leader,Data Vault,1,0,100\n"
)


class AnalysisStatisticsTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.analysis_path = self.root / "analysis.sqlite3"
        self.csv_path = self.root / "opponents.csv"
        self.csv_path.write_text(CSV_TEXT, encoding="utf-8", newline="")
        self.leaders, self.bases = build_lookups(CARDS)
        self.imported = import_karabast(
            self.csv_path,
            "Hemlock Blue",
            database_path=self.analysis_path,
            leader_lookup=self.leaders,
            base_lookup=self.bases,
        )

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_summary_uses_weighted_counts_and_includes_traceable_sample_sizes(self):
        result = summarize_snapshot(self.imported.snapshot_id, database_path=self.analysis_path)

        self.assertEqual((result.wins, result.losses, result.outcomes), (10, 2, 12))
        self.assertEqual(result.rows_selected, 4)
        self.assertAlmostEqual(result.win_rate, 10 / 12)
        self.assertEqual(result.denominator_definition.split(";")[0],
                         "Win rate = sum(Wins) / (sum(Wins) + sum(Losses))")
        self.assertIn("not overall meta share", result.frequency_definition)

        vader = next(group for group in result.by_leader if group.label == "Darth Vader | Dark Lord")
        self.assertEqual((vader.wins, vader.losses, vader.outcomes, vader.row_count), (9, 2, 11, 2))
        self.assertAlmostEqual(vader.win_rate, 9 / 11)
        self.assertNotAlmostEqual(vader.win_rate, (0.9 + 0.0) / 2)
        self.assertTrue(vader.low_sample)

        base_labels = {group.label for group in result.by_base}
        self.assertIn("Cunning Base (30 HP)", base_labels)
        self.assertIn("Cunning Force Base (28 HP)", base_labels)
        unknown = next(group for group in result.by_leader if group.label == "Unknown Leader")
        self.assertEqual(unknown.resolution_status, "unknown")
        self.assertTrue(any("independent decided results" in warning for warning in result.warnings))

    def test_wilson_interval_known_example_and_personal_frequency_denominator(self):
        result = summarize_snapshot(self.imported.snapshot_id, database_path=self.analysis_path)
        full_base = next(group for group in result.by_base if group.label == "Cunning Base (30 HP)")

        self.assertEqual(full_base.outcomes, 10)
        self.assertAlmostEqual(full_base.frequency_share, 10 / 12)
        self.assertAlmostEqual(full_base.wilson_95[0], 0.5958, places=3)
        self.assertAlmostEqual(full_base.wilson_95[1], 0.9821, places=3)
        self.assertAlmostEqual(sum(group.frequency_share for group in result.opponent_frequency), 1.0)
        self.assertTrue(result.opponent_frequency[0].label.endswith("Cunning Base (30 HP)"))

    def test_filters_select_only_rows_in_the_selected_snapshot_and_zero_is_undefined(self):
        filtered = summarize_snapshot(
            self.imported.snapshot_id,
            filters={"leader": "Darth Vader | Dark Lord", "base": "Cunning Force Base (28 HP)"},
            database_path=self.analysis_path,
        )
        zero = summarize_snapshot(
            self.imported.snapshot_id,
            filters={"leader": "Luke Skywalker | Jedi Knight"},
            database_path=self.analysis_path,
        )
        aspect = summarize_snapshot(
            self.imported.snapshot_id,
            filters={"aspect": "Vigilance"},
            database_path=self.analysis_path,
        )

        self.assertEqual((filtered.rows_selected, filtered.wins, filtered.losses), (1, 0, 1))
        self.assertEqual((zero.rows_selected, zero.outcomes), (1, 0))
        self.assertIsNone(zero.win_rate)
        self.assertIsNone(zero.wilson_95)
        self.assertTrue(any("undefined" in warning for warning in zero.warnings))
        self.assertEqual((aspect.rows_selected, aspect.wins, aspect.losses), (1, 0, 0))

    def test_invalid_filters_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "Unsupported filter"):
            summarize_snapshot(
                self.imported.snapshot_id,
                filters={"rarity": "Darth Vader"},
                database_path=self.analysis_path,
            )

    def test_combined_snapshots_require_confirmation_and_use_weighted_counts(self):
        from swu.analysis.statistics import summarize_snapshots

        second_path = self.root / "Hemlock Blue v2.csv"
        second_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\n"
            '"Darth Vader | Dark Lord",30hp-cunning-base,1,9\n'
            '"Luke Skywalker | Jedi Knight",30hp-vigilance-base,2,0\n',
            encoding="utf-8",
        )
        second = import_karabast(
            second_path,
            "Hemlock Blue v2",
            database_path=self.analysis_path,
            leader_lookup=self.leaders,
            base_lookup=self.bases,
        )

        with self.assertRaisesRegex(ValueError, "confirm_disjoint=True"):
            summarize_snapshots(
                (self.imported.snapshot_id, second.snapshot_id),
                database_path=self.analysis_path,
            )

        result = summarize_snapshots(
            (self.imported.snapshot_id, second.snapshot_id),
            filters={"leader": "Darth Vader | Dark Lord"},
            confirm_disjoint=True,
            database_path=self.analysis_path,
        )

        self.assertEqual(result.snapshot_id, None)
        self.assertEqual(result.snapshot_ids, (self.imported.snapshot_id, second.snapshot_id))
        self.assertEqual((result.total_rows, result.rows_selected), (6, 3))
        self.assertEqual((result.wins, result.losses, result.outcomes), (10, 11, 21))
        self.assertAlmostEqual(result.win_rate, 10 / 21)
        vader = next(group for group in result.by_leader if group.label == "Darth Vader | Dark Lord")
        self.assertEqual((vader.wins, vader.losses, vader.row_count), (10, 11, 3))
        self.assertEqual([source["snapshot_id"] for source in result.source_snapshots],
                         [self.imported.snapshot_id, second.snapshot_id])
        self.assertIn("selected snapshots", result.frequency_definition)

    def test_combined_karabast_games_combine_and_other_match_sources_still_conflict(self):
        from swu.analysis.statistics import summarize_snapshots

        duplicate = import_karabast(
            self.csv_path,
            "Other deck",
            database_path=self.analysis_path,
            leader_lookup=self.leaders,
            base_lookup=self.bases,
        )
        with self.assertRaisesRegex(ValueError, "identical file content"):
            summarize_snapshots(
                (self.imported.snapshot_id, duplicate.snapshot_id),
                confirm_disjoint=True,
                database_path=self.analysis_path,
            )

        distinct_path = self.root / "distinct-games.csv"
        distinct_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\nLuke Skywalker | Jedi Knight,Data Vault,2,1\n",
            encoding="utf-8",
        )
        distinct = import_karabast(
            distinct_path, "Another game deck", database_path=self.analysis_path,
            leader_lookup=self.leaders, base_lookup=self.bases,
        )
        combined_games = summarize_snapshots(
            (self.imported.snapshot_id, distinct.snapshot_id),
            confirm_disjoint=True,
            database_path=self.analysis_path,
        )
        self.assertEqual((combined_games.wins, combined_games.losses), (12, 3))
        self.assertEqual(
            {item["outcome_unit"] for item in combined_games.source_snapshots},
            {"game"},
        )

        game_path = self.root / "game-results.csv"
        game_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\nLuke Skywalker | Jedi Knight,Data Vault,2,1\n",
            encoding="utf-8",
        )
        match_path = self.root / "match-results.csv"
        match_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\nLuke Skywalker | Jedi Knight,Data Vault,1,2\n",
            encoding="utf-8",
        )
        game = import_karabast(
            game_path, "Game deck", database_path=self.analysis_path,
            leader_lookup=self.leaders, base_lookup=self.bases,
        )
        match = import_karabast(
            match_path, "Match deck", database_path=self.analysis_path,
            leader_lookup=self.leaders, base_lookup=self.bases,
        )
        self.assertEqual(game.outcome_unit, "game")
        self.assertEqual(match.outcome_unit, "game")
        connection = sqlite3.connect(self.analysis_path)
        try:
            connection.execute(
                "UPDATE snapshots SET source_name = 'Synthetic match source' WHERE snapshot_id = ?",
                (match.snapshot_id,),
            )
            connection.commit()
        finally:
            connection.close()
        from swu.analysis.storage import set_snapshot_outcome_unit
        set_snapshot_outcome_unit(match.snapshot_id, "match", self.analysis_path)
        with self.assertRaisesRegex(ValueError, "Cannot combine match and game results"):
            summarize_snapshots(
                (game.snapshot_id, match.snapshot_id),
                confirm_disjoint=True,
                database_path=self.analysis_path,
            )

    def test_corrections_are_revalidated_against_catalog_updates_and_used_for_grouping(self):
        unknown_source = self.root / "unknown.csv"
        unknown_source.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\nUnlisted Pilot,Data Vault,2,1\n",
            encoding="utf-8",
        )
        imported = import_karabast(
            unknown_source,
            "Hemlock Blue",
            database_path=self.analysis_path,
            leader_lookup={},
            base_lookup={},
        )
        set_identity_correction(
            "leader", "Unlisted Pilot", "Darth Vader | Dark Lord", self.analysis_path
        )
        card_path = self.root / "card_catalog.sqlite3"
        first_payload = {
            "cards": [{"uuid": "luke", "name": "Luke Skywalker", "subtitle": "Jedi Knight",
                       "type": "Leader", "setCode": "SOR", "cardNumber": "001"}],
            "sets": [], "meta": {"totalCards": 1, "totalSets": 0},
        }
        import_export(first_payload, card_path)

        before_refresh = revalidate_identity_corrections(self.analysis_path, card_path)
        self.assertEqual(before_refresh[0].status, "unknown")

        updated_payload = {
            "cards": [{"uuid": "vader", "name": "Darth Vader", "subtitle": "Dark Lord",
                       "type": "Leader", "aspects": ["Villainy", "Aggression"],
                       "setCode": "SOR", "cardNumber": "005"}],
            "sets": [], "meta": {"totalCards": 1, "totalSets": 0},
        }
        import_export(updated_payload, card_path)
        after_refresh = revalidate_identity_corrections(self.analysis_path, card_path)
        summary = summarize_snapshot(
            imported.snapshot_id,
            database_path=self.analysis_path,
            card_database_path=card_path,
        )

        self.assertEqual(after_refresh[0].status, "matched")
        self.assertEqual(after_refresh[0].normalized_value, "Darth Vader | Dark Lord")
        self.assertIn("Darth Vader | Dark Lord", {group.label for group in summary.by_leader})
        self.assertIn("Aggression, Villainy", {group.label for group in summary.by_aspect})


if __name__ == "__main__":
    unittest.main()