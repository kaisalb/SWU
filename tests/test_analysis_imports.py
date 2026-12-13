import tempfile
import unittest
from pathlib import Path

from swu.analysis.common import get_base_data, normalize_base, resolve_leader
from swu.analysis.imports import ImportValidationError, parse_karabast_csv
from swu.cards import build_lookups


LEADER_CARDS = [
    {
        "Name": "Han Solo", "Subtitle": "Reluctant Hero", "Type": "Leader",
        "Aspects": ["Heroism", "Cunning"],
    },
    {
        "Name": "Han Solo", "Subtitle": "Worth the Risk", "Type": "Leader",
        "Aspects": ["Heroism", "Aggression"],
    },
    {
        "Name": "Asajj Ventress", "Subtitle": "Unparalleled Adversary", "Type": "Leader",
        "Aspects": ["Villainy", "Aggression"],
    },
]


class KarabastImportTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.path = Path(self.temp_dir.name) / "opponents.csv"
        self.leaders, _ = build_lookups(LEADER_CARDS)

    def tearDown(self):
        self.temp_dir.cleanup()

    def write(self, text, encoding="utf-8"):
        self.path.write_text(text, encoding=encoding, newline="")
        return self.path

    def test_reads_bom_quoted_names_and_preserves_extra_fields(self):
        self.path.write_bytes(
            "\ufeffOpponentLeader,OpponentBase,Wins,Losses,WinPercent,Deck Note\n"
            '"Han Solo | Reluctant Hero",Data Vault,2,1,66.7,"local, note"\n'
            .encode("utf-8")
        )

        result = parse_karabast_csv(self.path, leader_lookup=self.leaders)

        self.assertEqual(result.encoding, "utf-8-sig")
        self.assertEqual(result.unknown_columns, ("Deck Note",))
        row = result.rows[0]
        self.assertEqual(row.opponent_leader, "Han Solo | Reluctant Hero")
        self.assertEqual(row.opponent_base, "Data Vault")
        self.assertEqual(row.raw_fields["Deck Note"], "local, note")
        self.assertEqual((row.wins, row.losses), (2, 1))
        self.assertAlmostEqual(row.win_rate, 2 / 3)
        self.assertAlmostEqual(row.source_win_percent, 66.7)
        self.assertEqual(row.leader_status, "matched")
        self.assertEqual(result.rows[0].line_number, 2)

    def test_matches_full_leader_name_and_preserves_unknown_and_ambiguous_names(self):
        self.write(
            "OpponentLeader,OpponentBase,Wins,Losses\n"
            "Han Solo | Reluctant Hero,Data Vault,1,0\n"
            "Han Solo,Data Vault,1,0\n"
            "Unlisted Leader,Unknown Base,0,1\n"
        )

        result = parse_karabast_csv(self.path, leader_lookup=self.leaders)

        self.assertEqual([row.leader_status for row in result.rows], ["matched", "ambiguous", "unknown"])
        self.assertEqual(result.rows[0].normalized_leader, "Han Solo | Reluctant Hero")
        self.assertIsNone(result.rows[1].normalized_leader)
        self.assertIsNone(result.rows[2].normalized_leader)

    def test_requires_opponent_and_count_headers(self):
        self.write("OpponentLeader,OpponentBase,Wins\nLuke Skywalker,Data Vault,1\n")

        with self.assertRaisesRegex(ImportValidationError, "missing required column.*Losses"):
            parse_karabast_csv(self.path)

    def test_rejects_invalid_and_negative_counts_with_row_context(self):
        for value in ("1.5", "-1", "one", ""):
            with self.subTest(value=value):
                self.write(
                    "OpponentLeader,OpponentBase,Wins,Losses\n"
                    f"Luke Skywalker,Data Vault,{value},0\n"
                )
                with self.assertRaisesRegex(ImportValidationError, "row 2.*Wins"):
                    parse_karabast_csv(self.path)

    def test_reports_percentage_discrepancies_and_zero_result_rate_is_undefined(self):
        self.write(
            "OpponentLeader,OpponentBase,Wins,Losses,WinPercent\n"
            "Luke Skywalker,Data Vault,2,1,50\n"
            "Unknown Leader,Unknown Base,0,0,0\n"
        )

        result = parse_karabast_csv(self.path)

        self.assertAlmostEqual(result.rows[0].win_rate, 2 / 3)
        self.assertEqual(result.rows[1].win_rate, None)
        self.assertTrue(any("row 2" in warning and "disagrees" in warning for warning in result.warnings))

    def test_invalid_source_percentage_is_warning_not_a_replacement_for_counts(self):
        self.write(
            "OpponentLeader,OpponentBase,Wins,Losses,WinPercent\n"
            "Luke Skywalker,Data Vault,1,1,unknown\n"
        )

        result = parse_karabast_csv(self.path)

        self.assertEqual(result.rows[0].win_rate, 0.5)
        self.assertIsNone(result.rows[0].source_win_percent)
        self.assertTrue(any("row 2" in warning and "WinPercent" in warning for warning in result.warnings))

    def test_encoding_errors_are_explicit_and_alternate_encoding_can_be_selected(self):
        self.path.write_bytes(
            b"OpponentLeader,OpponentBase,Wins,Losses,Note\nLuke Skywalker,Data Vault,1,0,\xff"
        )
        with self.assertRaisesRegex(ImportValidationError, "UTF-8.*encoding"):
            parse_karabast_csv(self.path)

        result = parse_karabast_csv(self.path, encoding="cp1252")
        self.assertEqual(result.encoding, "cp1252")

    def test_rejects_malformed_rows_and_duplicate_headers(self):
        self.write(
            "OpponentLeader,OpponentBase,Wins,Losses\n"
            "Luke Skywalker,Data Vault,1,0,extra\n"
        )
        with self.assertRaisesRegex(ImportValidationError, "row 2.*too many fields"):
            parse_karabast_csv(self.path)

        self.write(
            "OpponentLeader,OpponentBase,Wins,wins,Losses\n"
            "Luke Skywalker,Data Vault,1,1,0\n"
        )
        with self.assertRaisesRegex(ImportValidationError, "duplicate.*Wins"):
            parse_karabast_csv(self.path)

    def test_base_normalization_keeps_hp_and_named_base_distinctions(self):
        self.assertEqual(normalize_base("30hp-cunning-base"), "Cunning Base (30 HP)")
        self.assertEqual(normalize_base("28hp-cunning-force-base"), "Cunning Force Base (28 HP)")
        self.assertNotEqual(
            normalize_base("30hp-cunning-base"),
            normalize_base("28hp-cunning-force-base"),
        )
        self.assertEqual(normalize_base("Data Vault"), "Data Vault")
        self.assertEqual(get_base_data("Cunning Named Base (30 HP)", {}), {})
        self.assertEqual(get_base_data("Cunning Base (30 HP)", {}), {"aspect": "Cunning", "hp": "30"})

    def test_leader_resolution_is_exact_accent_insensitive_and_flags_name_collisions(self):
        leaders, _ = build_lookups([
            {"Name": "Ézra Bridger", "Subtitle": "Spectre Two", "Type": "Leader"},
            {"Name": "Han Solo", "Subtitle": "Reluctant Hero", "Type": "Leader"},
            {"Name": "Han Solo", "Subtitle": "Worth the Risk", "Type": "Leader"},
        ])

        exact = resolve_leader("Ezra Bridger | Spectre Two", leaders)
        self.assertEqual(exact.status, "matched")
        self.assertEqual(exact.normalized_name, "Ézra Bridger | Spectre Two")
        self.assertEqual(resolve_leader("Han Solo", leaders).status, "ambiguous")
        self.assertEqual(resolve_leader("Han Solo | Unknown Subtitle", leaders).status, "unknown")


if __name__ == "__main__":
    unittest.main()