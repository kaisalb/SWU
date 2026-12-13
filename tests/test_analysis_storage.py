import json
import sqlite3
import tempfile
import unittest
from pathlib import Path

from swu.analysis.storage import (
    ANALYSIS_SCHEMA_VERSION,
    ensure_analysis_database,
    get_identity_correction,
    get_snapshot,
    import_karabast,
    list_snapshots,
    load_snapshot_rows,
    rename_snapshot,
    set_identity_correction,
    set_snapshot_outcome_unit,
)
from swu.database import import_export, load_database_cards


CSV_TEXT = (
    "OpponentLeader,OpponentBase,Wins,Losses,WinPercent,Note\n"
    '"Darth Vader | Dark Lord",30hp-cunning-base,3,2,60,practice\n'
    "Unknown Leader,Data Vault,0,0,0,unresolved\n"
)


class AnalysisStorageTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.database_path = self.root / "analysis.sqlite3"
        self.csv_path = self.root / "opponents.csv"
        self.csv_path.write_text(CSV_TEXT, encoding="utf-8", newline="")

    def tearDown(self):
        self.temp_dir.cleanup()

    def import_snapshot(self, path=None, **kwargs):
        return import_karabast(
            path or self.csv_path,
            deck_id="Hemlock Blue",
            database_path=self.database_path,
            leader_lookup={},
            base_lookup={},
            **kwargs,
        )

    def test_import_persists_provenance_raw_rows_and_reopens_offline(self):
        result = self.import_snapshot(observed_at="2026-12-12")

        self.assertFalse(result.duplicate)
        self.assertEqual(result.source_name, "Karabast CSV")
        self.assertEqual(result.source_filename, "opponents.csv")
        self.assertEqual(result.observed_at, "2026-12-12")
        self.assertEqual(result.scope, "cumulative_or_unknown")
        self.assertEqual(result.outcome_unit, "game")
        self.assertEqual(result.row_count, 2)
        self.assertEqual(len(result.sha256), 64)

        snapshot = get_snapshot(result.snapshot_id, self.database_path)
        self.assertEqual(snapshot["deck_id"], "Hemlock Blue")
        self.assertEqual(snapshot["file_sha256"], result.sha256)
        self.assertEqual(snapshot["encoding"], "utf-8-sig")
        rows = load_snapshot_rows(result.snapshot_id, self.database_path)
        self.assertEqual(rows[0]["raw_fields"]["Note"], "practice")
        self.assertEqual(rows[0]["opponent_base"], "30hp-cunning-base")
        self.assertEqual(rows[0]["normalized_base"], "Cunning Base (30 HP)")
        self.assertEqual(rows[1]["win_rate"], None)
        self.assertEqual(len(list_snapshots(self.database_path)), 1)

        connection = sqlite3.connect(self.database_path)
        try:
            self.assertEqual(connection.execute("PRAGMA user_version").fetchone()[0], ANALYSIS_SCHEMA_VERSION)
        finally:
            connection.close()

    def test_karabast_import_and_existing_snapshot_cannot_be_reclassified_as_matches(self):
        imported = self.import_snapshot()

        self.assertEqual(imported.outcome_unit, "game")
        with self.assertRaisesRegex(ValueError, "Karabast.*game"):
            self.import_snapshot(outcome_unit="match")
        with self.assertRaisesRegex(ValueError, "Karabast.*game"):
            set_snapshot_outcome_unit(imported.snapshot_id, "match", self.database_path)

        self.assertEqual(get_snapshot(imported.snapshot_id, self.database_path)["outcome_unit"], "game")
        with self.assertRaisesRegex(ValueError, "outcome_unit must"):
            set_snapshot_outcome_unit(imported.snapshot_id, "best-of-three", self.database_path)

    def test_non_karabast_source_can_retain_match_unit_support(self):
        imported = self.import_snapshot()
        connection = sqlite3.connect(self.database_path)
        try:
            connection.execute(
                "UPDATE snapshots SET source_name = 'Synthetic match source' WHERE snapshot_id = ?",
                (imported.snapshot_id,),
            )
            connection.commit()
        finally:
            connection.close()

        updated = set_snapshot_outcome_unit(imported.snapshot_id, "match", self.database_path)

        self.assertEqual(updated["outcome_unit"], "match")

    def test_exact_duplicate_is_idempotent_per_deck_and_reports_it(self):
        first = self.import_snapshot()
        duplicate_path = self.root / "same-content-different-name.csv"
        duplicate_path.write_bytes(self.csv_path.read_bytes())

        duplicate = self.import_snapshot(duplicate_path)

        self.assertTrue(duplicate.duplicate)
        self.assertEqual(duplicate.snapshot_id, first.snapshot_id)
        self.assertTrue(any("exact duplicate" in warning for warning in duplicate.warnings))
        self.assertEqual(len(list_snapshots(self.database_path)), 1)

    def test_same_content_for_different_decks_is_preserved_as_separate_snapshots(self):
        first = self.import_snapshot()
        second = import_karabast(
            self.csv_path,
            deck_id="Other Deck",
            database_path=self.database_path,
            leader_lookup={},
            base_lookup={},
        )

        self.assertNotEqual(first.snapshot_id, second.snapshot_id)
        self.assertEqual(first.sha256, second.sha256)
        self.assertEqual({snapshot["deck_id"] for snapshot in list_snapshots(self.database_path)}, {
            "Hemlock Blue", "Other Deck",
        })

    def test_snapshot_deck_can_be_renamed_without_merging_and_conflicts_roll_back(self):
        first = self.import_snapshot()
        renamed = rename_snapshot(first.snapshot_id, "Corrected Deck Name", self.database_path)

        self.assertEqual(renamed["deck_id"], "Corrected Deck Name")
        self.assertEqual(list_snapshots(self.database_path, deck_id="Hemlock Blue"), [])
        second = import_karabast(
            self.csv_path,
            deck_id="Existing Deck",
            database_path=self.database_path,
            leader_lookup={},
            base_lookup={},
        )
        with self.assertRaisesRegex(ValueError, "already has an identical snapshot"):
            rename_snapshot(first.snapshot_id, "Existing Deck", self.database_path)

        self.assertEqual(get_snapshot(first.snapshot_id, self.database_path)["deck_id"], "Corrected Deck Name")
        self.assertEqual(get_snapshot(second.snapshot_id, self.database_path)["deck_id"], "Existing Deck")

    def test_different_snapshots_are_never_marked_disjoint_without_confirmation(self):
        default = self.import_snapshot()
        revised_path = self.root / "revised.csv"
        revised_path.write_text(CSV_TEXT.replace("3,2,60", "4,2,66.7"), encoding="utf-8", newline="")
        explicitly_disjoint = import_karabast(
            revised_path,
            deck_id="Hemlock Blue",
            database_path=self.database_path,
            leader_lookup={},
            base_lookup={},
            confirm_disjoint=True,
        )

        self.assertEqual(default.scope, "cumulative_or_unknown")
        self.assertEqual(explicitly_disjoint.scope, "confirmed_disjoint")
        self.assertEqual(len(list_snapshots(self.database_path, deck_id="Hemlock Blue")), 2)

    def test_invalid_csv_and_invalid_observation_date_do_not_create_snapshots(self):
        invalid_path = self.root / "invalid.csv"
        invalid_path.write_text("OpponentLeader,OpponentBase,Wins\nLuke,Base,1\n", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "missing required columns"):
            self.import_snapshot(invalid_path)

        with self.assertRaisesRegex(ValueError, "ISO date or datetime"):
            self.import_snapshot(observed_at="yesterday")

        self.assertEqual(list_snapshots(self.database_path), [])

    def test_snapshot_insert_rolls_back_all_rows_on_failure(self):
        ensure_analysis_database(self.database_path)
        connection = sqlite3.connect(self.database_path)
        try:
            connection.execute(
                "CREATE TRIGGER reject_snapshot_rows BEFORE INSERT ON snapshot_rows "
                "BEGIN SELECT RAISE(ABORT, 'row insert interrupted'); END"
            )
            connection.commit()
        finally:
            connection.close()

        with self.assertRaisesRegex(sqlite3.IntegrityError, "row insert interrupted"):
            self.import_snapshot()

        self.assertEqual(list_snapshots(self.database_path), [])
        connection = sqlite3.connect(self.database_path)
        try:
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM decks").fetchone()[0], 0)
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM snapshot_rows").fetchone()[0], 0)
        finally:
            connection.close()

    def test_identity_corrections_are_persisted_separately_from_raw_rows(self):
        set_identity_correction("leader", "Unknown Leader", "Darth Vader | Dark Lord", self.database_path)

        correction = get_identity_correction("leader", "Unknown Leader", self.database_path)
        row = load_snapshot_rows(self.import_snapshot().snapshot_id, self.database_path)[1]

        self.assertEqual(correction["corrected_value"], "Darth Vader | Dark Lord")
        self.assertEqual(row["opponent_leader"], "Unknown Leader")
        self.assertIsNone(row["normalized_leader"])

    def test_analysis_database_rejects_card_catalog_path_instead_of_mixing_schemas(self):
        card_path = self.root / "card_catalog.sqlite3"
        connection = sqlite3.connect(card_path)
        try:
            connection.execute("CREATE TABLE cards (printing_id TEXT PRIMARY KEY)")
            connection.commit()
        finally:
            connection.close()

        with self.assertRaisesRegex(ValueError, "not an analysis database"):
            ensure_analysis_database(card_path)

    def test_schema_v1_migrates_karabast_snapshots_to_games_without_losing_rows(self):
        connection = sqlite3.connect(self.database_path)
        try:
            connection.executescript(
                """
                CREATE TABLE decks (deck_id TEXT PRIMARY KEY, created_at TEXT NOT NULL);
                CREATE TABLE snapshots (
                    snapshot_id INTEGER PRIMARY KEY, deck_id TEXT NOT NULL, source_name TEXT NOT NULL,
                    source_path TEXT NOT NULL, source_filename TEXT NOT NULL, file_sha256 TEXT NOT NULL,
                    imported_at TEXT NOT NULL, observed_at TEXT, scope TEXT NOT NULL,
                    encoding TEXT NOT NULL, row_count INTEGER NOT NULL, warnings_json TEXT NOT NULL,
                    UNIQUE (source_name, deck_id, file_sha256)
                );
                CREATE TABLE snapshot_rows (
                    row_id INTEGER PRIMARY KEY, snapshot_id INTEGER NOT NULL, row_number INTEGER NOT NULL
                );
                CREATE TABLE normalization_corrections (
                    field TEXT NOT NULL, raw_value TEXT NOT NULL, corrected_value TEXT NOT NULL,
                    created_at TEXT NOT NULL, updated_at TEXT NOT NULL, PRIMARY KEY (field, raw_value)
                );
                INSERT INTO decks VALUES ('Legacy Deck', '2026-12-01T00:00:00+00:00');
                INSERT INTO snapshots VALUES (
                    7, 'Legacy Deck', 'Karabast CSV', 'old.csv', 'old.csv', 'abc',
                    '2026-12-01T00:00:00+00:00', NULL, 'cumulative_or_unknown',
                    'utf-8-sig', 0, '[]'
                );
                PRAGMA user_version = 1;
                """
            )
            connection.commit()
        finally:
            connection.close()

        ensure_analysis_database(self.database_path)

        migrated = get_snapshot(7, self.database_path)
        self.assertEqual(migrated["outcome_unit"], "game")
        self.assertEqual((migrated["source_name"], migrated["file_sha256"], migrated["row_count"]),
                         ("Karabast CSV", "abc", 0))
        connection = sqlite3.connect(self.database_path)
        try:
            self.assertEqual(connection.execute("PRAGMA user_version").fetchone()[0], ANALYSIS_SCHEMA_VERSION)
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM snapshots").fetchone()[0], 1)
        finally:
            connection.close()

    def test_schema_v2_migrates_only_karabast_units_and_preserves_snapshot_rows(self):
        connection = sqlite3.connect(self.database_path)
        try:
            connection.executescript(
                """
                CREATE TABLE decks (deck_id TEXT PRIMARY KEY, created_at TEXT NOT NULL);
                CREATE TABLE snapshots (
                    snapshot_id INTEGER PRIMARY KEY, deck_id TEXT NOT NULL, source_name TEXT NOT NULL,
                    source_path TEXT NOT NULL, source_filename TEXT NOT NULL, file_sha256 TEXT NOT NULL,
                    imported_at TEXT NOT NULL, observed_at TEXT, scope TEXT NOT NULL,
                    outcome_unit TEXT NOT NULL DEFAULT 'unknown', encoding TEXT NOT NULL,
                    row_count INTEGER NOT NULL, warnings_json TEXT NOT NULL,
                    UNIQUE (source_name, deck_id, file_sha256)
                );
                CREATE TABLE snapshot_rows (row_id INTEGER PRIMARY KEY, snapshot_id INTEGER NOT NULL,
                    row_number INTEGER NOT NULL, wins INTEGER NOT NULL, losses INTEGER NOT NULL);
                CREATE TABLE normalization_corrections (
                    field TEXT NOT NULL, raw_value TEXT NOT NULL, corrected_value TEXT NOT NULL,
                    created_at TEXT NOT NULL, updated_at TEXT NOT NULL, PRIMARY KEY (field, raw_value)
                );
                INSERT INTO decks VALUES ('Karabast Deck', '2026-12-01T00:00:00+00:00');
                INSERT INTO decks VALUES ('Other Source Deck', '2026-12-01T00:00:00+00:00');
                INSERT INTO snapshots VALUES (1, 'Karabast Deck', 'Karabast CSV', 'k.csv', 'k.csv', 'k-hash',
                    '2026-12-01T00:00:00+00:00', NULL, 'cumulative_or_unknown', 'match', 'utf-8-sig', 1, '[]');
                INSERT INTO snapshots VALUES (2, 'Other Source Deck', 'Synthetic match source', 'm.csv', 'm.csv', 'm-hash',
                    '2026-12-01T00:00:00+00:00', NULL, 'cumulative_or_unknown', 'match', 'utf-8-sig', 1, '[]');
                INSERT INTO snapshot_rows VALUES (1, 1, 1, 3, 2);
                INSERT INTO snapshot_rows VALUES (2, 2, 1, 4, 1);
                PRAGMA user_version = 2;
                """
            )
            connection.commit()
        finally:
            connection.close()

        ensure_analysis_database(self.database_path)

        self.assertEqual(get_snapshot(1, self.database_path)["outcome_unit"], "game")
        self.assertEqual(get_snapshot(2, self.database_path)["outcome_unit"], "match")
        connection = sqlite3.connect(self.database_path)
        try:
            self.assertEqual(connection.execute("SELECT SUM(wins), SUM(losses) FROM snapshot_rows").fetchone(),
                             (7, 3))
            self.assertEqual(connection.execute("PRAGMA user_version").fetchone()[0], ANALYSIS_SCHEMA_VERSION)
        finally:
            connection.close()

    def test_card_catalog_replacement_does_not_change_personal_snapshot_data(self):
        snapshot = self.import_snapshot()
        card_path = self.root / "card_catalog.sqlite3"
        original_card = {
            "uuid": "first-printing", "name": "First Card", "setCode": "SOR",
            "cardNumber": "001", "type": "Leader",
        }
        replacement_card = {
            "uuid": "replacement-printing", "name": "Replacement Card", "setCode": "SHD",
            "cardNumber": "002", "type": "Leader",
        }
        import_export({"cards": [original_card], "sets": [], "meta": {"totalCards": 1, "totalSets": 0}}, card_path)
        import_export(
            {"cards": [replacement_card], "sets": [], "meta": {"totalCards": 1, "totalSets": 0}},
            card_path,
        )

        self.assertEqual(load_database_cards(card_path)[0]["Name"], "Replacement Card")
        self.assertEqual(get_snapshot(snapshot.snapshot_id, self.database_path)["deck_id"], "Hemlock Blue")
        self.assertEqual(len(load_snapshot_rows(snapshot.snapshot_id, self.database_path)), 2)

    def test_import_results_expose_warnings_and_do_not_mutate_source_fields(self):
        result = self.import_snapshot()
        stored = load_snapshot_rows(result.snapshot_id, self.database_path)

        self.assertEqual(json.loads(json.dumps(stored[0]["raw_fields"])), stored[0]["raw_fields"])
        self.assertEqual(stored[0]["source_win_percent"], 60.0)
        self.assertAlmostEqual(stored[0]["win_rate"], 0.6)
        self.assertEqual(stored[0]["leader_status"], "unknown")


if __name__ == "__main__":
    unittest.main()