import io
import json
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from swu.cards import CardCatalog, build_lookups, load_cards
from swu.database import (
    DEFAULT_EXPORT_URL,
    ensure_database,
    get_database_metadata,
    import_export,
    import_export_file,
    load_database_cards,
    load_database_card_records,
    main,
    refresh_from_api,
)


class CardDatabaseTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.database_path = self.root / "cards.sqlite3"

    def tearDown(self):
        self.temp_dir.cleanup()

    @staticmethod
    def api_payload(cards=None):
        cards = cards or [
            {
                "uuid": "standard-printing-id",
                "externalId": 5,
                "id": "SOR_005",
                "name": "Luke Skywalker",
                "subtitle": "Faithful Friend",
                "setCode": "SOR",
                "cardNumber": "005",
                "type": "Leader",
                "aspects": ["Heroism", "Vigilance"],
                "traits": ["Jedi"],
                "text": "Front text",
                "backText": "Back text",
                "frontImageUrl": "https://example.invalid/front.jpg",
                "variantType": "Standard",
            },
            {
                "uuid": "foil-printing-id",
                "externalId": 9745,
                "id": "SOR_005",
                "name": "Luke Skywalker",
                "subtitle": "Faithful Friend",
                "setCode": "SOR",
                "cardNumber": "005",
                "type": "Leader",
                "aspects": ["Heroism", "Vigilance"],
                "text": "Front text",
                "variantType": "Standard Foil",
            },
        ]
        return {
            "cards": cards,
            "sets": [{"setCode": "SOR", "name": "Spark of Rebellion"}],
            "meta": {"totalCards": len(cards), "totalSets": 1},
        }

    def test_api_catalog_reopens_offline(self):
        import_export(self.api_payload(), self.database_path)

        with patch("swu.database.urlopen") as network_call:
            self.assertEqual(load_database_cards(self.database_path)[0]["Name"], "Luke Skywalker")
            network_call.assert_not_called()
        metadata = get_database_metadata(self.database_path)
        self.assertEqual(metadata["source_name"], "SWU API")
        self.assertEqual(metadata["license_status"], "Unverified")
        self.assertIn("not been established", metadata["rights_holder"])

    def test_default_card_loader_does_not_seed_legacy_json_or_access_network(self):
        with patch("swu.database.default_database_path", return_value=self.database_path):
            with patch("swu.database.urlopen") as network_call:
                self.assertEqual(load_cards(), [])
                network_call.assert_not_called()

    def test_local_export_import_is_offline_and_records_file_provenance(self):
        export_path = self.root / "export.json"
        export_path.write_text(json.dumps(self.api_payload()), encoding="utf-8")

        with patch("swu.database.urlopen") as network_call:
            self.assertEqual(import_export_file(export_path, self.database_path), 2)
            network_call.assert_not_called()

        cards = load_database_cards(self.database_path)
        self.assertEqual(len(cards), 2)
        self.assertEqual(cards[0]["backText"], "Back text")
        records = load_database_card_records(self.database_path)
        self.assertEqual(records[0]["Catalog.FrontText"], "Front text")
        self.assertEqual(records[0]["Catalog.BackText"], "Back text")
        self.assertEqual(records[0]["Source.text"], "Front text")
        self.assertEqual(records[0]["Source.backText"], "Back text")
        metadata = get_database_metadata(self.database_path)
        self.assertEqual(metadata["source_name"], "Local SWU API export")
        self.assertEqual(metadata["source_url"], str(export_path.resolve()))
        self.assertEqual(metadata["license_status"], "Unverified")
        self.assertEqual(metadata["card_count"], "2")

    def test_local_export_does_not_replace_catalog_without_explicit_flag(self):
        import_export(self.api_payload(), self.database_path)
        original_cards = load_database_cards(self.database_path)
        export_path = self.root / "export.json"
        export_path.write_text(json.dumps(self.api_payload()), encoding="utf-8")

        with self.assertRaisesRegex(ValueError, "already contains.*replace"):
            import_export_file(export_path, self.database_path)
        self.assertEqual(load_database_cards(self.database_path), original_cards)

        self.assertEqual(import_export_file(export_path, self.database_path, replace=True), 2)
        self.assertEqual(len(load_database_cards(self.database_path)), 2)

    def test_invalid_local_export_cannot_replace_existing_catalog(self):
        import_export(self.api_payload(), self.database_path)
        export_path = self.root / "invalid-export.json"
        payload = self.api_payload()
        payload["meta"]["totalCards"] = 50
        export_path.write_text(json.dumps(payload), encoding="utf-8")

        with self.assertRaisesRegex(ValueError, "totalCards"):
            import_export_file(export_path, self.database_path, replace=True)
        self.assertEqual(get_database_metadata(self.database_path)["source_url"], DEFAULT_EXPORT_URL)

    def test_import_command_accepts_local_file_without_network(self):
        export_path = self.root / "export.json"
        export_path.write_text(json.dumps(self.api_payload()), encoding="utf-8")

        with patch("swu.database.urlopen") as network_call:
            self.assertEqual(
                main(["--database", str(self.database_path), "import", "--file", str(export_path)]),
                0,
            )
            network_call.assert_not_called()

    def test_api_import_preserves_variants_source_fields_and_report_lookups(self):
        import_export(self.api_payload(), self.database_path, imported_at="2026-12-13T10:00:00+00:00")

        cards = load_database_cards(self.database_path)
        self.assertEqual(len(cards), 2)
        self.assertEqual(cards[0]["Name"], "Luke Skywalker")
        self.assertEqual(cards[0]["Type"], "Leader")
        self.assertEqual(cards[0]["Aspects"], ["Heroism", "Vigilance"])
        self.assertEqual(cards[0]["backText"], "Back text")
        self.assertEqual(cards[0]["frontImageUrl"], "https://example.invalid/front.jpg")
        self.assertEqual(cards[0]["VariantType"], "Standard")
        self.assertEqual(cards[1]["VariantType"], "Standard Foil")

        leader_lookup, _ = build_lookups(cards)
        self.assertEqual(leader_lookup["luke skywalker"]["subtitle"], "Faithful Friend")
        self.assertEqual(get_database_metadata(self.database_path)["source_url"], DEFAULT_EXPORT_URL)

    def test_card_catalog_uses_database_source_only(self):
        import_export(self.api_payload(), self.database_path)
        cards = load_database_cards(self.database_path)

        self.assertEqual(load_cards(self.database_path), cards)
        self.assertEqual(CardCatalog.from_database(self.database_path).search("Luke"), cards)

    def test_bundled_database_is_copied_to_writable_catalog(self):
        bundled_path = self.root / "bundled.sqlite3"
        writable_path = self.root / "writable.sqlite3"
        import_export(self.api_payload(), bundled_path)

        ensure_database(writable_path, bundled_database=bundled_path)

        self.assertEqual(load_database_cards(writable_path), load_database_cards(bundled_path))

    def test_legacy_or_unidentified_populated_catalogs_are_rejected_but_replaceable(self):
        export_path = self.root / "replacement.json"
        export_path.write_text(json.dumps(self.api_payload()), encoding="utf-8")

        for source_name in ("Local JSON seed", None):
            with self.subTest(source_name=source_name):
                path = self.root / f"legacy-{source_name or 'unknown'}.sqlite3"
                import_export(self.api_payload(), path)
                connection = sqlite3.connect(path)
                if source_name is None:
                    connection.execute("DELETE FROM metadata")
                else:
                    connection.execute(
                        "UPDATE metadata SET value = ? WHERE key = 'source_name'",
                        (source_name,),
                    )
                connection.commit()
                connection.close()

                with self.assertRaisesRegex(ValueError, "SWU API.*--replace"):
                    load_database_cards(path)

                self.assertEqual(import_export_file(export_path, path, replace=True), 2)
                self.assertEqual(len(load_database_cards(path)), 2)
                self.assertEqual(get_database_metadata(path)["source_name"], "Local SWU API export")

    def test_invalid_export_does_not_replace_catalog(self):
        import_export(self.api_payload(), self.database_path)
        original_cards = load_database_cards(self.database_path)
        duplicate_ids = self.api_payload()
        duplicate_ids["cards"][1]["uuid"] = duplicate_ids["cards"][0]["uuid"]
        duplicate_ids["meta"]["totalCards"] = 2

        with self.assertRaisesRegex(ValueError, "unique"):
            import_export(duplicate_ids, self.database_path)

        self.assertEqual(load_database_cards(self.database_path), original_cards)

    def test_count_and_required_field_validation_do_not_replace_catalog(self):
        import_export(self.api_payload(), self.database_path)
        original_cards = load_database_cards(self.database_path)
        bad_count = self.api_payload()
        bad_count["meta"]["totalCards"] = 99
        with self.assertRaisesRegex(ValueError, "totalCards"):
            import_export(bad_count, self.database_path)

        missing_name = self.api_payload()
        del missing_name["cards"][0]["name"]
        with self.assertRaisesRegex(ValueError, "name, set, collector number, and type"):
            import_export(missing_name, self.database_path)

        self.assertEqual(load_database_cards(self.database_path), original_cards)

    def test_interrupted_transaction_rolls_back_replacement(self):
        import_export(self.api_payload(), self.database_path)
        original_cards = load_database_cards(self.database_path)
        payload = self.api_payload()

        from swu import database

        insert_rows = database._insert_catalog_rows

        def fail_after_partial_insert(connection, card_rows, set_rows):
            insert_rows(connection, card_rows[:1], set_rows[:1])
            raise RuntimeError("simulated interrupted import")

        with patch("swu.database._insert_catalog_rows", side_effect=fail_after_partial_insert):
            with self.assertRaisesRegex(RuntimeError, "interrupted"):
                import_export(payload, self.database_path)

        self.assertEqual(load_database_cards(self.database_path), original_cards)

    def test_explicit_refresh_uses_supplied_response(self):
        response = io.BytesIO(json.dumps(self.api_payload()).encode("utf-8"))
        refresh_from_api(self.database_path, opener=lambda url, timeout: response)
        self.assertEqual(len(load_database_cards(self.database_path)), 2)

        response = io.BytesIO(json.dumps(self.api_payload()).encode("utf-8"))
        with patch("swu.database.urlopen", return_value=response) as network_call:
            self.assertEqual(main(["refresh", "--database", str(self.database_path)]), 0)
            network_call.assert_called_once_with(DEFAULT_EXPORT_URL, timeout=30)


if __name__ == "__main__":
    unittest.main()