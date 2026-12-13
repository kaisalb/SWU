import csv
import contextlib
import io
import json
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import swu.analysis.meta as hri_meta
from swu.analysis.meta import (
    HRI_ATTRIBUTION,
    HRI_LICENSE,
    HRI_MANIFEST_SCHEMA_VERSION,
    HRIImportValidationError,
    compare_snapshot_to_hri,
    download_latest_hri_benchmark,
    import_hri_csv,
    list_hri_card_options,
    list_hri_benchmarks,
)
from swu.analysis.storage import import_karabast, set_snapshot_outcome_unit
from swu.cli import main


MATCHUP_FIELDS = (
    "id", "meta_id", "format", "leader_a_id", "base_a_id", "base_a_category",
    "leader_b_id", "base_b_id", "base_b_category", "total_wins", "total_losses",
    "total_draws", "game_wins", "game_losses", "clean_wins", "close_wins",
    "close_losses", "clean_losses", "distinct_players_a", "populated_bands",
    "bands_with_min_five", "band_span", "band_span_with_min_five", "slope_delta_pct",
    "confidence_tier", "last_aggregated_at",
)
CARD_FIELDS = (
    "id", "card_uid", "name", "normalized_name", "card_type", "base_category", "expansion_id",
)
META_FIELDS = ("id", "slug", "name", "display_name", "format", "started_at", "ended_at")


class HRIAnalysisTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.analysis_path = self.root / "analysis.sqlite3"
        self.matchup_path = self.root / "archetype_matchup_pair_stats.csv"
        self.cards_path = self.root / "archetype_cards.csv"
        self.metas_path = self.root / "metas.csv"
        self.manifest_path = self.root / "manifest.json"
        self.personal_path = self.root / "personal.csv"
        self._write_hri_dump()
        self.personal_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\n"
            "Luke Skywalker | Jedi Knight,Cunning Base,5,3\n",
            encoding="utf-8",
        )
        self.snapshot = import_karabast(
            self.personal_path,
            "My Deck",
            database_path=self.analysis_path,
            leader_lookup={},
            base_lookup={},
        )

    def tearDown(self):
        self.temp_dir.cleanup()

    def _write_csv(self, path, fields, rows):
        with path.open("w", encoding="utf-8", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=fields)
            writer.writeheader()
            writer.writerows(rows)

    def _matchup_row(self):
        return {
            "id": "25257407", "meta_id": "11", "format": "premier",
            "leader_a_id": "1", "base_a_id": "3", "base_a_category": "",
            "leader_b_id": "2", "base_b_id": "4", "base_b_category": "",
            "total_wins": "11", "total_losses": "7", "total_draws": "2",
            "game_wins": "20", "game_losses": "18", "clean_wins": "4",
            "close_wins": "5", "close_losses": "3", "clean_losses": "2",
            "distinct_players_a": "6", "populated_bands": "3", "bands_with_min_five": "2",
            "band_span": "300", "band_span_with_min_five": "200", "slope_delta_pct": "0.5",
            "confidence_tier": "full", "last_aggregated_at": "2026-12-07 07:00:00 UTC",
        }

    def _write_hri_dump(self, matchup_rows=None, meta_rows=None):
        if matchup_rows is None:
            matchup_rows = [self._matchup_row()]
        elif isinstance(matchup_rows, dict):
            matchup_rows = [matchup_rows]
        self._write_csv(self.matchup_path, MATCHUP_FIELDS, matchup_rows)
        cards = [
            {"id": "1", "card_uid": "vader", "name": "Darth Vader", "normalized_name": "darth vader, dark lord",
             "card_type": "leader", "base_category": "", "expansion_id": "1"},
            {"id": "2", "card_uid": "luke", "name": "Luke Skywalker", "normalized_name": "luke skywalker, jedi knight",
             "card_type": "leader", "base_category": "", "expansion_id": "1"},
            {"id": "5", "card_uid": "leia", "name": "Leia Organa", "normalized_name": "leia organa, alliance general",
             "card_type": "leader", "base_category": "", "expansion_id": "1"},
            {"id": "3", "card_uid": "data-vault", "name": "Data Vault", "normalized_name": "data vault",
             "card_type": "base", "base_category": "Cunning", "expansion_id": "1"},
            {"id": "4", "card_uid": "cunning-base", "name": "Cunning Base", "normalized_name": "cunning base",
             "card_type": "base", "base_category": "Cunning", "expansion_id": "1"},
            {"id": "6", "card_uid": "command-base", "name": "Command Base", "normalized_name": "command base",
             "card_type": "base", "base_category": "Command", "expansion_id": "1"},
        ]
        metas = meta_rows or [{
            "id": "11", "slug": "jump-to-lightspeed", "name": "Jump to Lightspeed",
            "display_name": "Jump to Lightspeed", "format": "premier",
            "started_at": "2025-03-14T00:00:00Z", "ended_at": "2025-07-10T00:00:00Z",
        }]
        self._write_csv(self.cards_path, CARD_FIELDS, cards)
        self._write_csv(self.metas_path, META_FIELDS, metas)
        manifest = {
            "schema_version": HRI_MANIFEST_SCHEMA_VERSION,
            "generation": "2026-12-07",
            "generated_at": "2026-12-07T09:00:07Z",
            "license": HRI_LICENSE,
            "license_url": "https://creativecommons.org/licenses/by/4.0/",
            "attribution": HRI_ATTRIBUTION,
            "citation": "Holocron Rating Index, meta aggregate dump 2026-12-07, https://hri.gg/data",
            "files": [
                {"name": "archetype_matchup_pair_stats", "rows": len(matchup_rows), "bytes": self.matchup_path.stat().st_size},
                {"name": "archetype_cards", "rows": len(cards), "bytes": self.cards_path.stat().st_size},
                {"name": "metas", "rows": len(metas), "bytes": self.metas_path.stat().st_size},
            ],
        }
        self.manifest_path.write_text(json.dumps(manifest), encoding="utf-8")

    def _use_non_karabast_match_source(self, snapshot_id=None):
        snapshot_id = snapshot_id or self.snapshot.snapshot_id
        connection = sqlite3.connect(self.analysis_path)
        try:
            connection.execute(
                "UPDATE snapshots SET source_name = 'Synthetic match source' WHERE snapshot_id = ?",
                (snapshot_id,),
            )
            connection.commit()
        finally:
            connection.close()
        return set_snapshot_outcome_unit(snapshot_id, "match", self.analysis_path)

    def _import_hri(self):
        return import_hri_csv(
            self.matchup_path,
            cards_path=self.cards_path,
            metas_path=self.metas_path,
            manifest_path=self.manifest_path,
            database_path=self.analysis_path,
        )

    def _hri_download_responses(self, manifest=None, page=None, final_urls=None):
        manifest_data = (
            manifest if manifest is not None
            else json.loads(self.manifest_path.read_text(encoding="utf-8"))
        )
        page = page or '<a href="/data/2026-12-07/manifest.json">Current manifest</a>'
        responses = {
            "https://hri.gg/data": page.encode("utf-8"),
            "https://hri.gg/data/2026-12-07/manifest.json": json.dumps(manifest_data).encode("utf-8"),
            "https://hri.gg/data/2026-12-07/archetype_matchup_pair_stats.csv": self.matchup_path.read_bytes(),
            "https://hri.gg/data/2026-12-07/archetype_cards.csv": self.cards_path.read_bytes(),
            "https://hri.gg/data/2026-12-07/metas.csv": self.metas_path.read_bytes(),
        }

        def open_url(url):
            if url not in responses:
                raise AssertionError(f"Unexpected HRI URL requested: {url}")
            response = io.BytesIO(responses[url])
            response.geturl = lambda: (final_urls or {}).get(url, url)
            return response

        return open_url

    def test_imports_schema_accurate_weekly_dump_with_provenance_and_raw_rows(self):
        result = self._import_hri()

        self.assertEqual(result.source_name, "Holocron Rating Index")
        self.assertEqual(result.generation, "2026-12-07")
        self.assertEqual(result.schema_version, 4)
        self.assertEqual(result.format, "premier")
        self.assertEqual(result.period_start, "2025-03-14T00:00:00Z")
        self.assertEqual(result.period_end, "2025-07-10T00:00:00Z")
        self.assertEqual(result.license, "CC BY 4.0")
        self.assertEqual(result.attribution, HRI_ATTRIBUTION)

        connection = sqlite3.connect(self.analysis_path)
        try:
            dataset = connection.execute(
                "SELECT source_url, population, outcome_definition, main_file_sha256 "
                "FROM benchmark_datasets WHERE benchmark_id = ?",
                (result.benchmark_id,),
            ).fetchone()
            raw = connection.execute(
                "SELECT total_wins, total_losses, total_draws, raw_fields_json "
                "FROM benchmark_matchups WHERE benchmark_id = ?",
                (result.benchmark_id,),
            ).fetchone()
        finally:
            connection.close()
        self.assertIn("2026-12-07", dataset[0])
        self.assertIn("competitive tournament", dataset[1])
        self.assertIn("excludes draws", dataset[2])
        self.assertEqual(raw[:3], (11, 7, 2))
        self.assertEqual(json.loads(raw[3])["game_wins"], "20")

    def test_hri_import_is_idempotent_for_exact_dump_content(self):
        first = self._import_hri()
        duplicate = self._import_hri()

        self.assertFalse(first.duplicate)
        self.assertTrue(duplicate.duplicate)
        self.assertEqual(first.benchmark_id, duplicate.benchmark_id)

    def test_explicit_download_uses_latest_official_manifest_and_imports_atomically(self):
        download_directory = self.root / "hri_downloads"
        open_url = self._hri_download_responses(
            page=(
                '<a href="https://example.com/data/2027-01-01/manifest.json">bad</a>'
                '<a href="/data/2026-12-07/manifest.json">current</a>'
            )
        )
        with patch.object(hri_meta, "_open_hri_url", side_effect=open_url) as request:
            result = download_latest_hri_benchmark(
                database_path=self.analysis_path,
                download_directory=download_directory,
            )

        self.assertEqual(result.generation, "2026-12-07")
        self.assertFalse(result.duplicate)
        self.assertEqual(request.call_count, 5)
        download_folders = tuple(download_directory.glob("2026-12-07-*"))
        self.assertEqual(len(download_folders), 1)
        self.assertTrue((download_folders[0] / "manifest.json").is_file())
        self.assertEqual(len(list_hri_benchmarks(database_path=self.analysis_path)), 1)

    def test_download_rejects_manifest_mismatch_without_importing(self):
        manifest = json.loads(self.manifest_path.read_text(encoding="utf-8"))
        manifest["files"][0]["bytes"] += 1
        open_url = self._hri_download_responses(manifest=manifest)

        with patch.object(hri_meta, "_open_hri_url", side_effect=open_url):
            with self.assertRaisesRegex(HRIImportValidationError, "manifest declares"):
                download_latest_hri_benchmark(
                    database_path=self.analysis_path,
                    download_directory=self.root / "hri_downloads",
                )

        self.assertEqual(list_hri_benchmarks(database_path=self.analysis_path), [])
        self.assertFalse((self.root / "hri_downloads").exists())

    def test_download_rejects_untrusted_final_host_and_unsupported_manifest(self):
        open_url = self._hri_download_responses(
            final_urls={"https://hri.gg/data": "https://example.com/data"}
        )
        with patch.object(hri_meta, "_open_hri_url", side_effect=open_url):
            with self.assertRaisesRegex(HRIImportValidationError, "outside the official host"):
                download_latest_hri_benchmark(
                    database_path=self.analysis_path,
                    download_directory=self.root / "hri_downloads",
                )

        manifest = json.loads(self.manifest_path.read_text(encoding="utf-8"))
        manifest["schema_version"] = 3
        open_url = self._hri_download_responses(manifest=manifest)
        with patch.object(hri_meta, "_open_hri_url", side_effect=open_url):
            with self.assertRaisesRegex(HRIImportValidationError, "schema_version"):
                download_latest_hri_benchmark(
                    database_path=self.analysis_path,
                    download_directory=self.root / "hri_downloads",
                )
        self.assertEqual(list_hri_benchmarks(database_path=self.analysis_path), [])

    def test_rejects_bad_schema_and_negative_counts_before_persisting(self):
        with self.assertRaisesRegex(HRIImportValidationError, "missing required columns"):
            import_hri_csv(self.personal_path, database_path=self.analysis_path)

        bad_row = self._matchup_row()
        bad_row["total_wins"] = "-1"
        self._write_hri_dump(bad_row)
        with self.assertRaisesRegex(HRIImportValidationError, "row 2 field total_wins"):
            self._import_hri()

    def test_manifest_license_or_row_count_mismatch_is_rejected(self):
        manifest = json.loads(self.manifest_path.read_text(encoding="utf-8"))
        manifest["license"] = "Unverified"
        self.manifest_path.write_text(json.dumps(manifest), encoding="utf-8")
        with self.assertRaisesRegex(HRIImportValidationError, "CC BY 4.0"):
            self._import_hri()

        self._write_hri_dump()
        manifest = json.loads(self.manifest_path.read_text(encoding="utf-8"))
        manifest["files"][0]["rows"] = 2
        self.manifest_path.write_text(json.dumps(manifest), encoding="utf-8")
        with self.assertRaisesRegex(HRIImportValidationError, "row count"):
            self._import_hri()

    def test_hri_import_rolls_back_dataset_and_reference_rows_on_failure(self):
        from swu.analysis.storage import ensure_analysis_database

        ensure_analysis_database(self.analysis_path)
        connection = sqlite3.connect(self.analysis_path)
        try:
            connection.execute(
                "CREATE TRIGGER reject_hri_matchups BEFORE INSERT ON benchmark_matchups "
                "BEGIN SELECT RAISE(ABORT, 'benchmark row interrupted'); END"
            )
            connection.commit()
        finally:
            connection.close()

        with self.assertRaisesRegex(sqlite3.IntegrityError, "benchmark row interrupted"):
            self._import_hri()

        connection = sqlite3.connect(self.analysis_path)
        try:
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM benchmark_datasets").fetchone()[0], 0)
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM benchmark_cards").fetchone()[0], 0)
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM benchmark_matchups").fetchone()[0], 0)
        finally:
            connection.close()

    def test_compare_shows_same_orientation_match_counts_separately_and_excludes_draws(self):
        benchmark = self._import_hri()
        self._use_non_karabast_match_source()

        result = compare_snapshot_to_hri(
            self.snapshot.snapshot_id,
            benchmark.benchmark_id,
            "11",
            personal_leader="Darth Vader | Dark Lord",
            personal_base="Data Vault",
            personal_format="premier",
            database_path=self.analysis_path,
        )

        self.assertTrue(result.available)
        self.assertEqual(result.period_start, "2025-03-14T00:00:00Z")
        self.assertIn("hri.gg/data/2026-12-07", result.source_url)
        self.assertIn("different populations", result.warnings[0])
        comparison = result.comparisons[0]
        self.assertEqual((comparison.personal_wins, comparison.personal_losses), (5, 3))
        self.assertAlmostEqual(comparison.personal_win_rate, 5 / 8)
        self.assertEqual((comparison.hri_wins, comparison.hri_losses, comparison.hri_draws), (11, 7, 2))
        self.assertEqual(comparison.hri_decided, 18)
        self.assertEqual(comparison.hri_total, 20)
        self.assertAlmostEqual(comparison.hri_win_rate, 11 / 18)
        self.assertEqual(result.outcome_unit, "match")
        self.assertEqual(result.overall.hri_total, 20)

    def test_karabast_games_compare_with_weighted_hri_game_rows_and_exclude_mirrors(self):
        second = self._matchup_row()
        second.update({
            "id": "25257408", "leader_b_id": "5", "base_b_id": "6",
            "total_wins": "3", "total_losses": "7", "total_draws": "0",
            "game_wins": "5", "game_losses": "15",
        })
        mirror = self._matchup_row()
        mirror.update({
            "id": "25257409", "leader_b_id": "1", "base_b_id": "3",
            "total_wins": "100", "total_losses": "0", "total_draws": "0",
            "game_wins": "200", "game_losses": "0",
        })
        self._write_hri_dump([self._matchup_row(), second, mirror])
        benchmark = self._import_hri()

        result = compare_snapshot_to_hri(
            self.snapshot.snapshot_id, benchmark.benchmark_id, "11",
            personal_leader="Darth Vader | Dark Lord", personal_base="Data Vault",
            database_path=self.analysis_path,
        )

        self.assertTrue(result.available)
        self.assertEqual(result.outcome_unit, "game")
        self.assertEqual((result.overall.personal_wins, result.overall.personal_losses), (5, 3))
        self.assertEqual((result.overall.hri_wins, result.overall.hri_losses), (25, 33))
        self.assertEqual(result.overall.hri_draws, None)
        self.assertEqual(result.overall.hri_total, 58)
        self.assertEqual(result.overall.matchup_rows, 2)
        self.assertAlmostEqual(result.overall.hri_win_rate, 25 / 58)
        self.assertEqual(len(result.comparisons), 1)
        self.assertEqual((result.comparisons[0].hri_wins, result.comparisons[0].hri_losses), (20, 18))
        self.assertEqual(result.comparisons[0].hri_draws, None)
        self.assertAlmostEqual(result.comparisons[0].hri_win_rate, 20 / 38)
        self.assertTrue(any("derived" in warning.casefold() for warning in result.warnings))

    def test_zero_hri_games_are_undefined_and_missing_rows_explain_unavailable(self):
        zero_row = self._matchup_row()
        zero_row.update({"game_wins": "0", "game_losses": "0"})
        self._write_hri_dump(zero_row)
        zero_benchmark = self._import_hri()
        zero_result = compare_snapshot_to_hri(
            self.snapshot.snapshot_id, zero_benchmark.benchmark_id, "11",
            personal_leader="Darth Vader | Dark Lord", personal_base="Data Vault",
            database_path=self.analysis_path,
        )
        self.assertTrue(zero_result.available)
        self.assertIsNone(zero_result.overall.hri_win_rate)
        self.assertIsNone(zero_result.overall.hri_wilson_95)
        self.assertIsNone(zero_result.comparisons[0].hri_win_rate)
        self.assertIsNone(zero_result.comparisons[0].hri_wilson_95)
        self.assertTrue(any("zero decided outcomes" in warning for warning in zero_result.warnings))

        other_period_row = self._matchup_row()
        other_period_row["meta_id"] = "12"
        other_period = {
            "id": "12", "slug": "second-period", "name": "Second Period",
            "display_name": "Second Period", "format": "premier",
            "started_at": "2025-07-11T00:00:00Z", "ended_at": "2025-12-01T00:00:00Z",
        }
        self._write_hri_dump(other_period_row, [
            {
                "id": "11", "slug": "jump-to-lightspeed", "name": "Jump to Lightspeed",
                "display_name": "Jump to Lightspeed", "format": "premier",
                "started_at": "2025-03-14T00:00:00Z", "ended_at": "2025-07-10T00:00:00Z",
            },
            other_period,
        ])
        empty_benchmark = self._import_hri()
        empty_result = compare_snapshot_to_hri(
            self.snapshot.snapshot_id, empty_benchmark.benchmark_id, "11",
            personal_leader="Darth Vader | Dark Lord", personal_base="Data Vault",
            database_path=self.analysis_path,
        )
        self.assertFalse(empty_result.available)
        self.assertIsNone(empty_result.overall)
        self.assertTrue(any("no matchup rows" in reason for reason in empty_result.unavailable_reasons))

    def test_comparison_refuses_unknown_units_and_supports_hri_card_choice_lists(self):
        unknown_snapshot = import_karabast(
            self.personal_path,
            "Unknown Unit Deck",
            database_path=self.analysis_path,
            leader_lookup={},
            base_lookup={},
        )
        benchmark = self._import_hri()

        karabast_result = compare_snapshot_to_hri(
            self.snapshot.snapshot_id, benchmark.benchmark_id, "11",
            personal_leader="Darth Vader | Dark Lord", personal_base="Data Vault",
            personal_format="premier", database_path=self.analysis_path,
        )
        connection = sqlite3.connect(self.analysis_path)
        try:
            connection.execute(
                "UPDATE snapshots SET source_name = 'Synthetic unknown source' WHERE snapshot_id = ?",
                (unknown_snapshot.snapshot_id,),
            )
            connection.commit()
        finally:
            connection.close()
        set_snapshot_outcome_unit(unknown_snapshot.snapshot_id, "unknown", self.analysis_path)
        unknown_result = compare_snapshot_to_hri(
            unknown_snapshot.snapshot_id, benchmark.benchmark_id, "11",
            personal_leader="Darth Vader | Dark Lord", personal_base="Data Vault",
            personal_format="premier", database_path=self.analysis_path,
        )
        self._use_non_karabast_match_source()
        identity_result = compare_snapshot_to_hri(
            self.snapshot.snapshot_id, benchmark.benchmark_id, "11",
            personal_leader="Unknown Leader", personal_base="Unknown Base",
            personal_format="premier", database_path=self.analysis_path,
        )

        self.assertTrue(karabast_result.available)
        self.assertEqual(karabast_result.outcome_unit, "game")
        self.assertFalse(unknown_result.available)
        self.assertTrue(any("outcome unit" in reason for reason in unknown_result.unavailable_reasons))
        self.assertFalse(identity_result.available)
        self.assertTrue(any("exactly one HRI" in reason for reason in identity_result.unavailable_reasons))

        format_result = compare_snapshot_to_hri(
            self.snapshot.snapshot_id, benchmark.benchmark_id, "11",
            personal_leader="Darth Vader | Dark Lord", personal_base="Data Vault",
            personal_format="eternal", database_path=self.analysis_path,
        )
        self.assertFalse(format_result.available)
        self.assertTrue(any("does not match HRI format" in reason for reason in format_result.unavailable_reasons))

        leaders = list_hri_card_options(benchmark.benchmark_id, "leader", self.analysis_path)
        bases = list_hri_card_options(benchmark.benchmark_id, "base", self.analysis_path)
        self.assertIn(("Darth Vader | Dark Lord", "1"), leaders)
        self.assertIn(("Data Vault", "3"), bases)

    def test_comparison_does_not_reverse_orientation_or_collapse_generic_base(self):
        reverse = self._matchup_row()
        reverse.update({
            "leader_a_id": "2", "base_a_id": "4", "leader_b_id": "1", "base_b_id": "3",
        })
        self._write_hri_dump(reverse)
        benchmark = self._import_hri()
        self._use_non_karabast_match_source()
        result = compare_snapshot_to_hri(
            self.snapshot.snapshot_id, benchmark.benchmark_id, "11",
            personal_leader="Darth Vader | Dark Lord", personal_base="Data Vault",
            personal_format="premier", database_path=self.analysis_path,
        )
        self.assertFalse(result.available)
        self.assertTrue(any("reverse HRI orientation" in warning for warning in result.warnings))

        self._write_hri_dump()
        benchmark = self._import_hri()
        generic = compare_snapshot_to_hri(
            self.snapshot.snapshot_id, benchmark.benchmark_id, "11",
            personal_leader="Darth Vader | Dark Lord", personal_base="30hp-cunning-base",
            personal_format="premier", database_path=self.analysis_path,
        )
        self.assertFalse(generic.available)
        self.assertTrue(any("HP-collapsed" in reason for reason in generic.unavailable_reasons))

    def test_cli_imports_and_exports_attributed_hri_comparison(self):
        self._use_non_karabast_match_source()
        stdout = io.StringIO()
        with contextlib.redirect_stdout(stdout):
            status = main([
                "import-hri", "--file", str(self.matchup_path),
                "--cards-file", str(self.cards_path), "--metas-file", str(self.metas_path),
                "--manifest-file", str(self.manifest_path), "--database", str(self.analysis_path),
            ])
        self.assertEqual(status, 0)
        benchmark_id = json.loads(stdout.getvalue())["benchmark_id"]

        stdout = io.StringIO()
        with contextlib.redirect_stdout(stdout):
            status = main([
                "list-hri-metas", "--benchmark-id", str(benchmark_id),
                "--database", str(self.analysis_path),
            ])
        self.assertEqual(status, 0)
        available_metas = json.loads(stdout.getvalue())
        self.assertEqual(available_metas[0]["meta_id"], "11")
        self.assertEqual(available_metas[0]["format"], "premier")

        output_path = self.root / "reports" / "hri-comparison.csv"
        stdout = io.StringIO()
        stderr = io.StringIO()
        with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
            status = main([
                "compare-hri", "--database", str(self.analysis_path),
                "--snapshot-id", str(self.snapshot.snapshot_id), "--benchmark-id", str(benchmark_id),
                "--meta-id", "11", "--personal-leader", "Darth Vader | Dark Lord",
                "--personal-base", "Data Vault", "--personal-format", "premier",
                "--output", str(output_path),
            ])
        self.assertEqual(status, 0)
        self.assertTrue(json.loads(stdout.getvalue())["available"])
        self.assertIn("side-by-side", stderr.getvalue())
        with output_path.open("r", encoding="utf-8", newline="") as exported:
            rows = list(csv.DictReader(exported))
        self.assertEqual(rows[0]["scope"], "overall")
        self.assertEqual(rows[0]["hri_decided"], "18")
        self.assertEqual(rows[0]["hri_draws"], "2")
        self.assertEqual(rows[0]["attribution"], HRI_ATTRIBUTION)
        self.assertIn("https://hri.gg/data/", rows[0]["source_url"])


if __name__ == "__main__":
    unittest.main()