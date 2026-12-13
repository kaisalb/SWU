"""Independent SQLite persistence for personal analysis snapshots."""

from dataclasses import dataclass
from datetime import date, datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import sqlite3

from .imports import parse_karabast_csv


ANALYSIS_DATABASE_FILENAME = "analysis.sqlite3"
ANALYSIS_SCHEMA_VERSION = 3
KARABAST_SOURCE_NAME = "Karabast CSV"
HRI_SOURCE_NAME = "Holocron Rating Index"
KARABAST_GAME_UNIT_NOTICE = (
    "This application treats Karabast opponent-stat wins and losses as individual game outcomes, "
    "regardless of BO1 or BO3; match outcomes and draws are not inferred."
)


@dataclass(frozen=True)
class ImportResult:
    snapshot_id: int
    deck_id: str
    source_name: str
    source_filename: str
    source_path: str
    sha256: str
    imported_at: str
    observed_at: str = None
    scope: str = "cumulative_or_unknown"
    outcome_unit: str = "game"
    row_count: int = 0
    duplicate: bool = False
    encoding: str = "utf-8-sig"
    warnings: tuple = ()


@dataclass(frozen=True)
class BenchmarkImportResult:
    benchmark_id: int
    source_name: str
    source_filename: str
    sha256: str
    generation: str
    schema_version: int
    period_start: str
    period_end: str
    format: str
    row_count: int
    duplicate: bool
    license: str
    attribution: str
    warnings: tuple = ()


def default_analysis_database_path():
    """Return the analysis database path without coupling it to the card catalog."""
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        root = Path(local_app_data) / "SWU"
    elif os.environ.get("XDG_DATA_HOME"):
        root = Path(os.environ["XDG_DATA_HOME"]) / "swu"
    elif os.name == "nt":
        root = Path.home() / "AppData" / "Local" / "SWU"
    else:
        root = Path.home() / ".local" / "share" / "swu"
    return root / ANALYSIS_DATABASE_FILENAME


def _schema_statements():
    return (
        """CREATE TABLE IF NOT EXISTS decks (
            deck_id TEXT PRIMARY KEY,
            created_at TEXT NOT NULL
        )""",
        """CREATE TABLE IF NOT EXISTS snapshots (
            snapshot_id INTEGER PRIMARY KEY,
            deck_id TEXT NOT NULL REFERENCES decks(deck_id),
            source_name TEXT NOT NULL,
            source_path TEXT NOT NULL,
            source_filename TEXT NOT NULL,
            file_sha256 TEXT NOT NULL,
            imported_at TEXT NOT NULL,
            observed_at TEXT,
            scope TEXT NOT NULL CHECK (scope IN ('cumulative_or_unknown', 'confirmed_disjoint')),
            outcome_unit TEXT NOT NULL DEFAULT 'unknown' CHECK (outcome_unit IN ('unknown', 'match', 'game')),
            encoding TEXT NOT NULL,
            row_count INTEGER NOT NULL CHECK (row_count >= 0),
            warnings_json TEXT NOT NULL,
            UNIQUE (source_name, deck_id, file_sha256)
        )""",
        "CREATE INDEX IF NOT EXISTS idx_snapshots_deck ON snapshots(deck_id, snapshot_id)",
        """CREATE TABLE IF NOT EXISTS snapshot_rows (
            row_id INTEGER PRIMARY KEY,
            snapshot_id INTEGER NOT NULL REFERENCES snapshots(snapshot_id) ON DELETE CASCADE,
            row_number INTEGER NOT NULL,
            opponent_leader TEXT NOT NULL,
            opponent_base TEXT NOT NULL,
            wins INTEGER NOT NULL CHECK (wins >= 0),
            losses INTEGER NOT NULL CHECK (losses >= 0),
            source_win_percent REAL,
            win_rate REAL,
            normalized_leader TEXT,
            leader_status TEXT NOT NULL,
            leader_aspects_json TEXT NOT NULL,
            normalized_base TEXT NOT NULL,
            base_aspect TEXT,
            base_hp TEXT,
            raw_fields_json TEXT NOT NULL,
            UNIQUE (snapshot_id, row_number)
        )""",
        "CREATE INDEX IF NOT EXISTS idx_snapshot_rows_snapshot ON snapshot_rows(snapshot_id, row_number)",
        """CREATE TABLE IF NOT EXISTS normalization_corrections (
            field TEXT NOT NULL CHECK (field IN ('leader', 'base')),
            raw_value TEXT NOT NULL,
            corrected_value TEXT NOT NULL,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (field, raw_value)
        )""",
        """CREATE TABLE IF NOT EXISTS benchmark_datasets (
            benchmark_id INTEGER PRIMARY KEY,
            source_name TEXT NOT NULL,
            source_url TEXT NOT NULL,
            source_path TEXT NOT NULL,
            source_filename TEXT NOT NULL,
            main_file_sha256 TEXT NOT NULL,
            file_sha256 TEXT NOT NULL,
            cards_filename TEXT,
            cards_sha256 TEXT,
            metas_filename TEXT,
            metas_sha256 TEXT,
            imported_at TEXT NOT NULL,
            generation TEXT,
            schema_version INTEGER,
            period_start TEXT,
            period_end TEXT,
            format TEXT NOT NULL,
            population TEXT NOT NULL,
            outcome_definition TEXT NOT NULL,
            license TEXT NOT NULL,
            attribution TEXT NOT NULL,
            row_count INTEGER NOT NULL CHECK (row_count >= 0),
            manifest_json TEXT,
            warnings_json TEXT NOT NULL,
            UNIQUE (source_name, file_sha256)
        )""",
        """CREATE TABLE IF NOT EXISTS benchmark_matchups (
            benchmark_id INTEGER NOT NULL REFERENCES benchmark_datasets(benchmark_id) ON DELETE CASCADE,
            row_number INTEGER NOT NULL,
            meta_id TEXT NOT NULL,
            format TEXT NOT NULL,
            leader_a_id TEXT,
            base_a_id TEXT,
            base_a_category TEXT,
            leader_b_id TEXT,
            base_b_id TEXT,
            base_b_category TEXT,
            total_wins INTEGER NOT NULL CHECK (total_wins >= 0),
            total_losses INTEGER NOT NULL CHECK (total_losses >= 0),
            total_draws INTEGER NOT NULL CHECK (total_draws >= 0),
            game_wins INTEGER NOT NULL CHECK (game_wins >= 0),
            game_losses INTEGER NOT NULL CHECK (game_losses >= 0),
            confidence_tier TEXT,
            last_aggregated_at TEXT,
            raw_fields_json TEXT NOT NULL,
            PRIMARY KEY (benchmark_id, row_number)
        )""",
        "CREATE INDEX IF NOT EXISTS idx_benchmark_matchups_lookup ON benchmark_matchups(benchmark_id, meta_id, format, leader_a_id, base_a_id, leader_b_id, base_b_id)",
        """CREATE TABLE IF NOT EXISTS benchmark_cards (
            benchmark_id INTEGER NOT NULL REFERENCES benchmark_datasets(benchmark_id) ON DELETE CASCADE,
            hri_card_id TEXT NOT NULL,
            card_uid TEXT,
            name TEXT NOT NULL,
            normalized_name TEXT,
            card_type TEXT,
            base_category TEXT,
            expansion_id TEXT,
            raw_fields_json TEXT NOT NULL,
            PRIMARY KEY (benchmark_id, hri_card_id)
        )""",
        """CREATE TABLE IF NOT EXISTS benchmark_metas (
            benchmark_id INTEGER NOT NULL REFERENCES benchmark_datasets(benchmark_id) ON DELETE CASCADE,
            meta_id TEXT NOT NULL,
            slug TEXT,
            name TEXT,
            display_name TEXT,
            format TEXT NOT NULL,
            started_at TEXT,
            ended_at TEXT,
            raw_fields_json TEXT NOT NULL,
            PRIMARY KEY (benchmark_id, meta_id)
        )""",
    )


def ensure_analysis_database(database_path=None):
    """Create the versioned personal-analysis schema without touching card data."""
    path = Path(database_path) if database_path is not None else default_analysis_database_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(str(path))
    try:
        version = connection.execute("PRAGMA user_version").fetchone()[0]
        tables = {
            row[0]
            for row in connection.execute(
                "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'"
            )
        }
        if "cards" in tables or "sets" in tables:
            raise ValueError(f"Database at {path} is not an analysis database; use a separate analysis.sqlite3")
        if version > ANALYSIS_SCHEMA_VERSION:
            raise ValueError(
                f"Analysis database at {path} uses unsupported schema version {version}"
            )
        if version not in {0, 1, 2, ANALYSIS_SCHEMA_VERSION}:
            raise ValueError(f"Analysis database at {path} has unsupported schema version {version}")
        core_tables = {"decks", "snapshots", "snapshot_rows", "normalization_corrections"}
        if version in {0, 1, 2} and tables and not core_tables.issubset(tables):
            raise ValueError(f"Existing database at {path} is not an analysis database")
        try:
            connection.execute("BEGIN IMMEDIATE")
            if version in {0, 1, 2} and "snapshots" in tables:
                snapshot_columns = {
                    row[1] for row in connection.execute("PRAGMA table_info(snapshots)")
                }
                if "outcome_unit" not in snapshot_columns:
                    connection.execute(
                        "ALTER TABLE snapshots ADD COLUMN outcome_unit TEXT NOT NULL DEFAULT 'unknown' "
                        "CHECK (outcome_unit IN ('unknown', 'match', 'game'))"
                    )
                if version < ANALYSIS_SCHEMA_VERSION:
                    connection.execute(
                        "UPDATE snapshots SET outcome_unit = 'game' WHERE source_name = ?",
                        (KARABAST_SOURCE_NAME,),
                    )
            for statement in _schema_statements():
                connection.execute(statement)
            connection.execute(f"PRAGMA user_version = {ANALYSIS_SCHEMA_VERSION}")
            connection.commit()
        except Exception:
            connection.rollback()
            raise
    finally:
        connection.close()
    return path


def _connect(database_path=None):
    path = ensure_analysis_database(database_path)
    connection = sqlite3.connect(str(path))
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def _sha256_file(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _validate_deck_id(deck_id):
    normalized = str(deck_id or "").strip()
    if not normalized:
        raise ValueError("A non-empty user-supplied deck_id is required")
    return normalized


def _validate_observed_at(observed_at):
    if observed_at is None or observed_at == "":
        return None
    if isinstance(observed_at, datetime):
        return observed_at.isoformat()
    if isinstance(observed_at, date):
        return observed_at.isoformat()
    value = str(observed_at).strip()
    try:
        date.fromisoformat(value)
    except ValueError:
        try:
            datetime.fromisoformat(value.replace("Z", "+00:00"))
        except ValueError as error:
            raise ValueError("observed_at must be an ISO date or datetime") from error
    return value


def _utc_now():
    return datetime.now(timezone.utc).isoformat()


def _load_lookups(leader_lookup, base_lookup, card_database_path):
    if leader_lookup is not None and base_lookup is not None:
        return leader_lookup, base_lookup, ()
    from ..cards import build_lookups, load_cards
    from ..database import default_database_path

    catalog_path = Path(card_database_path) if card_database_path is not None else default_database_path()
    if not catalog_path.is_file():
        return (
            leader_lookup if leader_lookup is not None else {},
            base_lookup if base_lookup is not None else {},
            (
                "Card catalog is unavailable; opponent names and bases were retained without catalog matching",
            ),
        )
    try:
        catalog_leaders, catalog_bases = build_lookups(load_cards(catalog_path))
    except (OSError, sqlite3.Error, ValueError) as error:
        return (
            leader_lookup if leader_lookup is not None else {},
            base_lookup if base_lookup is not None else {},
            (f"Card catalog could not be loaded ({error}); raw opponent identities were retained",),
        )
    return (
        leader_lookup if leader_lookup is not None else catalog_leaders,
        base_lookup if base_lookup is not None else catalog_bases,
        (),
    )


def _result_from_row(row, duplicate=False, warnings=None):
    stored_warnings = json.loads(row["warnings_json"])
    if warnings is not None:
        stored_warnings = list(warnings)
    return ImportResult(
        snapshot_id=row["snapshot_id"],
        deck_id=row["deck_id"],
        source_name=row["source_name"],
        source_filename=row["source_filename"],
        source_path=row["source_path"],
        sha256=row["file_sha256"],
        imported_at=row["imported_at"],
        observed_at=row["observed_at"],
        scope=row["scope"],
        outcome_unit=row["outcome_unit"],
        row_count=row["row_count"],
        duplicate=duplicate,
        encoding=row["encoding"],
        warnings=tuple(stored_warnings),
    )


def import_karabast(
    path,
    deck_id,
    observed_at=None,
    database_path=None,
    card_database_path=None,
    encoding="utf-8-sig",
    outcome_unit="game",
    confirm_disjoint=False,
    leader_lookup=None,
    base_lookup=None,
):
    """Validate and transactionally persist one user-selected Karabast snapshot."""
    source_path = Path(path)
    deck_id = _validate_deck_id(deck_id)
    observed_at = _validate_observed_at(observed_at)
    if outcome_unit != "game":
        raise ValueError(f"{KARABAST_GAME_UNIT_NOTICE} Karabast imports require outcome_unit='game'.")
    source_sha256 = _sha256_file(source_path)
    leader_lookup, base_lookup, catalog_warnings = _load_lookups(
        leader_lookup, base_lookup, card_database_path
    )
    parsed = parse_karabast_csv(
        source_path,
        encoding=encoding,
        leader_lookup=leader_lookup,
        base_lookup=base_lookup,
    )
    if _sha256_file(source_path) != source_sha256:
        raise ValueError(f"Source file changed while being imported; retry with a stable file: {source_path}")

    source_name = KARABAST_SOURCE_NAME
    source_filename = source_path.name
    scope = "confirmed_disjoint" if confirm_disjoint is True else "cumulative_or_unknown"
    warnings = list(parsed.warnings) + list(catalog_warnings)
    imported_at = _utc_now()
    db_path = ensure_analysis_database(database_path)
    connection = sqlite3.connect(str(db_path))
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    try:
        connection.execute("BEGIN IMMEDIATE")
        existing = connection.execute(
            """SELECT * FROM snapshots
               WHERE source_name = ? AND deck_id = ? AND file_sha256 = ?""",
            (source_name, deck_id, source_sha256),
        ).fetchone()
        if existing:
            duplicate_warnings = json.loads(existing["warnings_json"])
            duplicate_warnings.append(
                f"exact duplicate content for deck {deck_id!r} was already imported as snapshot {existing['snapshot_id']}"
            )
            connection.commit()
            return _result_from_row(existing, duplicate=True, warnings=duplicate_warnings)

        connection.execute(
            "INSERT OR IGNORE INTO decks (deck_id, created_at) VALUES (?, ?)",
            (deck_id, imported_at),
        )
        cursor = connection.execute(
            """INSERT INTO snapshots (
                   deck_id, source_name, source_path, source_filename, file_sha256,
                   imported_at, observed_at, scope, outcome_unit, encoding, row_count, warnings_json
               ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                deck_id,
                source_name,
                parsed.source_path,
                source_filename,
                source_sha256,
                imported_at,
                observed_at,
                scope,
                outcome_unit,
                parsed.encoding,
                len(parsed.rows),
                json.dumps(warnings, ensure_ascii=False),
            ),
        )
        snapshot_id = cursor.lastrowid
        for row in parsed.rows:
            connection.execute(
                """INSERT INTO snapshot_rows (
                       snapshot_id, row_number, opponent_leader, opponent_base, wins, losses,
                       source_win_percent, win_rate, normalized_leader, leader_status,
                       leader_aspects_json, normalized_base, base_aspect, base_hp, raw_fields_json
                   ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    snapshot_id,
                    row.line_number,
                    row.opponent_leader,
                    row.opponent_base,
                    row.wins,
                    row.losses,
                    row.source_win_percent,
                    row.win_rate,
                    row.normalized_leader,
                    row.leader_status,
                    json.dumps(row.leader_aspects, ensure_ascii=False),
                    row.normalized_base,
                    row.base_aspect,
                    row.base_hp,
                    json.dumps(row.raw_fields, ensure_ascii=False, sort_keys=True),
                ),
            )
        connection.commit()
        stored = connection.execute(
            "SELECT * FROM snapshots WHERE snapshot_id = ?", (snapshot_id,)
        ).fetchone()
        return _result_from_row(stored)
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def list_snapshots(database_path=None, deck_id=None):
    connection = _connect(database_path)
    try:
        if deck_id is None:
            rows = connection.execute(
                "SELECT * FROM snapshots ORDER BY snapshot_id"
            ).fetchall()
        else:
            rows = connection.execute(
                "SELECT * FROM snapshots WHERE deck_id = ? ORDER BY snapshot_id",
                (_validate_deck_id(deck_id),),
            ).fetchall()
        results = []
        for row in rows:
            result = dict(row)
            result["warnings"] = tuple(json.loads(result.pop("warnings_json")))
            results.append(result)
        return results
    finally:
        connection.close()


def get_snapshot(snapshot_id, database_path=None):
    connection = _connect(database_path)
    try:
        row = connection.execute(
            "SELECT * FROM snapshots WHERE snapshot_id = ?", (snapshot_id,)
        ).fetchone()
        if row is None:
            raise KeyError(f"Snapshot {snapshot_id} does not exist")
        result = dict(row)
        result["warnings"] = tuple(json.loads(result.pop("warnings_json")))
        return result
    finally:
        connection.close()


def set_snapshot_outcome_unit(snapshot_id, outcome_unit, database_path=None):
    """Set units for non-Karabast sources; Karabast snapshots always represent games."""
    if outcome_unit not in {"unknown", "match", "game"}:
        raise ValueError("outcome_unit must be 'unknown', 'match', or 'game'")
    connection = _connect(database_path)
    try:
        connection.execute("BEGIN IMMEDIATE")
        snapshot = connection.execute(
            "SELECT source_name FROM snapshots WHERE snapshot_id = ?", (snapshot_id,)
        ).fetchone()
        if snapshot is None:
            raise KeyError(f"Snapshot {snapshot_id} does not exist")
        if snapshot["source_name"] == KARABAST_SOURCE_NAME and outcome_unit != "game":
            raise ValueError(f"{KARABAST_GAME_UNIT_NOTICE} Karabast snapshots must remain game-level.")
        cursor = connection.execute(
            "UPDATE snapshots SET outcome_unit = ? WHERE snapshot_id = ?",
            (outcome_unit, snapshot_id),
        )
        if cursor.rowcount == 0:
            raise KeyError(f"Snapshot {snapshot_id} does not exist")
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()
    return get_snapshot(snapshot_id, database_path)


def rename_snapshot(snapshot_id, deck_id, database_path=None):
    """Rename one snapshot's deck identity without merging or losing snapshot rows."""
    deck_id = _validate_deck_id(deck_id)
    connection = _connect(database_path)
    try:
        connection.execute("BEGIN IMMEDIATE")
        snapshot = connection.execute(
            "SELECT deck_id, source_name, file_sha256 FROM snapshots WHERE snapshot_id = ?",
            (snapshot_id,),
        ).fetchone()
        if snapshot is None:
            raise KeyError(f"Snapshot {snapshot_id} does not exist")
        old_deck_id = snapshot["deck_id"]
        if old_deck_id == deck_id:
            connection.commit()
            return get_snapshot(snapshot_id, database_path)

        duplicate = connection.execute(
            """SELECT snapshot_id FROM snapshots
               WHERE source_name = ? AND deck_id = ? AND file_sha256 = ? AND snapshot_id != ?""",
            (snapshot["source_name"], deck_id, snapshot["file_sha256"], snapshot_id),
        ).fetchone()
        if duplicate is not None:
            raise ValueError(
                f"Deck '{deck_id}' already has an identical snapshot; rename would merge duplicates"
            )

        connection.execute(
            "INSERT OR IGNORE INTO decks (deck_id, created_at) VALUES (?, ?)",
            (deck_id, _utc_now()),
        )
        connection.execute(
            "UPDATE snapshots SET deck_id = ? WHERE snapshot_id = ?",
            (deck_id, snapshot_id),
        )
        connection.execute(
            """DELETE FROM decks WHERE deck_id = ?
               AND NOT EXISTS (SELECT 1 FROM snapshots WHERE deck_id = ?)""",
            (old_deck_id, old_deck_id),
        )
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()
    return get_snapshot(snapshot_id, database_path)


def load_snapshot_rows(snapshot_id, database_path=None):
    connection = _connect(database_path)
    try:
        rows = connection.execute(
            "SELECT * FROM snapshot_rows WHERE snapshot_id = ? ORDER BY row_number",
            (snapshot_id,),
        ).fetchall()
        if not rows and connection.execute(
            "SELECT 1 FROM snapshots WHERE snapshot_id = ?", (snapshot_id,)
        ).fetchone() is None:
            raise KeyError(f"Snapshot {snapshot_id} does not exist")
        result = []
        for row in rows:
            item = dict(row)
            item["leader_aspects"] = tuple(json.loads(item.pop("leader_aspects_json")))
            item["raw_fields"] = json.loads(item.pop("raw_fields_json"))
            result.append(item)
        return result
    finally:
        connection.close()


def set_identity_correction(field, raw_value, corrected_value, database_path=None):
    if field not in {"leader", "base"}:
        raise ValueError("Correction field must be 'leader' or 'base'")
    raw_value = str(raw_value or "").strip()
    corrected_value = str(corrected_value or "").strip()
    if not raw_value or not corrected_value:
        raise ValueError("Both original and corrected identity values are required")
    now = _utc_now()
    connection = _connect(database_path)
    try:
        connection.execute(
            """INSERT INTO normalization_corrections (
                   field, raw_value, corrected_value, created_at, updated_at
               ) VALUES (?, ?, ?, ?, ?)
               ON CONFLICT(field, raw_value) DO UPDATE SET
                   corrected_value = excluded.corrected_value,
                   updated_at = excluded.updated_at""",
            (field, raw_value, corrected_value, now, now),
        )
        connection.commit()
    finally:
        connection.close()


def get_identity_correction(field, raw_value, database_path=None):
    connection = _connect(database_path)
    try:
        row = connection.execute(
            """SELECT field, raw_value, corrected_value, created_at, updated_at
               FROM normalization_corrections WHERE field = ? AND raw_value = ?""",
            (field, str(raw_value),),
        ).fetchone()
        return dict(row) if row else None
    finally:
        connection.close()


def get_identity_corrections(database_path=None):
    connection = _connect(database_path)
    try:
        rows = connection.execute(
            "SELECT field, raw_value, corrected_value FROM normalization_corrections"
        ).fetchall()
        return {(row["field"], row["raw_value"]): row["corrected_value"] for row in rows}
    finally:
        connection.close()