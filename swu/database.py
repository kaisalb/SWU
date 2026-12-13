"""Offline SQLite card catalog and explicit SWU API refresh workflow."""

import argparse
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import shutil
import sqlite3
import sys
from urllib.request import urlopen


DEFAULT_EXPORT_URL = "https://api.swuapi.com/export/all"
DATABASE_FILENAME = "card_catalog.sqlite3"
SCHEMA_VERSION = 1
LICENSE_STATUS = "Unverified"
RIGHTS_NOTE = "Permission to store or redistribute this data has not been verified."
API_ATTRIBUTION_NOTE = "No attribution requirement was identified in the reviewed API documentation."
RIGHTS_HOLDER_NOTE = "Rights holders have not been established by this import."
SUPPORTED_SOURCE_NAMES = {"SWU API", "Local SWU API export"}


def default_database_path():
    """Return a writable per-user location without placing data beside the app."""
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        root = Path(local_app_data) / "SWU"
    elif os.environ.get("XDG_DATA_HOME"):
        root = Path(os.environ["XDG_DATA_HOME"]) / "swu"
    elif os.name == "nt":
        root = Path.home() / "AppData" / "Local" / "SWU"
    else:
        root = Path.home() / ".local" / "share" / "swu"
    return root / DATABASE_FILENAME


def _resource_path(relative_path):
    base_path = getattr(sys, "_MEIPASS", None)
    if base_path:
        return Path(base_path) / relative_path
    return Path(__file__).resolve().parents[1] / relative_path


def _create_schema(connection):
    connection.executescript(
        """
        CREATE TABLE IF NOT EXISTS cards (
            printing_id TEXT PRIMARY KEY,
            set_code TEXT,
            collector_number TEXT,
            name TEXT NOT NULL,
            subtitle TEXT,
            card_type TEXT,
            catalog_json TEXT NOT NULL,
            source_json TEXT NOT NULL
        );
        CREATE INDEX IF NOT EXISTS idx_cards_name ON cards(name COLLATE NOCASE);
        CREATE INDEX IF NOT EXISTS idx_cards_set_number ON cards(set_code, collector_number);
        CREATE TABLE IF NOT EXISTS sets (
            set_key TEXT PRIMARY KEY,
            set_json TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS metadata (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        """
    )
    connection.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")


def _open_database(path):
    connection = sqlite3.connect(str(path))
    connection.row_factory = sqlite3.Row
    try:
        _create_schema(connection)
    except Exception:
        connection.close()
        raise
    return connection


def _bundled_database_candidates():
    return [_resource_path(DATABASE_FILENAME)]


def _value(record, *keys):
    for key in keys:
        value = record.get(key)
        if value is not None and value != "":
            return value
    return None


def _card_row(printing_id, catalog_record, source_record):
    name = _value(catalog_record, "Name", "name")
    return (
        str(printing_id),
        _string_or_none(_value(catalog_record, "Set", "setCode", "set_code")),
        _string_or_none(_value(catalog_record, "Number", "cardNumber", "collector_number", "collectorNumber")),
        str(name or ""),
        _string_or_none(_value(catalog_record, "Subtitle", "subtitle")),
        _string_or_none(_value(catalog_record, "Type", "type")),
        json.dumps(catalog_record, ensure_ascii=False, separators=(",", ":")),
        json.dumps(source_record, ensure_ascii=False, separators=(",", ":")),
    )


def _string_or_none(value):
    return None if value is None else str(value)


def _prepare_api_card(record, index):
    printing_id = _value(
        record, "uuid", "externalId", "external_id", "externalUid", "external_uid", "printingId"
    )
    if isinstance(printing_id, bool) or not isinstance(printing_id, (str, int)):
        raise ValueError(f"Card at index {index} has no stable printing identifier")
    printing_id = str(printing_id).strip()
    if not printing_id:
        raise ValueError(f"Card at index {index} has no stable printing identifier")

    collector_number = _value(record, "collector_number", "collectorNumber", "cardNumber", "card_number")
    external_card_id = _value(record, "id")
    if collector_number is None and external_card_id:
        collector_number = str(external_card_id).rsplit("_", 1)[-1]

    set_code = _value(record, "setCode", "set_code", "set")
    if set_code is None and external_card_id and "_" in str(external_card_id):
        set_code = str(external_card_id).rsplit("_", 1)[0]

    card_type = _value(record, "type", "Type")
    if card_type is None:
        if record.get("isLeader") or record.get("is_leader"):
            card_type = "Leader"
        elif record.get("isBase") or record.get("is_base"):
            card_type = "Base"

    name = _value(record, "name", "Name")
    required_values = (name, set_code, collector_number, card_type)
    if any(isinstance(value, bool) or not isinstance(value, (str, int)) or not str(value).strip()
           for value in required_values):
        raise ValueError(
            f"Card at index {index} must include name, set, collector number, and type"
        )
    name, set_code, collector_number, card_type = (
        str(value).strip() for value in required_values
    )

    for field in ("aspects", "Aspects", "traits", "Traits"):
        value = record.get(field)
        if value is not None:
            if not isinstance(value, list) or any(not isinstance(item, str) for item in value):
                raise ValueError(f"Card at index {index} field {field} must be a list of strings")

    unique_value = _value(record, "isUnique", "is_unique", "Unique")
    if unique_value is not None and not isinstance(unique_value, bool):
        raise ValueError(f"Card at index {index} unique flag must be a boolean")

    arena_values = _value(record, "arenas", "Arenas")
    if arena_values is None:
        arena_value = _value(record, "arena")
        arena_values = [arena_value] if isinstance(arena_value, str) else arena_value or []
    if not isinstance(arena_values, list) or any(not isinstance(item, str) for item in arena_values):
        raise ValueError(f"Card at index {index} arena field must contain strings")

    catalog_record = dict(record)
    catalog_record.update({
        "Set": set_code,
        "Number": collector_number,
        "Name": name,
        "Subtitle": _value(record, "subtitle", "Subtitle"),
        "Type": card_type,
        "Aspects": _value(record, "aspects", "Aspects") or [],
        "Traits": _value(record, "traits", "Traits") or [],
        "Arenas": arena_values,
        "Cost": _value(record, "cost", "Cost"),
        "Power": _value(record, "power", "Power"),
        "HP": _value(record, "hp", "HP"),
        "FrontText": _value(record, "text", "frontText", "FrontText"),
        "BackText": _value(record, "backText", "back_text", "BackText"),
        "Rarity": _value(record, "rarity", "Rarity"),
        "Unique": bool(unique_value or False),
        "VariantType": _value(record, "variantType", "variant_type", "VariantType"),
    })
    return _card_row(printing_id, catalog_record, record)


def _prepare_api_sets(sets):
    rows = []
    for index, set_record in enumerate(sets):
        if not isinstance(set_record, dict):
            raise ValueError(f"Set at index {index} must be an object")
        key = _value(set_record, "setCode", "set_code", "code", "id")
        if key is None:
            key = f"set-index:{index}"
        rows.append((f"{key}:{index}", json.dumps(set_record, ensure_ascii=False, separators=(",", ":"))))
    return rows


def _validate_api_export(payload):
    if not isinstance(payload, dict):
        raise ValueError("API export must be a JSON object")
    cards = payload.get("cards")
    sets = payload.get("sets")
    meta = payload.get("meta")
    if not isinstance(cards, list) or not cards:
        raise ValueError("API export must contain a non-empty cards list")
    if not isinstance(sets, list) or not isinstance(meta, dict):
        raise ValueError("API export must contain sets and meta objects")

    card_rows = []
    identifiers = set()
    for index, record in enumerate(cards):
        if not isinstance(record, dict):
            raise ValueError(f"Card at index {index} must be an object")
        row = _prepare_api_card(record, index)
        printing_id = str(row[0])
        if printing_id in identifiers:
            raise ValueError(f"API export contains a duplicate unique printing identifier: {printing_id}")
        identifiers.add(printing_id)
        card_rows.append(row)

    set_rows = _prepare_api_sets(sets)
    for meta_key, actual_count in (("totalCards", len(cards)), ("totalSets", len(sets))):
        if meta_key in meta:
            try:
                declared_count = int(meta[meta_key])
            except (TypeError, ValueError):
                raise ValueError(f"API export meta.{meta_key} must be an integer") from None
            if declared_count != actual_count:
                raise ValueError(
                    f"API export meta.{meta_key} says {declared_count}, but contains {actual_count}"
                )
    return card_rows, set_rows


def _insert_catalog_rows(connection, card_rows, set_rows):
    connection.executemany(
        """INSERT INTO cards
           (printing_id, set_code, collector_number, name, subtitle, card_type,
            catalog_json, source_json)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
        card_rows,
    )
    connection.executemany(
        "INSERT INTO sets (set_key, set_json) VALUES (?, ?)",
        set_rows,
    )


def _replace_catalog(path, card_rows, set_rows, metadata):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = _open_database(path)
    try:
        connection.execute("BEGIN IMMEDIATE")
        connection.execute("DELETE FROM cards")
        connection.execute("DELETE FROM sets")
        connection.execute("DELETE FROM metadata")
        _insert_catalog_rows(connection, card_rows, set_rows)
        connection.executemany(
            "INSERT OR REPLACE INTO metadata (key, value) VALUES (?, ?)",
            [(key, str(value)) for key, value in metadata.items()],
        )
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def _metadata(source_name, source_url, imported_at, card_count, set_count, attribution):
    return {
        "source_name": source_name,
        "source_url": source_url,
        "imported_at": imported_at,
        "card_count": card_count,
        "set_count": set_count,
        "license_status": LICENSE_STATUS,
        "data_license": "Not identified",
        "attribution": attribution,
        "rights_holder": RIGHTS_HOLDER_NOTE,
        "rights_note": RIGHTS_NOTE,
    }


def _now_utc():
    return datetime.now(timezone.utc).isoformat()


def _database_has_catalog(path):
    try:
        connection = sqlite3.connect(str(path))
        try:
            connection.execute("SELECT printing_id, catalog_json FROM cards LIMIT 1").fetchone()
            return True
        finally:
            connection.close()
    except sqlite3.DatabaseError:
        return False


def _copy_bundled_database(source, destination):
    source = Path(source)
    destination = Path(destination)
    if not source.is_file() or source.resolve() == destination.resolve():
        return False
    created_destination = False
    try:
        with source.open("rb") as source_file:
            with destination.open("xb") as destination_file:
                created_destination = True
                shutil.copyfileobj(source_file, destination_file)
    except OSError:
        if created_destination:
            destination.unlink(missing_ok=True)
        return False
    if not _database_has_catalog(destination):
        destination.unlink(missing_ok=True)
        return False
    return True


def ensure_database(database_path=None, bundled_database=None):
    """Create or open the writable catalog, rejecting populated non-API catalogs."""
    path = Path(database_path) if database_path is not None else default_database_path()
    path.parent.mkdir(parents=True, exist_ok=True)

    if not path.exists():
        bundled_candidates = [Path(bundled_database)] if bundled_database is not None else _bundled_database_candidates()
        for candidate in bundled_candidates:
            if _copy_bundled_database(candidate, path):
                break

    connection = _open_database(path)
    try:
        card_count = connection.execute("SELECT COUNT(*) FROM cards").fetchone()[0]
        if card_count:
            metadata = dict(connection.execute("SELECT key, value FROM metadata"))
            source_name = metadata.get("source_name")
            if source_name not in SUPPORTED_SOURCE_NAMES:
                raise ValueError(
                    f"Populated catalog at {path} is not identified as SWU API data "
                    f"(source: {source_name or 'unknown'}). Import a full SWU API export "
                    "with --replace to replace it."
                )
            try:
                recorded_count = int(metadata["card_count"])
            except (KeyError, TypeError, ValueError):
                raise ValueError(
                    f"Populated catalog at {path} has incomplete SWU API import metadata; "
                    "import a full SWU API export with --replace to replace it."
                ) from None
            if recorded_count != card_count:
                raise ValueError(
                    f"Populated catalog at {path} does not match its SWU API import metadata; "
                    "import a full SWU API export with --replace to replace it."
                )
    finally:
        connection.close()
    return path


def load_database_cards(database_path=None):
    path = ensure_database(database_path)
    connection = sqlite3.connect(str(path))
    try:
        rows = connection.execute("SELECT catalog_json FROM cards ORDER BY rowid").fetchall()
        return [json.loads(row[0]) for row in rows]
    finally:
        connection.close()


def load_database_card_records(database_path=None):
    """Load normalized, original-source, and stored identity fields for exploration."""
    path = ensure_database(database_path)
    connection = sqlite3.connect(str(path))
    connection.row_factory = sqlite3.Row
    try:
        rows = connection.execute(
            """SELECT printing_id, set_code, collector_number, name, subtitle, card_type,
                      catalog_json, source_json
               FROM cards ORDER BY rowid"""
        ).fetchall()
        records = []
        for row in rows:
            record = {
                f"Database.{field}": row[field]
                for field in (
                    "printing_id", "set_code", "collector_number", "name", "subtitle", "card_type"
                )
            }
            record.update({f"Catalog.{key}": value for key, value in json.loads(row["catalog_json"]).items()})
            record.update({f"Source.{key}": value for key, value in json.loads(row["source_json"]).items()})
            records.append(record)
        return records
    finally:
        connection.close()


def get_database_metadata(database_path=None):
    path = ensure_database(database_path)
    connection = sqlite3.connect(str(path))
    try:
        return dict(connection.execute("SELECT key, value FROM metadata"))
    finally:
        connection.close()


def _import_export_payload(payload, database_path, source_name, source_url, imported_at, attribution,
                           extra_metadata=None):
    card_rows, set_rows = _validate_api_export(payload)
    path = Path(database_path) if database_path is not None else default_database_path()
    metadata = _metadata(
        source_name,
        source_url,
        imported_at or _now_utc(),
        len(card_rows),
        len(set_rows),
        attribution,
    )
    if extra_metadata:
        metadata.update(extra_metadata)
    _replace_catalog(path, card_rows, set_rows, metadata)
    return len(card_rows)


def import_export(payload, database_path=None, source_url=DEFAULT_EXPORT_URL, imported_at=None):
    """Validate and transactionally replace the catalog from an API export."""
    return _import_export_payload(
        payload,
        database_path,
        "SWU API",
        source_url,
        imported_at,
        API_ATTRIBUTION_NOTE,
    )


def _sha256_file(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as source_file:
        for chunk in iter(lambda: source_file.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _catalog_card_count(path):
    if not Path(path).exists():
        return 0
    connection = sqlite3.connect(str(path))
    try:
        return connection.execute("SELECT COUNT(*) FROM cards").fetchone()[0]
    finally:
        connection.close()


def import_export_file(file_path, database_path=None, replace=False, imported_at=None):
    """Import a local full-export JSON file without network access.

    A populated catalog is preserved unless ``replace`` is explicitly enabled.
    """
    export_path = Path(file_path)
    path = Path(database_path) if database_path is not None else default_database_path()
    with export_path.open("r", encoding="utf-8") as export_file:
        payload = json.load(export_file)
    _validate_api_export(payload)
    existing_count = _catalog_card_count(path)
    if existing_count and not replace:
        raise ValueError(
            f"Catalog at {path} already contains {existing_count} cards; "
            "use --replace to replace it explicitly"
        )
    source_metadata = payload.get("meta") if isinstance(payload, dict) else None
    extra_metadata = {"source_sha256": _sha256_file(export_path)}
    if isinstance(source_metadata, dict):
        extra_metadata["source_export_metadata"] = json.dumps(
            source_metadata, ensure_ascii=False, sort_keys=True, separators=(",", ":")
        )
    return _import_export_payload(
        payload,
        path,
        "Local SWU API export",
        str(export_path.resolve()),
        imported_at,
        "Attribution and redistribution requirements for this local export remain unverified.",
        extra_metadata,
    )


def refresh_from_api(database_path=None, url=DEFAULT_EXPORT_URL, timeout=30, opener=None):
    """Fetch and apply a full export; network access occurs only when called."""
    fetch = opener or urlopen
    with fetch(url, timeout=timeout) as response:
        payload = json.loads(response.read().decode("utf-8"))
    return import_export(payload, database_path, source_url=url)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Manage the local SWU SQLite card catalog.")
    parser.add_argument("--database", type=Path, help="Writable SQLite catalog path")
    commands = parser.add_subparsers(dest="command", required=True)
    import_parser = commands.add_parser(
        "import", help="Import a local full-export JSON file without networking"
    )
    import_parser.add_argument("--database", type=Path, default=argparse.SUPPRESS,
                               help="Writable SQLite catalog path")
    import_parser.add_argument("--file", type=Path, required=True, help="Local full-export JSON file")
    import_parser.add_argument(
        "--replace", action="store_true", help="Replace an existing catalog (otherwise import is refused)"
    )
    refresh_parser = commands.add_parser("refresh", help="Explicitly download and import the full SWU API export")
    refresh_parser.add_argument("--database", type=Path, default=argparse.SUPPRESS,
                                help="Writable SQLite catalog path")
    refresh_parser.add_argument("--url", default=DEFAULT_EXPORT_URL, help="Full export endpoint")
    args = parser.parse_args(argv)

    try:
        if args.command == "import":
            count = import_export_file(args.file, args.database, replace=args.replace)
            path = ensure_database(args.database)
            print(f"Imported {count} cards from {args.file} into {path}")
        else:
            count = refresh_from_api(args.database, url=args.url)
            path = ensure_database(args.database)
            print(f"Imported {count} cards into {path}")
    except (OSError, sqlite3.Error, ValueError, json.JSONDecodeError) as error:
        parser.exit(1, f"Catalog operation failed: {error}\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())