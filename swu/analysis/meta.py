"""Offline HRI weekly-dump import and conservative matchup comparison."""

import csv
from dataclasses import asdict, dataclass
import hashlib
from html.parser import HTMLParser
import json
import os
from pathlib import Path
import re
import shutil
import sqlite3
import tempfile
from urllib.error import URLError
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener

from .common import identity_key, normalize_base
from .statistics import summarize_snapshot, wilson_interval
from .storage import (
    HRI_SOURCE_NAME,
    KARABAST_GAME_UNIT_NOTICE,
    KARABAST_SOURCE_NAME,
    _connect,
    _sha256_file,
    _utc_now,
    get_snapshot,
)


HRI_DATA_URL = "https://hri.gg/data"
HRI_MANIFEST_SCHEMA_VERSION = 4
HRI_LICENSE = "CC BY 4.0"
HRI_ATTRIBUTION = "Holocron Rating Index (hri.gg)"
HRI_DOWNLOAD_FILES = (
    "archetype_matchup_pair_stats",
    "archetype_cards",
    "metas",
)
HRI_DOWNLOAD_TIMEOUT_SECONDS = 20
HRI_MAX_PAGE_BYTES = 2 * 1024 * 1024
HRI_MAX_MANIFEST_BYTES = 256 * 1024
HRI_MAX_DOWNLOAD_FILE_BYTES = {
    "archetype_matchup_pair_stats": 32 * 1024 * 1024,
    "archetype_cards": 2 * 1024 * 1024,
    "metas": 2 * 1024 * 1024,
}
HRI_MAX_DOWNLOAD_TOTAL_BYTES = 40 * 1024 * 1024
HRI_POPULATION = (
    "HRI-published competitive tournament match aggregates for the selected meta and format; "
    "the dump does not claim complete coverage of all events or all SWU play."
)
HRI_OUTCOME_DEFINITION = (
    "HRI total_wins, total_losses, and total_draws are match-level results; HRI's published "
    "decided-match win rate excludes draws and mirror matches. game_wins and game_losses are separate game totals. "
    "The matchup matrix is oriented as row deck versus column deck."
)

MATCHUP_REQUIRED_COLUMNS = {
    "id", "meta_id", "format", "leader_a_id", "base_a_id", "base_a_category",
    "leader_b_id", "base_b_id", "base_b_category", "total_wins", "total_losses",
    "total_draws", "game_wins", "game_losses", "clean_wins", "close_wins",
    "close_losses", "clean_losses", "distinct_players_a", "populated_bands",
    "bands_with_min_five", "band_span", "band_span_with_min_five", "slope_delta_pct",
    "confidence_tier", "last_aggregated_at",
}
CARD_REQUIRED_COLUMNS = {
    "id", "card_uid", "name", "normalized_name", "card_type", "base_category", "expansion_id",
}
META_REQUIRED_COLUMNS = {
    "id", "slug", "name", "display_name", "format", "started_at", "ended_at",
}
COUNT_COLUMNS = ("total_wins", "total_losses", "total_draws", "game_wins", "game_losses")


class HRIImportValidationError(ValueError):
    """An HRI dump does not match the reviewed weekly-export schema."""


class _HriManifestLinkParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.generations = set()

    def handle_starttag(self, tag, attrs):
        if tag.casefold() != "a":
            return
        for key, value in attrs:
            if key.casefold() != "href" or not value:
                continue
            parsed = urlsplit(value)
            if parsed.scheme or parsed.netloc:
                if parsed.scheme != "https" or parsed.hostname != "hri.gg":
                    continue
            match = re.fullmatch(r"/data/(\d{4}-\d{2}-\d{2})/manifest\.json", parsed.path)
            if match:
                self.generations.add(match.group(1))


class _SameHostHriRedirectHandler(HTTPRedirectHandler):
    def redirect_request(self, request, file_pointer, code, message, headers, new_url):
        parsed = urlsplit(new_url)
        if parsed.scheme != "https" or parsed.hostname != "hri.gg":
            raise HRIImportValidationError("HRI download redirected outside https://hri.gg")
        return super().redirect_request(request, file_pointer, code, message, headers, new_url)


@dataclass(frozen=True)
class HRIImportResult:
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
    warnings: tuple

    def as_dict(self):
        return asdict(self)


@dataclass(frozen=True)
class MatchupComparison:
    outcome_unit: str
    opponent_leader: str
    opponent_base: str
    personal_wins: int
    personal_losses: int
    personal_decided: int
    personal_win_rate: float
    personal_wilson_95: tuple
    hri_wins: int
    hri_losses: int
    hri_draws: int
    hri_decided: int
    hri_total: int
    hri_win_rate: float
    hri_wilson_95: tuple
    hri_confidence_tier: str


@dataclass(frozen=True)
class OverallComparison:
    outcome_unit: str
    personal_wins: int
    personal_losses: int
    personal_decided: int
    personal_win_rate: float
    personal_wilson_95: tuple
    hri_wins: int
    hri_losses: int
    hri_draws: int
    hri_decided: int
    hri_total: int
    hri_win_rate: float
    hri_wilson_95: tuple
    matchup_rows: int


@dataclass(frozen=True)
class MetaComparisonResult:
    available: bool
    snapshot_id: int
    benchmark_id: int
    outcome_unit: str
    overall: object
    personal_leader: str
    personal_base: str
    source_url: str
    meta_id: str
    format: str
    period_start: str
    period_end: str
    generation: str
    attribution: str
    license: str
    population: str
    personal_population: str
    outcome_definition: str
    comparisons: tuple
    unavailable_reasons: tuple
    warnings: tuple

    def as_dict(self):
        return asdict(self)


def _read_csv(path, required_columns, label):
    source_path = Path(path)
    try:
        with source_path.open("r", encoding="utf-8-sig", newline="") as source:
            reader = csv.reader(source, strict=True)
            try:
                headers = next(reader)
            except StopIteration:
                raise HRIImportValidationError(f"{label} CSV is empty: {source_path}") from None
            headers = [header.strip().lstrip("\ufeff") for header in headers]
            if len(headers) != len(set(headers)):
                raise HRIImportValidationError(f"{label} CSV contains duplicate headers")
            missing = sorted(required_columns - set(headers))
            if missing:
                raise HRIImportValidationError(
                    f"{label} CSV is missing required columns: {', '.join(missing)}"
                )
            rows = []
            for row_number, values in enumerate(reader, start=2):
                if not values or all(not value.strip() for value in values):
                    continue
                if len(values) != len(headers):
                    raise HRIImportValidationError(
                        f"{label} CSV row {row_number} has {len(values)} fields for {len(headers)} columns"
                    )
                rows.append((row_number, dict(zip(headers, values))) )
    except UnicodeDecodeError as error:
        raise HRIImportValidationError(
            f"Unable to decode {label} CSV {source_path} as UTF-8; verify its encoding"
        ) from error
    except csv.Error as error:
        raise HRIImportValidationError(f"Malformed {label} CSV {source_path}: {error}") from error
    except OSError as error:
        raise HRIImportValidationError(f"Unable to open {label} CSV {source_path}: {error}") from error
    return source_path, tuple(headers), rows


def _parse_nonnegative_int(value, row_number, field):
    text = str(value).strip()
    if not re.fullmatch(r"[0-9]+", text):
        raise HRIImportValidationError(
            f"matchup CSV row {row_number} field {field} must be a non-negative integer; got {value!r}"
        )
    result = int(text)
    if result > 9223372036854775807:
        raise HRIImportValidationError(
            f"matchup CSV row {row_number} field {field} exceeds SQLite's supported integer range"
        )
    return result


def _read_manifest(path, input_files):
    if path is None:
        return None, None, None, (
            "No HRI manifest was supplied; generation and file-count metadata could not be verified",
        )
    manifest_path = Path(path)
    try:
        manifest_hash = _sha256_file(manifest_path)
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as error:
        raise HRIImportValidationError(f"Unable to read HRI manifest {manifest_path}: {error}") from error
    if not isinstance(manifest, dict):
        raise HRIImportValidationError("The HRI manifest must contain a JSON object")
    if manifest.get("schema_version") != HRI_MANIFEST_SCHEMA_VERSION:
        raise HRIImportValidationError(
            f"Unsupported HRI manifest schema_version {manifest.get('schema_version')!r}; "
            f"this adapter verifies version {HRI_MANIFEST_SCHEMA_VERSION}"
        )
    if manifest.get("license") != HRI_LICENSE:
        raise HRIImportValidationError("The manifest does not declare the reviewed HRI CC BY 4.0 dump license")
    if manifest.get("attribution") != HRI_ATTRIBUTION:
        raise HRIImportValidationError("The manifest attribution differs from the reviewed HRI attribution")
    if not isinstance(manifest.get("generation"), str) or not manifest["generation"].strip():
        raise HRIImportValidationError("The HRI manifest has no generation identifier")
    files = manifest.get("files")
    if not isinstance(files, list) or any(not isinstance(item, dict) for item in files):
        raise HRIImportValidationError("The HRI manifest files field must be a list of file records")
    manifest_files = {item.get("name"): item for item in files}
    if len(manifest_files) != len(files):
        raise HRIImportValidationError("The HRI manifest has duplicate file entries")
    for kind, (source_path, row_count) in input_files.items():
        entry = manifest_files.get(kind)
        if entry is None:
            raise HRIImportValidationError(f"The HRI manifest has no {kind!r} file entry")
        expected_rows = entry.get("rows")
        expected_bytes = entry.get("bytes")
        if type(expected_rows) is not int or type(expected_bytes) is not int:
            raise HRIImportValidationError(f"The HRI manifest has invalid counts for {kind}")
        if expected_rows != row_count:
            raise HRIImportValidationError(
                f"The HRI manifest row count for {kind} does not match the selected file"
            )
        if expected_bytes != source_path.stat().st_size:
            raise HRIImportValidationError(
                f"The HRI manifest byte count for {kind} does not match the selected file"
            )
    if _sha256_file(manifest_path) != manifest_hash:
        raise HRIImportValidationError("The HRI manifest changed while being imported; retry with a stable file")
    return manifest, str(manifest_path), manifest_hash, ()


def _open_hri_url(url, timeout=HRI_DOWNLOAD_TIMEOUT_SECONDS):
    parsed = urlsplit(url)
    if parsed.scheme != "https" or parsed.hostname != "hri.gg" or parsed.port:
        raise HRIImportValidationError("HRI downloads must use the official https://hri.gg host")
    request = Request(url, headers={"User-Agent": "SWU-Deck-Analysis/1.0"})
    return build_opener(_SameHostHriRedirectHandler()).open(request, timeout=timeout)


def _download_hri_bytes(url, max_bytes):
    try:
        with _open_hri_url(url) as response:
            final_url = urlsplit(response.geturl())
            if final_url.scheme != "https" or final_url.hostname != "hri.gg" or final_url.port:
                raise HRIImportValidationError("HRI download resolved outside the official host")
            content = response.read(max_bytes + 1)
    except HRIImportValidationError:
        raise
    except (OSError, URLError, TimeoutError) as error:
        raise HRIImportValidationError(f"Unable to download HRI data from {url}: {error}") from error
    if len(content) > max_bytes:
        raise HRIImportValidationError(f"HRI response exceeded the {max_bytes:,}-byte safety limit")
    return content


def _latest_hri_generation(page_content):
    try:
        page = page_content.decode("utf-8-sig")
    except UnicodeDecodeError as error:
        raise HRIImportValidationError("HRI data index is not valid UTF-8") from error
    parser = _HriManifestLinkParser()
    try:
        parser.feed(page)
        parser.close()
    except Exception as error:
        raise HRIImportValidationError(f"Unable to read HRI data index: {error}") from error
    if not parser.generations:
        raise HRIImportValidationError("HRI data index did not list a dated manifest download")
    return max(parser.generations)


def _validate_download_manifest(manifest, generation):
    if not isinstance(manifest, dict):
        raise HRIImportValidationError("The downloaded HRI manifest must contain a JSON object")
    if type(manifest.get("schema_version")) is not int or manifest["schema_version"] != HRI_MANIFEST_SCHEMA_VERSION:
        raise HRIImportValidationError(
            f"Unsupported HRI manifest schema_version {manifest.get('schema_version')!r}; "
            f"this adapter verifies version {HRI_MANIFEST_SCHEMA_VERSION}"
        )
    if manifest.get("generation") != generation:
        raise HRIImportValidationError("HRI manifest generation does not match its dated download path")
    if manifest.get("license") != HRI_LICENSE or manifest.get("attribution") != HRI_ATTRIBUTION:
        raise HRIImportValidationError("The HRI manifest license or attribution differs from the reviewed dump")
    files = manifest.get("files")
    if not isinstance(files, list) or any(not isinstance(item, dict) for item in files):
        raise HRIImportValidationError("The HRI manifest files field must be a list of file records")
    entries = {}
    for item in files:
        name = item.get("name")
        if not isinstance(name, str) or name in entries:
            raise HRIImportValidationError("The HRI manifest has a missing or duplicate file name")
        entries[name] = item
    total_bytes = HRI_MAX_MANIFEST_BYTES
    for name in HRI_DOWNLOAD_FILES:
        item = entries.get(name)
        if item is None:
            raise HRIImportValidationError(f"The HRI manifest has no {name!r} file entry")
        rows = item.get("rows")
        byte_count = item.get("bytes")
        if type(rows) is not int or rows <= 0 or type(byte_count) is not int or byte_count <= 0:
            raise HRIImportValidationError(f"The HRI manifest has invalid row or byte counts for {name}")
        if byte_count > HRI_MAX_DOWNLOAD_FILE_BYTES[name]:
            raise HRIImportValidationError(f"The HRI {name} file exceeds its download safety limit")
        total_bytes += byte_count
    if total_bytes > HRI_MAX_DOWNLOAD_TOTAL_BYTES:
        raise HRIImportValidationError("The HRI dump exceeds the total download safety limit")
    return entries


def download_latest_hri_benchmark(database_path=None, download_directory=None):
    """Download the latest HRI weekly files explicitly requested by the caller and import them offline."""
    page_content = _download_hri_bytes(HRI_DATA_URL, HRI_MAX_PAGE_BYTES)
    generation = _latest_hri_generation(page_content)
    base_url = f"{HRI_DATA_URL}/{generation}"
    manifest_url = f"{base_url}/manifest.json"
    manifest_content = _download_hri_bytes(manifest_url, HRI_MAX_MANIFEST_BYTES)
    try:
        manifest = json.loads(manifest_content.decode("utf-8-sig"))
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise HRIImportValidationError(f"Unable to decode HRI manifest {manifest_url}: {error}") from error
    entries = _validate_download_manifest(manifest, generation)

    downloaded = {"manifest.json": manifest_content}
    total_bytes = len(manifest_content)
    for name in HRI_DOWNLOAD_FILES:
        content = _download_hri_bytes(
            f"{base_url}/{name}.csv", HRI_MAX_DOWNLOAD_FILE_BYTES[name]
        )
        expected_bytes = entries[name]["bytes"]
        if len(content) != expected_bytes:
            raise HRIImportValidationError(
                f"Downloaded HRI {name}.csv has {len(content)} bytes; the manifest declares {expected_bytes}"
            )
        total_bytes += len(content)
        if total_bytes > HRI_MAX_DOWNLOAD_TOTAL_BYTES:
            raise HRIImportValidationError("The HRI dump exceeds the total download safety limit")
        downloaded[f"{name}.csv"] = content

    named_hashes = {
        name: hashlib.sha256(content).hexdigest()
        for name, content in downloaded.items()
    }
    dataset_hash = _combined_sha256(named_hashes)
    if download_directory is not None:
        root = Path(download_directory)
    elif database_path is not None:
        root = Path(database_path).expanduser().resolve().parent / "hri_downloads"
    else:
        from .storage import default_analysis_database_path

        root = default_analysis_database_path().parent / "hri_downloads"
    root.mkdir(parents=True, exist_ok=True)
    destination = root / f"{generation}-{dataset_hash[:12]}"
    if not destination.is_dir():
        staging = Path(tempfile.mkdtemp(prefix=".hri-download-", dir=root))
        try:
            for filename, content in downloaded.items():
                (staging / filename).write_bytes(content)
            os.replace(staging, destination)
        finally:
            if staging.exists():
                shutil.rmtree(staging)

    return import_hri_csv(
        destination / "archetype_matchup_pair_stats.csv",
        cards_path=destination / "archetype_cards.csv",
        metas_path=destination / "metas.csv",
        manifest_path=destination / "manifest.json",
        database_path=database_path,
    )


def _validated_reference_rows(path, required_columns, kind):
    if path is None:
        return None, (), None
    source_path = Path(path)
    try:
        source_hash = _sha256_file(source_path)
    except OSError as error:
        raise HRIImportValidationError(f"Unable to read {kind} CSV {source_path}: {error}") from error
    source_path, _, rows = _read_csv(path, required_columns, kind)
    seen = set()
    for row_number, row in rows:
        identifier = row["id"].strip()
        if not identifier:
            raise HRIImportValidationError(f"{kind} CSV row {row_number} has an empty id")
        if identifier in seen:
            raise HRIImportValidationError(f"{kind} CSV has duplicate id {identifier!r}")
        seen.add(identifier)
        if kind == "HRI archetype_cards" and (not row["name"].strip() or not row["card_type"].strip()):
            raise HRIImportValidationError(f"{kind} CSV row {row_number} needs name and card_type")
        if kind == "HRI metas" and (not row["name"].strip() or not row["format"].strip()):
            raise HRIImportValidationError(f"{kind} CSV row {row_number} needs name and format")
    if _sha256_file(source_path) != source_hash:
        raise HRIImportValidationError(f"{kind} CSV changed while being imported; retry with a stable file")
    return source_path, tuple(rows), source_hash


def _combined_sha256(named_hashes):
    digest = hashlib.sha256()
    for name, file_hash in sorted(named_hashes.items()):
        digest.update(name.encode("utf-8"))
        digest.update(b"\0")
        digest.update(file_hash.encode("ascii"))
        digest.update(b"\n")
    return digest.hexdigest()


def _result_from_dataset(row, duplicate=False, warnings=None):
    stored_warnings = json.loads(row["warnings_json"])
    if warnings is not None:
        stored_warnings = list(warnings)
    return HRIImportResult(
        benchmark_id=row["benchmark_id"],
        source_name=row["source_name"],
        source_filename=row["source_filename"],
        sha256=row["file_sha256"],
        generation=row["generation"],
        schema_version=row["schema_version"],
        period_start=row["period_start"],
        period_end=row["period_end"],
        format=row["format"],
        row_count=row["row_count"],
        duplicate=duplicate,
        license=row["license"],
        attribution=row["attribution"],
        warnings=tuple(stored_warnings),
    )


def import_hri_csv(
    path,
    cards_path=None,
    metas_path=None,
    manifest_path=None,
    database_path=None,
    population=HRI_POPULATION,
):
    """Import the reviewed HRI matchup-pair weekly CSV and optional lookup files offline."""
    population = str(population or HRI_POPULATION).strip()
    if not population:
        raise HRIImportValidationError("HRI population description must not be empty")
    source_path = Path(path)
    try:
        main_hash = _sha256_file(source_path)
    except OSError as error:
        raise HRIImportValidationError(f"Unable to read HRI matchup CSV {source_path}: {error}") from error
    source_path, _, matchup_rows = _read_csv(path, MATCHUP_REQUIRED_COLUMNS, "HRI matchup")
    if _sha256_file(source_path) != main_hash:
        raise HRIImportValidationError("HRI matchup CSV changed while being imported; retry with a stable file")
    if source_path.stem != "archetype_matchup_pair_stats":
        raise HRIImportValidationError(
            "Select the HRI archetype_matchup_pair_stats.csv weekly dump; other HRI tables are not supported here"
        )
    if not matchup_rows:
        raise HRIImportValidationError("The HRI matchup CSV contains no data rows")
    matchup_ids = set()
    for row_number, row in matchup_rows:
        row_id = row["id"].strip()
        if not row_id:
            raise HRIImportValidationError(f"HRI matchup CSV row {row_number} has an empty id")
        if row_id in matchup_ids:
            raise HRIImportValidationError(f"HRI matchup CSV has duplicate id {row_id!r}")
        matchup_ids.add(row_id)
        if not row["meta_id"].strip() or not row["format"].strip():
            raise HRIImportValidationError(f"HRI matchup CSV row {row_number} needs meta_id and format")
        for field in COUNT_COLUMNS:
            _parse_nonnegative_int(row[field], row_number, field)

    cards_source, card_rows, cards_hash = _validated_reference_rows(
        cards_path, CARD_REQUIRED_COLUMNS, "HRI archetype_cards"
    )
    metas_source, meta_rows, metas_hash = _validated_reference_rows(
        metas_path, META_REQUIRED_COLUMNS, "HRI metas"
    )
    metas_by_id = {row["id"].strip(): row for _, row in meta_rows}
    if meta_rows:
        for row_number, row in matchup_rows:
            meta = metas_by_id.get(row["meta_id"].strip())
            if meta is None:
                raise HRIImportValidationError(
                    f"HRI matchup row {row_number} references meta_id {row['meta_id']!r} absent from metas.csv"
                )
            if identity_key(meta["format"]) != identity_key(row["format"]):
                raise HRIImportValidationError(
                    f"HRI matchup row {row_number} format disagrees with metas.csv for meta_id {row['meta_id']}"
                )

    input_files = {"archetype_matchup_pair_stats": (source_path, len(matchup_rows))}
    if cards_source:
        input_files["archetype_cards"] = (cards_source, len(card_rows))
    if metas_source:
        input_files["metas"] = (metas_source, len(meta_rows))
    manifest, manifest_source, manifest_hash, manifest_warnings = _read_manifest(
        manifest_path, input_files
    )
    generation = manifest.get("generation") if manifest else None
    formats = sorted({row["format"].strip() for _, row in matchup_rows}, key=str.casefold)
    format_name = formats[0] if len(formats) == 1 else "multiple"
    relevant_metas = [row for _, row in meta_rows]
    starts = [row["started_at"].strip() for row in relevant_metas if row["started_at"].strip()]
    ends = [row["ended_at"].strip() for row in relevant_metas if row["ended_at"].strip()]
    period_start = min(starts) if starts else None
    period_end = max(ends) if ends else None
    warnings = list(manifest_warnings)
    if not cards_source:
        warnings.append("archetype_cards.csv was not supplied; exact HRI card-ID matching will be unavailable")
    if not metas_source:
        warnings.append("metas.csv was not supplied; format and period metadata will be incomplete")
    if not manifest:
        warnings.append("Dataset generation is unknown; import date is not a substitute for the HRI data period")

    named_hashes = {"matchups": main_hash}
    if cards_source:
        named_hashes["cards"] = cards_hash
    if metas_source:
        named_hashes["metas"] = metas_hash
    if manifest_source:
        named_hashes["manifest"] = manifest_hash
    dataset_hash = _combined_sha256(named_hashes)
    main_hash = named_hashes["matchups"]
    source_url = (
        f"{HRI_DATA_URL}/{generation}/archetype_matchup_pair_stats.csv"
        if generation else HRI_DATA_URL
    )
    imported_at = _utc_now()
    db_path = Path(database_path) if database_path is not None else None
    from .storage import ensure_analysis_database

    db_path = ensure_analysis_database(db_path)
    connection = sqlite3.connect(str(db_path))
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    try:
        connection.execute("BEGIN IMMEDIATE")
        existing = connection.execute(
            "SELECT * FROM benchmark_datasets WHERE source_name = ? AND file_sha256 = ?",
            (HRI_SOURCE_NAME, dataset_hash),
        ).fetchone()
        if existing:
            duplicate_warnings = json.loads(existing["warnings_json"])
            duplicate_warnings.append(
                f"Exact duplicate HRI dump content was already imported as benchmark {existing['benchmark_id']}"
            )
            connection.commit()
            return _result_from_dataset(existing, duplicate=True, warnings=duplicate_warnings)

        cursor = connection.execute(
            """INSERT INTO benchmark_datasets (
                   source_name, source_url, source_path, source_filename, main_file_sha256,
                   file_sha256, cards_filename, cards_sha256, metas_filename, metas_sha256,
                   imported_at, generation, schema_version, period_start, period_end, format,
                   population, outcome_definition, license, attribution, row_count,
                   manifest_json, warnings_json
               ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                HRI_SOURCE_NAME,
                source_url,
                str(source_path.resolve()),
                source_path.name,
                main_hash,
                dataset_hash,
                cards_source.name if cards_source else None,
                named_hashes.get("cards"),
                metas_source.name if metas_source else None,
                named_hashes.get("metas"),
                imported_at,
                generation,
                manifest.get("schema_version") if manifest else None,
                period_start,
                period_end,
                format_name,
                population,
                HRI_OUTCOME_DEFINITION,
                HRI_LICENSE,
                HRI_ATTRIBUTION,
                len(matchup_rows),
                json.dumps(manifest, ensure_ascii=False, sort_keys=True) if manifest else None,
                json.dumps(warnings, ensure_ascii=False),
            ),
        )
        benchmark_id = cursor.lastrowid

        for row_number, row in card_rows:
            connection.execute(
                """INSERT INTO benchmark_cards (
                       benchmark_id, hri_card_id, card_uid, name, normalized_name, card_type,
                       base_category, expansion_id, raw_fields_json
                   ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    benchmark_id, row["id"], row["card_uid"], row["name"], row["normalized_name"],
                    row["card_type"], row["base_category"], row["expansion_id"],
                    json.dumps(row, ensure_ascii=False, sort_keys=True),
                ),
            )
        for row_number, row in meta_rows:
            connection.execute(
                """INSERT INTO benchmark_metas (
                       benchmark_id, meta_id, slug, name, display_name, format, started_at,
                       ended_at, raw_fields_json
                   ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    benchmark_id, row["id"], row["slug"], row["name"], row["display_name"],
                    row["format"], row["started_at"], row["ended_at"],
                    json.dumps(row, ensure_ascii=False, sort_keys=True),
                ),
            )
        for row_number, row in matchup_rows:
            connection.execute(
                """INSERT INTO benchmark_matchups (
                       benchmark_id, row_number, meta_id, format, leader_a_id, base_a_id,
                       base_a_category, leader_b_id, base_b_id, base_b_category, total_wins,
                       total_losses, total_draws, game_wins, game_losses, confidence_tier,
                       last_aggregated_at, raw_fields_json
                   ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    benchmark_id,
                    row_number,
                    row["meta_id"],
                    row["format"],
                    row["leader_a_id"] or None,
                    row["base_a_id"] or None,
                    row["base_a_category"] or None,
                    row["leader_b_id"] or None,
                    row["base_b_id"] or None,
                    row["base_b_category"] or None,
                    *(_parse_nonnegative_int(row[field], row_number, field) for field in COUNT_COLUMNS),
                    row["confidence_tier"] or None,
                    row["last_aggregated_at"] or None,
                    json.dumps(row, ensure_ascii=False, sort_keys=True),
                ),
            )
        connection.commit()
        stored = connection.execute(
            "SELECT * FROM benchmark_datasets WHERE benchmark_id = ?", (benchmark_id,)
        ).fetchone()
        return _result_from_dataset(stored)
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def list_hri_benchmarks(database_path=None):
    connection = _connect(database_path)
    try:
        rows = connection.execute(
            """SELECT benchmark_id, source_name, source_url, source_filename, file_sha256,
                      imported_at, generation, schema_version, period_start, period_end,
                      format, population, outcome_definition, license, attribution, row_count,
                      warnings_json
               FROM benchmark_datasets ORDER BY benchmark_id"""
        ).fetchall()
        results = []
        for row in rows:
            result = dict(row)
            result["warnings"] = tuple(json.loads(result.pop("warnings_json")))
            results.append(result)
        return results
    finally:
        connection.close()


def list_hri_metas(benchmark_id, database_path=None):
    """List the HRI meta/period identities available in one imported benchmark."""
    connection = _connect(database_path)
    try:
        if connection.execute(
            "SELECT 1 FROM benchmark_datasets WHERE benchmark_id = ?", (benchmark_id,)
        ).fetchone() is None:
            raise KeyError(f"HRI benchmark {benchmark_id} does not exist")
        rows = connection.execute(
            """SELECT meta_id, slug, name, display_name, format, started_at, ended_at
               FROM benchmark_metas WHERE benchmark_id = ? ORDER BY started_at, meta_id""",
            (benchmark_id,),
        ).fetchall()
        return [dict(row) for row in rows]
    finally:
        connection.close()


def _hri_card_display(row):
    card_type = (row["card_type"] or "").casefold()
    name = str(row["name"] or "").strip()
    normalized = str(row["normalized_name"] or "").strip()
    if card_type == "leader" and "," in normalized:
        normalized_name, subtitle = normalized.split(",", 1)
        if identity_key(normalized_name) == identity_key(name) and subtitle.strip():
            return f"{name} | {subtitle.strip().title()}"
    return name


def list_hri_card_options(benchmark_id, card_type, database_path=None):
    """Return searchable, exact HRI card identities as display-name/ID pairs."""
    card_type = str(card_type or "").strip().casefold()
    if card_type not in {"leader", "base"}:
        raise ValueError("HRI card choices are available for leader or base identities")
    connection = _connect(database_path)
    try:
        if connection.execute(
            "SELECT 1 FROM benchmark_datasets WHERE benchmark_id = ?", (benchmark_id,)
        ).fetchone() is None:
            raise KeyError(f"HRI benchmark {benchmark_id} does not exist")
        rows = connection.execute(
            """SELECT hri_card_id, name, normalized_name, card_type
               FROM benchmark_cards WHERE benchmark_id = ? AND lower(card_type) = ?
               ORDER BY name, normalized_name, hri_card_id""",
            (benchmark_id, card_type),
        ).fetchall()
    finally:
        connection.close()

    options = []
    for row in rows:
        label = _hri_card_display(row)
        if label:
            options.append((label, str(row["hri_card_id"])))
    counts = {}
    for label, _card_id in options:
        counts[label] = counts.get(label, 0) + 1
    return tuple(
        (f"{label} [HRI {card_id}]" if counts[label] > 1 else label, card_id)
        for label, card_id in options
    )


def _hri_card_keys(row):
    card_type = (row["card_type"] or "").casefold()
    name = row["name"].strip()
    normalized = (row["normalized_name"] or "").strip()
    if card_type == "leader":
        if "," in normalized:
            normalized_name, subtitle = normalized.split(",", 1)
            if identity_key(normalized_name) == identity_key(name):
                return {identity_key(f"{name} | {subtitle.strip()}")}
        return {identity_key(name)}
    if card_type == "base":
        return {identity_key(name), identity_key(normalized)} - {""}
    return set()


def _ids_for_identity(cards_by_key, value):
    return cards_by_key.get(identity_key(value), set())


def _make_comparison_result(
    snapshot, dataset, meta_id, format_name, meta, outcome_unit, overall,
    personal_leader, personal_base, comparisons, reasons, warnings,
):
    return MetaComparisonResult(
        available=bool(overall or comparisons),
        snapshot_id=snapshot["snapshot_id"],
        benchmark_id=dataset["benchmark_id"],
        outcome_unit=outcome_unit,
        overall=overall,
        personal_leader=personal_leader,
        personal_base=personal_base,
        source_url=dataset["source_url"],
        meta_id=str(meta_id),
        format=format_name or (meta["format"] if meta else None),
        period_start=meta["started_at"] if meta else None,
        period_end=meta["ended_at"] if meta else None,
        generation=dataset["generation"],
        attribution=dataset["attribution"],
        license=dataset["license"],
        population=dataset["population"],
        personal_population=(
            f"User-selected {snapshot['source_name']} snapshot {snapshot['source_filename']}; "
            f"results are treated as {outcome_unit or 'unknown'}-level by this application, "
            "and the CSV does not establish event environment or coverage"
        ),
        outcome_definition=dataset["outcome_definition"],
        comparisons=tuple(comparisons),
        unavailable_reasons=tuple(reasons),
        warnings=tuple(warnings),
    )


def compare_snapshot_to_hri(
    snapshot_id,
    benchmark_id,
    meta_id,
    personal_leader=None,
    personal_base=None,
    personal_format=None,
    database_path=None,
    personal_leader_id=None,
    personal_base_id=None,
):
    """Compare snapshot totals and exact opponent matchups with one HRI period."""
    snapshot = get_snapshot(snapshot_id, database_path)
    connection = _connect(database_path)
    try:
        dataset = connection.execute(
            "SELECT * FROM benchmark_datasets WHERE benchmark_id = ?", (benchmark_id,)
        ).fetchone()
        if dataset is None:
            raise KeyError(f"HRI benchmark {benchmark_id} does not exist")
        dataset = dict(dataset)
        meta = connection.execute(
            "SELECT * FROM benchmark_metas WHERE benchmark_id = ? AND meta_id = ?",
            (benchmark_id, str(meta_id)),
        ).fetchone()
        meta = dict(meta) if meta else None
        cards = connection.execute(
            "SELECT * FROM benchmark_cards WHERE benchmark_id = ?", (benchmark_id,)
        ).fetchall()
        matchup_rows = connection.execute(
            """SELECT * FROM benchmark_matchups
               WHERE benchmark_id = ? AND meta_id = ? ORDER BY row_number""",
            (benchmark_id, str(meta_id)),
        ).fetchall()
    finally:
        connection.close()

    reasons = []
    warnings = [
        f"HRI tournament aggregates and a personal {snapshot['source_name']} snapshot are different populations; "
        "these figures are shown side by side and are never pooled.",
        "95% Wilson intervals are descriptive and assume independent decided results; "
        "repeated opponents, players, and event clustering can violate that assumption.",
        "The overall HRI reference is a derived weighted aggregate of exact, named-base, non-mirror "
        "side-A matchup rows; it is not a separately published overall HRI archetype rate.",
    ]
    if snapshot["source_name"] == KARABAST_SOURCE_NAME:
        outcome_unit = "game"
        warnings.append(
            f"Karabast counts are treated as individual game outcomes by application assumption. "
            f"{KARABAST_GAME_UNIT_NOTICE}"
        )
    elif snapshot["outcome_unit"] in {"game", "match"}:
        outcome_unit = snapshot["outcome_unit"]
    else:
        outcome_unit = snapshot["outcome_unit"]
        reasons.append(
            f"Personal outcome unit is {snapshot['outcome_unit']!r}; HRI comparison requires established game- or match-level results."
        )
    if not personal_leader and personal_leader_id is None:
        reasons.append("Select or load the personal deck's exact HRI leader identity.")
    if not personal_base and personal_base_id is None:
        reasons.append("Select or load the personal deck's exact HRI base identity.")
    if meta is None:
        reasons.append(f"HRI meta_id {meta_id!r} is not present in the imported metas.csv reference.")
    if not matchup_rows:
        reasons.append(f"The imported HRI dump has no matchup rows for meta_id {meta_id!r}.")
    if reasons:
        return _make_comparison_result(
            snapshot, dataset, meta_id, personal_format, meta, outcome_unit, None,
            personal_leader, personal_base, (), reasons, warnings,
        )
    if personal_format and identity_key(personal_format) != identity_key(meta["format"]):
        reasons.append(
            f"Personal format {personal_format!r} does not match HRI format {meta['format']!r}."
        )
    if reasons:
        return _make_comparison_result(
            snapshot, dataset, meta_id, personal_format, meta, outcome_unit, None,
            personal_leader, personal_base, (), reasons, warnings,
        )
    if not personal_format:
        warnings.append(
            "The personal snapshot does not record a format; the selected HRI period's format is used as the comparison reference."
        )

    cards_by_key = {}
    cards_by_id = {}
    for card in cards:
        cards_by_id.setdefault(str(card["hri_card_id"]), []).append(card)
        for key in _hri_card_keys(card):
            cards_by_key.setdefault(key, set()).add(card["hri_card_id"])
    personal_leader_ids = (
        {str(personal_leader_id)} if personal_leader_id is not None
        else _ids_for_identity(cards_by_key, personal_leader)
    )
    personal_base_ids = (
        {str(personal_base_id)} if personal_base_id is not None
        else _ids_for_identity(cards_by_key, normalize_base(personal_base))
    )
    if any(
        len(cards_by_id.get(card_id, ())) != 1
        or (cards_by_id[card_id][0]["card_type"] or "").casefold() != card_type
        for ids, card_type in (
            (personal_leader_ids, "leader"), (personal_base_ids, "base")
        )
        for card_id in ids
    ):
        reasons.append("The selected leader or base ID is not a unique HRI card identity of the expected type.")
    if len(personal_leader_ids) != 1:
        reasons.append(
            "The personal leader does not resolve to exactly one HRI leader card identity; choose an available HRI leader."
        )
    if len(personal_base_ids) != 1:
        reasons.append(
            "The personal base does not resolve to exactly one HRI base card identity; generic base categories and HP-collapsed matches are not inferred. Choose an available HRI base."
        )
    if reasons:
        return _make_comparison_result(
            snapshot, dataset, meta_id, personal_format, meta, outcome_unit, None,
            personal_leader, personal_base, (), reasons, warnings,
        )
    personal_leader_id = next(iter(personal_leader_ids))
    personal_base_id = next(iter(personal_base_ids))
    leader_card = cards_by_id[personal_leader_id][0]
    base_card = cards_by_id[personal_base_id][0]
    personal_leader = personal_leader or _hri_card_display(leader_card)
    personal_base = personal_base or _hri_card_display(base_card)

    summary = summarize_snapshot(snapshot_id, database_path=database_path)
    row_groups = {}
    for row in matchup_rows:
        key = (
            row["leader_a_id"], row["base_a_id"], row["base_a_category"] or "",
            row["leader_b_id"], row["base_b_id"], row["base_b_category"] or "",
        )
        row_groups.setdefault(key, []).append(row)

    duplicate_keys = {key for key, values in row_groups.items() if len(values) != 1}
    if duplicate_keys:
        warnings.append(
            f"Skipped {len(duplicate_keys)} HRI matchup identity group(s) with repeated rows; their counts were not added."
        )
    unique_rows = [
        values[0]
        for key, values in row_groups.items()
        if key not in duplicate_keys
        and all(key[index] for index in (0, 1, 3, 4))
        and not key[2]
        and not key[5]
    ]
    own_rows = [
        row for row in unique_rows
        if str(row["leader_a_id"]) == personal_leader_id
        and str(row["base_a_id"]) == personal_base_id
        and not (
            str(row["leader_b_id"]) == personal_leader_id
            and str(row["base_b_id"]) == personal_base_id
        )
    ]
    category_only_rows = sum(
        1 for row in matchup_rows
        if str(row["leader_a_id"] or "") == personal_leader_id
        and str(row["base_a_id"] or "") == personal_base_id
        and (not row["base_b_id"] or row["base_b_category"])
    )
    if category_only_rows:
        warnings.append(
            f"The overall HRI reference excludes {category_only_rows} category-only or unresolved-base row(s) to avoid treating them as exact named-base matchups."
        )
    if not own_rows:
        reasons.append(
            "No unique HRI opponent rows with exact named bases are available for this deck identity and period."
        )
    else:
        if outcome_unit == "game":
            hri_wins = sum(row["game_wins"] for row in own_rows)
            hri_losses = sum(row["game_losses"] for row in own_rows)
            hri_draws = None
            hri_total = hri_wins + hri_losses
        else:
            hri_wins = sum(row["total_wins"] for row in own_rows)
            hri_losses = sum(row["total_losses"] for row in own_rows)
            hri_draws = sum(row["total_draws"] for row in own_rows)
            hri_total = hri_wins + hri_losses + hri_draws
        hri_decided = hri_wins + hri_losses
        overall = OverallComparison(
            outcome_unit=outcome_unit,
            personal_wins=summary.wins,
            personal_losses=summary.losses,
            personal_decided=summary.outcomes,
            personal_win_rate=summary.win_rate,
            personal_wilson_95=summary.wilson_95,
            hri_wins=hri_wins,
            hri_losses=hri_losses,
            hri_draws=hri_draws,
            hri_decided=hri_decided,
            hri_total=hri_total,
            hri_win_rate=hri_wins / hri_decided if hri_decided else None,
            hri_wilson_95=wilson_interval(hri_wins, hri_losses),
            matchup_rows=len(own_rows),
        )
        if hri_decided == 0:
            warnings.append("The HRI overall reference has zero decided outcomes; its rate is undefined.")

    hri_by_matchup = {
        (row["leader_a_id"], row["base_a_id"], row["leader_b_id"], row["base_b_id"]): row
        for row in unique_rows
    }

    comparisons = []
    unmatched = []
    for personal in summary.opponent_frequency:
        opponent_leader_ids = _ids_for_identity(cards_by_key, personal.leader)
        opponent_base_ids = _ids_for_identity(cards_by_key, normalize_base(personal.base))
        if len(opponent_leader_ids) != 1 or len(opponent_base_ids) != 1:
            unmatched.append(
                f"{personal.label}: exact opponent leader/base mapping to one HRI card identity is unavailable"
            )
            continue
        opponent_leader_id = next(iter(opponent_leader_ids))
        opponent_base_id = next(iter(opponent_base_ids))
        if (opponent_leader_id, opponent_base_id) == (personal_leader_id, personal_base_id):
            unmatched.append(f"{personal.label}: HRI mirror matchups are excluded from this comparison")
            continue
        key = (
            personal_leader_id, personal_base_id, opponent_leader_id, opponent_base_id
        )
        hri = hri_by_matchup.get(key)
        if hri is None:
            reverse_key = (
                opponent_leader_id, opponent_base_id, personal_leader_id, personal_base_id
            )
            if reverse_key in hri_by_matchup:
                unmatched.append(
                    f"{personal.label}: only reverse HRI orientation is available; results were not swapped"
                )
            else:
                unmatched.append(f"{personal.label}: no exact HRI matchup row in the selected meta and format")
            continue

        if outcome_unit == "game":
            hri_wins = hri["game_wins"]
            hri_losses = hri["game_losses"]
            hri_draws = None
            hri_total = hri_wins + hri_losses
        else:
            hri_wins = hri["total_wins"]
            hri_losses = hri["total_losses"]
            hri_draws = hri["total_draws"]
            hri_total = hri_wins + hri_losses + hri_draws
        hri_decided = hri_wins + hri_losses
        comparisons.append(
            MatchupComparison(
                outcome_unit=outcome_unit,
                opponent_leader=personal.leader,
                opponent_base=personal.base,
                personal_wins=personal.wins,
                personal_losses=personal.losses,
                personal_decided=personal.outcomes,
                personal_win_rate=personal.win_rate,
                personal_wilson_95=personal.wilson_95,
                hri_wins=hri_wins,
                hri_losses=hri_losses,
                hri_draws=hri_draws,
                hri_decided=hri_decided,
                hri_total=hri_total,
                hri_win_rate=hri_wins / hri_decided if hri_decided else None,
                hri_wilson_95=wilson_interval(hri_wins, hri_losses),
                hri_confidence_tier=hri["confidence_tier"],
            )
        )
        if hri["confidence_tier"] in {"insufficient_data", "low_confidence"}:
            warnings.append(
                f"HRI matchup {personal.label} has confidence tier {hri['confidence_tier']!r}."
            )
    warnings.extend(unmatched)
    if not comparisons:
        warnings.append(
            "No exact same-orientation personal-deck-row versus opponent-column comparisons were available."
        )
    return _make_comparison_result(
        snapshot, dataset, meta_id, personal_format or meta["format"], meta, outcome_unit,
        overall if own_rows else None, personal_leader, personal_base, comparisons,
        reasons, warnings,
    )