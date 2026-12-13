"""Validated, dialog-free importers for user-provided analysis files."""

import csv
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
import unicodedata

from .common import get_base_data, normalize_base, resolve_leader


REQUIRED_COLUMNS = {
    "opponent_leader": {"opponentleader"},
    "opponent_base": {"opponentbase"},
    "wins": {"wins"},
    "losses": {"losses"},
}
PERCENT_COLUMNS = {"winpercent", "winpercentage", "winrate", "winratepercent"}
PERCENT_WARNING_TOLERANCE = 0.51


class ImportValidationError(ValueError):
    """An input file could not be safely interpreted as opponent statistics."""


@dataclass(frozen=True)
class KarabastRow:
    line_number: int
    raw_fields: dict
    opponent_leader: str
    opponent_base: str
    wins: int
    losses: int
    source_win_percent: float = None
    win_rate: float = None
    normalized_leader: str = None
    leader_status: str = "unknown"
    leader_aspects: tuple = ()
    normalized_base: str = None
    base_aspect: str = None
    base_hp: str = None


@dataclass(frozen=True)
class KarabastImport:
    source_path: str
    encoding: str
    headers: tuple
    unknown_columns: tuple
    rows: tuple
    warnings: tuple


def _header_token(value):
    folded = unicodedata.normalize("NFKD", str(value)).casefold()
    return "".join(character for character in folded if character.isalnum())


def _column_mapping(headers):
    token_indexes = {}
    semantic_indexes = {}
    for index, header in enumerate(headers):
        token = _header_token(header)
        if not token:
            raise ImportValidationError(f"CSV header column {index + 1} is empty")
        if token in token_indexes:
            previous = headers[token_indexes[token]]
            raise ImportValidationError(
                f"duplicate CSV header for {previous!r} and {header!r}"
            )
        token_indexes[token] = index

        semantic = None
        for field, aliases in REQUIRED_COLUMNS.items():
            if token in aliases:
                semantic = field
                break
        if token in PERCENT_COLUMNS:
            semantic = "source_win_percent"
        if semantic:
            if semantic in semantic_indexes:
                previous = headers[semantic_indexes[semantic]]
                field_label = "WinPercent" if semantic == "source_win_percent" else semantic.replace("_", " ").title()
                raise ImportValidationError(
                    f"duplicate column mapping for {field_label}: {previous!r} and {header!r}"
                )
            semantic_indexes[semantic] = index

    missing = [field.replace("_", " ").title() for field in REQUIRED_COLUMNS if field not in semantic_indexes]
    if missing:
        raise ImportValidationError(f"CSV is missing required columns: {', '.join(missing)}")
    known_indexes = set(semantic_indexes.values())
    unknown = tuple(header for index, header in enumerate(headers) if index not in known_indexes)
    return semantic_indexes, unknown


def _parse_count(value, row_number, field_name):
    text = str(value).strip()
    if not re.fullmatch(r"[0-9]+", text):
        raise ImportValidationError(
            f"row {row_number} field {field_name} must be a non-negative integer; got {value!r}"
        )
    return int(text)


def _parse_percentage(value):
    text = str(value).strip()
    if text.endswith("%"):
        text = text[:-1].strip()
    try:
        percentage = Decimal(text)
    except InvalidOperation:
        return None
    if not percentage.is_finite() or percentage < 0 or percentage > 100:
        return None
    return float(percentage)


def _build_row(row_number, headers, values, indexes, leader_lookup, base_lookup, warnings):
    raw_fields = dict(zip(headers, values))
    leader = values[indexes["opponent_leader"]]
    base = values[indexes["opponent_base"]]
    if not leader.strip():
        raise ImportValidationError(f"row {row_number} field OpponentLeader must not be empty")
    if not base.strip():
        raise ImportValidationError(f"row {row_number} field OpponentBase must not be empty")

    wins = _parse_count(values[indexes["wins"]], row_number, "Wins")
    losses = _parse_count(values[indexes["losses"]], row_number, "Losses")
    total = wins + losses
    win_rate = wins / total if total else None

    source_percent = None
    percentage_index = indexes.get("source_win_percent")
    if percentage_index is not None and values[percentage_index].strip():
        source_percent = _parse_percentage(values[percentage_index])
        if source_percent is None:
            warnings.append(
                f"row {row_number} field {headers[percentage_index]} is not a valid percentage; "
                "the rate is recomputed from Wins and Losses"
            )
        elif win_rate is None:
            warnings.append(
                f"row {row_number} source percentage cannot be checked because Wins and Losses are both zero"
            )
        elif abs(source_percent - win_rate * 100) > PERCENT_WARNING_TOLERANCE:
            warnings.append(
                f"row {row_number} source percentage {source_percent:g}% disagrees with "
                f"the recomputed rate {win_rate * 100:.2f}%"
            )

    resolution = resolve_leader(leader, leader_lookup if leader_lookup is not None else {})
    leader_aspects = tuple((resolution.data or {}).get("aspects") or ())
    base_data = get_base_data(base, base_lookup if base_lookup is not None else {})
    return KarabastRow(
        line_number=row_number,
        raw_fields=raw_fields,
        opponent_leader=leader,
        opponent_base=base,
        wins=wins,
        losses=losses,
        source_win_percent=source_percent,
        win_rate=win_rate,
        normalized_leader=resolution.normalized_name,
        leader_status=resolution.status,
        leader_aspects=leader_aspects,
        normalized_base=normalize_base(base),
        base_aspect=base_data.get("aspect"),
        base_hp=str(base_data["hp"]) if base_data.get("hp") is not None else None,
    )


def parse_karabast_csv(path, encoding="utf-8-sig", leader_lookup=None, base_lookup=None):
    """Read and validate an opponent-stat CSV without inferring match semantics.

    Wins and losses are treated as the source's aggregate counts. Any percentage
    column is retained only as a cross-check; the returned rate is derived from
    wins divided by wins plus losses and is undefined when both are zero.
    """
    source_path = Path(path)
    try:
        csv_file = source_path.open("r", encoding=encoding, newline="")
    except (OSError, LookupError) as error:
        raise ImportValidationError(f"Unable to open {source_path}: {error}") from error

    warnings = []
    try:
        with csv_file:
            reader = csv.reader(csv_file, strict=True)
            try:
                raw_headers = next(reader)
            except StopIteration:
                raise ImportValidationError(f"CSV file is empty: {source_path}") from None

            headers = tuple(header.strip().lstrip("\ufeff") for header in raw_headers)
            indexes, unknown_columns = _column_mapping(headers)
            rows = []
            for row_number, values in enumerate(reader, start=2):
                if not values or all(not value.strip() for value in values):
                    continue
                if len(values) > len(headers):
                    raise ImportValidationError(
                        f"row {row_number} has too many fields ({len(values)} values for {len(headers)} columns)"
                    )
                if len(values) < len(headers):
                    missing_fields = headers[len(values):]
                    raise ImportValidationError(
                        f"row {row_number} has missing fields: {', '.join(missing_fields)}"
                    )
                rows.append(
                    _build_row(
                        row_number, headers, values, indexes, leader_lookup, base_lookup, warnings
                    )
                )
    except UnicodeDecodeError as error:
        encoding_label = "UTF-8" if encoding.casefold().replace("_", "-") in {"utf-8", "utf-8-sig"} else encoding
        raise ImportValidationError(
            f"Unable to decode {source_path}; {encoding_label} encoding failed. Verify the file "
            "encoding or pass the correct encoding explicitly"
        ) from error
    except csv.Error as error:
        raise ImportValidationError(f"Malformed CSV in {source_path}: {error}") from error
    return KarabastImport(
        source_path=str(source_path.resolve()),
        encoding=encoding,
        headers=headers,
        unknown_columns=unknown_columns,
        rows=tuple(rows),
        warnings=tuple(warnings),
    )