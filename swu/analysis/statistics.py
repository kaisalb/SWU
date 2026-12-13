"""Weighted, snapshot-scoped personal matchup statistics."""

from dataclasses import asdict, dataclass
import math
from pathlib import Path
import sqlite3

from .common import format_aspects, get_base_data, identity_key, normalize_base, resolve_leader
from .storage import (
    get_identity_corrections,
    get_snapshot,
    load_snapshot_rows,
)


WILSON_Z_95 = 1.959963984540054
LOW_SAMPLE_THRESHOLD = 30
DENOMINATOR_DEFINITION = (
    "Win rate = sum(Wins) / (sum(Wins) + sum(Losses)); draws are not represented "
    "and match-versus-game semantics are not inferred."
)
FREQUENCY_DEFINITION = (
    "Personal opponent frequency is each group's reported Wins + Losses divided by "
    "the selected snapshot's reported outcomes; it is not overall meta share or a count of people."
)
WILSON_CAVEAT = (
    "95% Wilson intervals are descriptive and assume independent decided results; "
    "repeated opponents or other clustering can violate that assumption."
)


@dataclass(frozen=True)
class GroupStatistic:
    label: str
    row_count: int
    wins: int
    losses: int
    outcomes: int
    win_rate: float
    wilson_95: tuple
    frequency_share: float
    low_sample: bool
    resolution_status: str = None
    leader: str = None
    base: str = None


@dataclass(frozen=True)
class AnalysisResult:
    snapshot_id: int
    deck_id: str
    source_name: str
    source_filename: str
    source_sha256: str
    observed_at: str
    filters: dict
    total_rows: int
    rows_selected: int
    wins: int
    losses: int
    outcomes: int
    win_rate: float
    wilson_95: tuple
    by_leader: tuple
    by_base: tuple
    by_aspect: tuple
    opponent_frequency: tuple
    denominator_definition: str
    frequency_definition: str
    warnings: tuple
    snapshot_ids: tuple = ()
    source_snapshots: tuple = ()

    def as_dict(self):
        return asdict(self)


@dataclass(frozen=True)
class CorrectionValidation:
    field: str
    raw_value: str
    corrected_value: str
    status: str
    normalized_value: str = None


def wilson_interval(wins, losses, z=WILSON_Z_95):
    """Return the two-sided Wilson score interval as fractions in [0, 1]."""
    outcomes = wins + losses
    if outcomes == 0:
        return None
    proportion = wins / outcomes
    z_squared = z * z
    denominator = 1 + z_squared / outcomes
    center = (proportion + z_squared / (2 * outcomes)) / denominator
    margin = (
        z
        * math.sqrt(
            proportion * (1 - proportion) / outcomes
            + z_squared / (4 * outcomes * outcomes)
        )
        / denominator
    )
    return max(0.0, center - margin), min(1.0, center + margin)


def _rate(wins, losses):
    outcomes = wins + losses
    return wins / outcomes if outcomes else None


def _normalized_filters(filters):
    filters = filters or {}
    if not hasattr(filters, "items"):
        raise ValueError(
            "filters must be a mapping with leader, base, aspect, and/or opponent keys"
        )
    invalid = set(filters) - {"leader", "base", "aspect", "opponent"}
    if invalid:
        raise ValueError(f"Unsupported filter(s): {', '.join(sorted(invalid))}")
    normalized = {}
    display = {}
    for field, selected in filters.items():
        if selected is None:
            continue
        if isinstance(selected, str):
            values = (selected,)
        else:
            try:
                values = tuple(selected)
            except TypeError as error:
                raise ValueError(f"{field} filter must be a string or iterable of strings") from error
        values = tuple(str(value).strip() for value in values if str(value).strip())
        if not values:
            continue
        normalized[field] = {identity_key(value) for value in values}
        display[field] = values
    return normalized, display


def _load_current_lookups(card_database_path=None):
    from ..cards import build_lookups, load_cards
    from ..database import default_database_path

    path = Path(card_database_path) if card_database_path is not None else default_database_path()
    if not path.is_file():
        return {}, {}, False
    try:
        leaders, bases = build_lookups(load_cards(path))
    except (OSError, sqlite3.Error, ValueError):
        return {}, {}, False
    return leaders, bases, True


def _apply_corrections(rows, corrections, card_database_path):
    if not corrections:
        return rows
    leader_lookup, base_lookup, catalog_available = _load_current_lookups(card_database_path)
    corrected_rows = []
    for row in rows:
        row = dict(row)
        leader_target = corrections.get(("leader", identity_key(row["opponent_leader"])))
        if leader_target:
            resolution = resolve_leader(leader_target, leader_lookup)
            row["normalized_leader"] = (
                resolution.normalized_name if resolution.status == "matched" else leader_target
            )
            row["leader_status"] = (
                "manual" if resolution.status == "matched" else "manual_unverified"
            )
            row["leader_aspects"] = tuple((resolution.data or {}).get("aspects") or ())
            if not catalog_available:
                row["leader_aspects"] = ()

        base_target = corrections.get(("base", identity_key(row["opponent_base"])))
        if base_target:
            row["normalized_base"] = normalize_base(base_target)
            base_data = get_base_data(row["normalized_base"], base_lookup)
            row["base_aspect"] = base_data.get("aspect")
            row["base_hp"] = str(base_data["hp"]) if base_data.get("hp") is not None else None
        corrected_rows.append(row)
    return corrected_rows


def _matches_filters(row, filters):
    leader_label = row["normalized_leader"] or row["opponent_leader"].strip()
    base_label = row["normalized_base"] or row["opponent_base"].strip()
    if "leader" in filters and not {
        identity_key(leader_label), identity_key(row["opponent_leader"])
    }.intersection(filters["leader"]):
        return False
    if "base" in filters and not {
        identity_key(base_label), identity_key(row["opponent_base"])
    }.intersection(filters["base"]):
        return False
    if "aspect" in filters:
        aspects = {identity_key(aspect) for aspect in row["leader_aspects"]}
        if row["base_aspect"]:
            aspects.add(identity_key(row["base_aspect"]))
        if not aspects.intersection(filters["aspect"]):
            return False
    if "opponent" in filters:
        matchup = f"{_leader_label(row)} @ {_base_label(row)}"
        if identity_key(matchup) not in filters["opponent"]:
            return False
    return True


def _leader_label(row):
    return row["normalized_leader"] or row["opponent_leader"].strip()


def _base_label(row):
    return row["normalized_base"] or row["opponent_base"].strip()


def _aspect_label(row):
    aspects = set(row["leader_aspects"])
    if row["base_aspect"]:
        aspects.add(row["base_aspect"])
    return format_aspects(list(aspects)) or "Unknown"


def _summarize_groups(
    rows, key_function, total_outcomes, include_matchup=False, include_resolution_status=False
):
    grouped = {}
    for row in rows:
        key = key_function(row)
        if key not in grouped:
            grouped[key] = {
                "row_count": 0,
                "wins": 0,
                "losses": 0,
                "statuses": set(),
                "leader": None,
                "base": None,
            }
        group = grouped[key]
        group["row_count"] += 1
        group["wins"] += row["wins"]
        group["losses"] += row["losses"]
        group["statuses"].add(row["leader_status"])
        if include_matchup:
            group["leader"], group["base"] = key

    summaries = []
    for key, group in grouped.items():
        wins = group["wins"]
        losses = group["losses"]
        outcomes = wins + losses
        if include_matchup:
            leader, base = key
            label = f"{leader} @ {base}"
        else:
            label = key
            leader = group["leader"]
            base = group["base"]
        statuses = group["statuses"]
        status = next(iter(statuses)) if len(statuses) == 1 else "mixed"
        summaries.append(
            GroupStatistic(
                label=label,
                row_count=group["row_count"],
                wins=wins,
                losses=losses,
                outcomes=outcomes,
                win_rate=_rate(wins, losses),
                wilson_95=wilson_interval(wins, losses),
                frequency_share=outcomes / total_outcomes if total_outcomes else None,
                low_sample=0 < outcomes < LOW_SAMPLE_THRESHOLD,
                resolution_status=status if include_resolution_status else None,
                leader=leader,
                base=base,
            )
        )
    return tuple(sorted(summaries, key=lambda group: (-group.outcomes, group.label.casefold())))


def summarize_snapshot(snapshot_id, filters=None, database_path=None, card_database_path=None):
    """Summarize exactly one explicitly selected snapshot using weighted counts."""
    snapshot = get_snapshot(snapshot_id, database_path)
    normalized_filters, display_filters = _normalized_filters(filters)
    all_rows = _selected_snapshot_rows(snapshot_id, database_path, card_database_path)
    rows = [row for row in all_rows if _matches_filters(row, normalized_filters)]

    wins = sum(row["wins"] for row in rows)
    losses = sum(row["losses"] for row in rows)
    outcomes = wins + losses
    win_rate = _rate(wins, losses)
    interval = wilson_interval(wins, losses)
    warnings = list(snapshot["warnings"]) + [WILSON_CAVEAT]
    if outcomes == 0:
        warnings.append("No wins or losses are recorded for this selection; its win rate and interval are undefined.")
    elif outcomes < LOW_SAMPLE_THRESHOLD:
        warnings.append(
            f"Low sample size: {outcomes} reported decided results is fewer than {LOW_SAMPLE_THRESHOLD}."
        )
    unresolved_rows = sum(
        row["leader_status"] in {"unknown", "ambiguous", "manual_unverified"} for row in rows
    )
    if unresolved_rows:
        warnings.append(
            f"{unresolved_rows} row(s) retain unknown or ambiguous leader identities and are grouped by their raw names."
        )

    by_leader = _summarize_groups(
        rows, _leader_label, outcomes, include_resolution_status=True
    )
    by_base = _summarize_groups(rows, _base_label, outcomes)
    by_aspect = _summarize_groups(rows, _aspect_label, outcomes)
    opponent_frequency = _summarize_groups(
        rows,
        lambda row: (_leader_label(row), _base_label(row)),
        outcomes,
        include_matchup=True,
        include_resolution_status=True,
    )
    return AnalysisResult(
        snapshot_id=snapshot["snapshot_id"],
        deck_id=snapshot["deck_id"],
        source_name=snapshot["source_name"],
        source_filename=snapshot["source_filename"],
        source_sha256=snapshot["file_sha256"],
        observed_at=snapshot["observed_at"],
        filters=display_filters,
        total_rows=len(all_rows),
        rows_selected=len(rows),
        wins=wins,
        losses=losses,
        outcomes=outcomes,
        win_rate=win_rate,
        wilson_95=interval,
        by_leader=by_leader,
        by_base=by_base,
        by_aspect=by_aspect,
        opponent_frequency=opponent_frequency,
        denominator_definition=DENOMINATOR_DEFINITION,
        frequency_definition=FREQUENCY_DEFINITION,
        warnings=tuple(warnings),
        snapshot_ids=(snapshot["snapshot_id"],),
        source_snapshots=(_snapshot_provenance(snapshot),),
    )


def _snapshot_provenance(snapshot):
    return {
        "snapshot_id": snapshot["snapshot_id"],
        "deck_id": snapshot["deck_id"],
        "source_name": snapshot["source_name"],
        "source_filename": snapshot["source_filename"],
        "source_sha256": snapshot["file_sha256"],
        "imported_at": snapshot["imported_at"],
        "observed_at": snapshot["observed_at"],
        "outcome_unit": snapshot["outcome_unit"],
        "scope": snapshot["scope"],
    }


def _validate_snapshot_combination(snapshot_ids, database_path, confirm_disjoint):
    try:
        ids = tuple(int(snapshot_id) for snapshot_id in snapshot_ids)
    except (TypeError, ValueError) as error:
        raise ValueError("Select at least two valid snapshot IDs to combine") from error
    if len(ids) < 2:
        raise ValueError("Select at least two snapshots to combine")
    if len(set(ids)) != len(ids):
        raise ValueError("A snapshot can only be selected once for a combined analysis")

    snapshots = tuple(get_snapshot(snapshot_id, database_path) for snapshot_id in ids)
    hashes = [snapshot["file_sha256"] for snapshot in snapshots]
    if len(set(hashes)) != len(hashes):
        raise ValueError("Cannot combine snapshots with identical file content")
    known_units = {snapshot["outcome_unit"] for snapshot in snapshots} - {"unknown"}
    if len(known_units) > 1:
        raise ValueError("Cannot combine match and game results; the result units conflict")
    if not confirm_disjoint:
        raise ValueError(
            "Selected snapshots may overlap; combine only after confirming they contain "
            "distinct outcomes with confirm_disjoint=True"
        )
    return ids, snapshots


def summarize_snapshots(
    snapshot_ids,
    filters=None,
    confirm_disjoint=False,
    database_path=None,
    card_database_path=None,
):
    """Summarize explicitly selected snapshots after the caller confirms non-overlap."""
    ids, snapshots = _validate_snapshot_combination(
        snapshot_ids, database_path, confirm_disjoint
    )
    normalized_filters, display_filters = _normalized_filters(filters)
    all_rows = []
    for snapshot_id in ids:
        snapshot_rows = _selected_snapshot_rows(
            snapshot_id, database_path, card_database_path
        )
        for row in snapshot_rows:
            row["_snapshot_id"] = snapshot_id
        all_rows.extend(snapshot_rows)
    rows = [row for row in all_rows if _matches_filters(row, normalized_filters)]

    wins = sum(row["wins"] for row in rows)
    losses = sum(row["losses"] for row in rows)
    outcomes = wins + losses
    deck_ids = tuple(dict.fromkeys(snapshot["deck_id"] for snapshot in snapshots))
    deck_label = "Combined: " + ", ".join(deck_ids)
    warnings = [
        f"Snapshot {snapshot['snapshot_id']} ({snapshot['deck_id']}): {warning}"
        for snapshot in snapshots
        for warning in snapshot["warnings"]
    ]
    warnings.append(
        "These snapshots were combined after the user's confirmation that their outcomes "
        "are distinct; partial overlap cannot be detected automatically."
    )
    if any(snapshot["outcome_unit"] == "unknown" for snapshot in snapshots):
        warnings.append(
            "At least one selected snapshot has an unspecified result unit; combined counts "
            "retain that uncertainty."
        )
    warnings.append(WILSON_CAVEAT)
    if outcomes == 0:
        warnings.append(
            "No wins or losses are recorded for this selection; its win rate and interval are undefined."
        )
    elif outcomes < LOW_SAMPLE_THRESHOLD:
        warnings.append(
            f"Low sample size: {outcomes} reported decided results is fewer than {LOW_SAMPLE_THRESHOLD}."
        )
    unresolved_rows = sum(
        row["leader_status"] in {"unknown", "ambiguous", "manual_unverified"}
        for row in rows
    )
    if unresolved_rows:
        warnings.append(
            f"{unresolved_rows} row(s) retain unknown or ambiguous leader identities and are grouped by their raw names."
        )

    source_snapshots = tuple(_snapshot_provenance(snapshot) for snapshot in snapshots)
    return AnalysisResult(
        snapshot_id=None,
        deck_id=deck_label,
        source_name="Karabast CSV (combined)",
        source_filename="; ".join(snapshot["source_filename"] for snapshot in snapshots),
        source_sha256="",
        observed_at="",
        filters=display_filters,
        total_rows=len(all_rows),
        rows_selected=len(rows),
        wins=wins,
        losses=losses,
        outcomes=outcomes,
        win_rate=_rate(wins, losses),
        wilson_95=wilson_interval(wins, losses),
        by_leader=_summarize_groups(
            rows, _leader_label, outcomes, include_resolution_status=True
        ),
        by_base=_summarize_groups(rows, _base_label, outcomes),
        by_aspect=_summarize_groups(rows, _aspect_label, outcomes),
        opponent_frequency=_summarize_groups(
            rows,
            lambda row: (_leader_label(row), _base_label(row)),
            outcomes,
            include_matchup=True,
            include_resolution_status=True,
        ),
        denominator_definition=DENOMINATOR_DEFINITION,
        frequency_definition=(
            "Personal opponent frequency is each group's reported Wins + Losses divided by "
            "the outcomes in the selected snapshots combined; it is not overall meta share or a count of people."
        ),
        warnings=tuple(warnings),
        snapshot_ids=ids,
        source_snapshots=source_snapshots,
    )


def _selected_snapshot_rows(snapshot_id, database_path=None, card_database_path=None):
    get_snapshot(snapshot_id, database_path)
    rows = load_snapshot_rows(snapshot_id, database_path)
    corrections = {
        (field, identity_key(raw_value)): corrected_value
        for (field, raw_value), corrected_value in get_identity_corrections(database_path).items()
    }
    return _apply_corrections(rows, corrections, card_database_path)


def load_filtered_snapshot_rows(
    snapshot_id, filters=None, database_path=None, card_database_path=None
):
    """Return the stored rows selected by the same filters as snapshot summaries."""
    normalized_filters, _display_filters = _normalized_filters(filters)
    rows = _selected_snapshot_rows(snapshot_id, database_path, card_database_path)
    return [row for row in rows if _matches_filters(row, normalized_filters)]


def load_filtered_snapshots_rows(
    snapshot_ids,
    filters=None,
    confirm_disjoint=False,
    database_path=None,
    card_database_path=None,
):
    """Return filtered rows from a confirmed, compatible multi-snapshot selection."""
    ids, _snapshots = _validate_snapshot_combination(
        snapshot_ids, database_path, confirm_disjoint
    )
    normalized_filters, _display_filters = _normalized_filters(filters)
    rows = []
    for snapshot_id in ids:
        snapshot_rows = _selected_snapshot_rows(
            snapshot_id, database_path, card_database_path
        )
        for row in snapshot_rows:
            row["_snapshot_id"] = snapshot_id
        rows.extend(snapshot_rows)
    return [row for row in rows if _matches_filters(row, normalized_filters)]


def revalidate_identity_corrections(database_path=None, card_database_path=None):
    """Check stored user corrections against the current local card catalog."""
    corrections = get_identity_corrections(database_path)
    if not corrections:
        return ()
    leader_lookup, base_lookup, available = _load_current_lookups(card_database_path)
    results = []
    for (field, raw_value), corrected_value in sorted(corrections.items()):
        if not available:
            status, normalized = "catalog_unavailable", None
        elif field == "leader":
            resolution = resolve_leader(corrected_value, leader_lookup)
            status = resolution.status
            normalized = resolution.normalized_name
        else:
            normalized_base = normalize_base(corrected_value)
            key = identity_key(normalized_base)
            if key in getattr(base_lookup, "ambiguous_keys", ()):
                status, normalized = "ambiguous", None
            elif base_lookup.get(key):
                status, normalized = "matched", normalized_base
            elif get_base_data(normalized_base, base_lookup):
                status, normalized = "descriptor", normalized_base
            else:
                status, normalized = "unknown", None
        results.append(
            CorrectionValidation(field, raw_value, corrected_value, status, normalized)
        )
    return tuple(results)