"""Dialog-free report orchestration and analysis CSV exports."""

import csv
from dataclasses import asdict
from datetime import datetime
import json
from pathlib import Path
import re
import threading


ANALYSIS_CSV_FIELDS = (
    "snapshot_id", "snapshot_ids", "source_snapshots", "deck_id", "source_name", "source_filename", "source_sha256",
    "observed_at", "filters", "label", "row_count", "wins", "losses", "outcomes",
    "win_rate", "wilson_95_low", "wilson_95_high", "frequency_share", "low_sample",
    "resolution_status", "leader", "base", "warnings", "denominator_definition",
    "frequency_definition",
)
HRI_COMPARISON_CSV_FIELDS = (
    "scope", "available", "snapshot_id", "benchmark_id", "personal_leader", "personal_base",
    "outcome_unit", "source_url", "meta_id", "format", "period_start", "period_end", "generation",
    "attribution", "license", "population", "personal_population",
    "opponent_leader", "opponent_base", "personal_wins", "personal_losses", "personal_decided",
    "personal_win_rate", "personal_wilson_95_low", "personal_wilson_95_high", "hri_wins",
    "hri_losses", "hri_draws", "hri_decided", "hri_total", "hri_win_rate",
    "hri_wilson_95_low", "hri_wilson_95_high", "hri_confidence_tier", "hri_matchup_rows",
    "outcome_definition", "unavailable_reasons", "warnings",
)
_PLOT_LOCK = threading.Lock()


def generate_reports(
    data,
    output_root,
    filename_stem,
    plotter,
    selected_leaders=None,
    highlighted_full=None,
    include_full=True,
):
    """Run the plotter for the full input and optional selected-opponents data."""
    report_root = Path(output_root) / filename_stem
    full_dir = report_root / "full_report"
    selected_dir = report_root / "selected_opponents_report"
    if include_full:
        plotter(data, str(full_dir), prefix="Full Dataset: ", filename_stem=filename_stem,
                highlighted=highlighted_full)
    if selected_leaders:
        selected = set(selected_leaders)
        if hasattr(data, "columns"):
            selected_data = data[data["LeaderNorm"].isin(selected)]
        else:
            selected_data = [row for row in data if row.get("LeaderNorm") in selected]
        plotter(selected_data, str(selected_dir), prefix="Selected Opponents: ", filename_stem=filename_stem,
                highlighted=selected_leaders)
    return {"full": str(full_dir), "selected_opponents": str(selected_dir)}


def plot_snapshot(
    snapshot_id,
    output_dir=None,
    filters=None,
    database_path=None,
    card_database_path=None,
):
    """Render the legacy chart suite from one saved snapshot and its active filters."""
    from .analysis.statistics import load_filtered_snapshot_rows
    from .analysis.storage import get_snapshot

    rows = load_filtered_snapshot_rows(
        snapshot_id,
        filters=filters,
        database_path=database_path,
        card_database_path=card_database_path,
    )
    if not rows:
        raise ValueError("No opponent rows match the active filters; clear or change a filter before plotting")
    snapshot = get_snapshot(snapshot_id, database_path)
    return _render_saved_rows(
        rows,
        output_dir,
        f"snapshot-{snapshot_id}",
        f"Snapshot {snapshot_id}",
        snapshot["deck_id"],
        card_database_path,
    )


def plot_snapshots(
    snapshot_ids,
    output_dir=None,
    filters=None,
    confirm_disjoint=False,
    database_path=None,
    card_database_path=None,
):
    """Render the same chart suite from multiple explicitly confirmed snapshots."""
    from .analysis.statistics import load_filtered_snapshots_rows
    from .analysis.storage import get_snapshot

    rows = load_filtered_snapshots_rows(
        snapshot_ids,
        filters=filters,
        confirm_disjoint=confirm_disjoint,
        database_path=database_path,
        card_database_path=card_database_path,
    )
    if not rows:
        raise ValueError("No opponent rows match the active filters; clear or change a filter before plotting")
    ids = tuple(int(snapshot_id) for snapshot_id in snapshot_ids)
    snapshots = tuple(get_snapshot(snapshot_id, database_path) for snapshot_id in ids)
    ids_label = "-".join(str(snapshot_id) for snapshot_id in ids)
    deck_label = ", ".join(dict.fromkeys(snapshot["deck_id"] for snapshot in snapshots))
    return _render_saved_rows(
        rows,
        output_dir,
        f"combined-snapshots-{ids_label}",
        f"Combined Snapshots {ids_label}",
        deck_label,
        card_database_path,
    )


def _render_saved_rows(rows, output_dir, output_stem, title, deck_id, card_database_path):
    import pandas as pd

    from .analysis.common import format_aspects

    plot_records = []
    for row in rows:
        leader_aspects_known = row["leader_status"] in {"matched", "manual"}
        leader_aspects = (
            list(row["leader_aspects"])
            if leader_aspects_known
            else []
        )
        base_aspect = row["base_aspect"]
        if not leader_aspects_known:
            deck_aspects = "Unknown"
        else:
            combined_aspects = list(leader_aspects)
            if base_aspect:
                combined_aspects.append(str(base_aspect))
            deck_aspects = format_aspects(combined_aspects)
        record = dict(row["raw_fields"])
        record.update({
            "OpponentLeader": row["opponent_leader"],
            "OpponentBase": row["opponent_base"],
            "Wins": row["wins"],
            "Losses": row["losses"],
            "LeaderNorm": row["normalized_leader"] or row["opponent_leader"].strip(),
            "BaseNorm": row["normalized_base"] or row["opponent_base"].strip(),
            "LeaderAspects": leader_aspects,
            "BaseAspect": base_aspect,
            "BaseHP": row["base_hp"],
            "LeaderAspectsStr": format_aspects(leader_aspects) if leader_aspects_known else "Unknown",
            "DeckAspects": deck_aspects,
        })
        plot_records.append(record)

    import kabastCSVprocessing as plot_module

    output = None
    images = {} if output_dir is None else None
    if output_dir is not None:
        output_root = Path(output_dir)
        output = output_root / f"{output_stem}-{datetime.now().strftime('%Y%m%d-%H%M%S-%f')}"
    deck_filename = re.sub(r"[^A-Za-z0-9._ -]+", "_", deck_id).strip(" .") or "Deck"
    with _PLOT_LOCK:
        old_lookups = None
        try:
            if card_database_path is not None and Path(card_database_path).is_file():
                from .cards import build_lookups, load_cards

                old_lookups = (plot_module.leader_lookup, plot_module.base_lookup)
                leader_lookup, base_lookup = build_lookups(load_cards(card_database_path))
                plot_module.leader_lookup = leader_lookup
                plot_module.base_lookup = base_lookup
            if output is not None:
                output.mkdir(parents=True, exist_ok=True)
            plot_module.generate_plots(
                pd.DataFrame(plot_records),
                str(output) if output is not None else None,
                prefix=f"Full Dataset: {title}: ",
                filename_stem=f"{title} - {deck_filename}",
                highlighted=[],
                image_sink=images,
            )
        finally:
            if old_lookups is not None:
                plot_module.leader_lookup, plot_module.base_lookup = old_lookups
    expected_charts = (
        "win_rate_by_leader.png",
        "win_rate_by_leader_aspect.png",
        "win_rate_by_deck_aspect.png",
        "aspect_matchup_heatmap.png",
        "popularity_vs_winrate.png",
    )
    if output is None:
        generated = tuple(name for name in expected_charts if name in images)
    else:
        generated = tuple(name for name in expected_charts if (output / name).is_file())
    warnings = []
    if "aspect_matchup_heatmap.png" not in generated:
        warnings.append(
            "Aspect matchup heatmap was omitted because the selected rows do not contain resolved leader and base aspects."
        )
    result = {
        "directory": str(output) if output is not None else None,
        "rows_plotted": len(plot_records),
        "charts": generated,
        "warnings": tuple(warnings),
    }
    if images is not None:
        result["images"] = images
    return result


def _analysis_export_rows(result, table):
    tables = {
        "by-leader": result.by_leader,
        "by-base": result.by_base,
        "by-aspect": result.by_aspect,
        "opponent-frequency": result.opponent_frequency,
    }
    metadata = {
        "snapshot_id": result.snapshot_id,
        "snapshot_ids": json.dumps(result.snapshot_ids, ensure_ascii=False),
        "source_snapshots": json.dumps(
            result.source_snapshots, ensure_ascii=False, sort_keys=True
        ),
        "deck_id": result.deck_id,
        "source_name": result.source_name,
        "source_filename": result.source_filename,
        "source_sha256": result.source_sha256,
        "observed_at": result.observed_at,
        "filters": json.dumps(result.filters, ensure_ascii=False, sort_keys=True),
        "warnings": json.dumps(result.warnings, ensure_ascii=False),
        "denominator_definition": result.denominator_definition,
        "frequency_definition": result.frequency_definition,
    }
    if table == "totals":
        groups = [
            {
                "label": "Selected snapshots total" if len(result.snapshot_ids) > 1 else "Selected snapshot total",
                "row_count": result.rows_selected,
                "wins": result.wins,
                "losses": result.losses,
                "outcomes": result.outcomes,
                "win_rate": result.win_rate,
                "wilson_95": result.wilson_95,
                "frequency_share": 1.0 if result.outcomes else None,
                "low_sample": 0 < result.outcomes < 30,
                "resolution_status": None,
                "leader": None,
                "base": None,
            }
        ]
    else:
        try:
            groups = tables[table]
        except KeyError as error:
            raise ValueError(f"Unsupported analysis table: {table}") from error

    rows = []
    for group in groups:
        values = asdict(group) if not isinstance(group, dict) else dict(group)
        interval = values.get("wilson_95")
        values["wilson_95_low"] = interval[0] if interval else None
        values["wilson_95_high"] = interval[1] if interval else None
        values.pop("wilson_95", None)
        rows.append({**metadata, **values})
    return rows


def export_analysis_csv(result, output_path, table="opponent-frequency"):
    """Write one snapshot summary table with provenance and denominator definitions."""
    rows = _analysis_export_rows(result, table)
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as output_file:
        writer = csv.DictWriter(output_file, fieldnames=ANALYSIS_CSV_FIELDS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    return path


def export_hri_comparison_csv(result, output_path):
    """Export overall and exact matchup comparisons with separate provenance."""
    metadata = {
        "available": result.available,
        "snapshot_id": result.snapshot_id,
        "benchmark_id": result.benchmark_id,
        "personal_leader": result.personal_leader,
        "personal_base": result.personal_base,
        "outcome_unit": result.outcome_unit,
        "source_url": result.source_url,
        "meta_id": result.meta_id,
        "format": result.format,
        "period_start": result.period_start,
        "period_end": result.period_end,
        "generation": result.generation,
        "attribution": result.attribution,
        "license": result.license,
        "population": result.population,
        "personal_population": result.personal_population,
        "outcome_definition": result.outcome_definition,
        "unavailable_reasons": json.dumps(result.unavailable_reasons, ensure_ascii=False),
        "warnings": json.dumps(result.warnings, ensure_ascii=False),
    }
    rows = []
    if result.overall is not None:
        values = asdict(result.overall)
        personal_interval = values.pop("personal_wilson_95")
        hri_interval = values.pop("hri_wilson_95")
        matchup_rows = values.pop("matchup_rows")
        values["personal_wilson_95_low"] = personal_interval[0] if personal_interval else None
        values["personal_wilson_95_high"] = personal_interval[1] if personal_interval else None
        values["hri_wilson_95_low"] = hri_interval[0] if hri_interval else None
        values["hri_wilson_95_high"] = hri_interval[1] if hri_interval else None
        values["hri_matchup_rows"] = matchup_rows
        rows.append({**metadata, "scope": "overall", **values})
    for comparison in result.comparisons:
        values = asdict(comparison)
        personal_interval = values.pop("personal_wilson_95")
        hri_interval = values.pop("hri_wilson_95")
        values["personal_wilson_95_low"] = personal_interval[0] if personal_interval else None
        values["personal_wilson_95_high"] = personal_interval[1] if personal_interval else None
        values["hri_wilson_95_low"] = hri_interval[0] if hri_interval else None
        values["hri_wilson_95_high"] = hri_interval[1] if hri_interval else None
        rows.append({**metadata, "scope": "matchup", **values})
    if not rows:
        rows.append({**metadata, "scope": "unavailable"})

    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as output_file:
        writer = csv.DictWriter(
            output_file, fieldnames=HRI_COMPARISON_CSV_FIELDS, extrasaction="ignore"
        )
        writer.writeheader()
        writer.writerows(rows)
    return path