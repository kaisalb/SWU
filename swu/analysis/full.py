"""Pandas-backed match processing for the full report workflow."""

import pandas as pd

from .common import format_aspects, get_base_data, get_leader_data
from .imports import parse_karabast_csv


def normalize_leader(name):
    return name.strip()


def process_match_data(selected_files, leader_lookup, base_lookup, confirm_disjoint=False):
    """Read validated opponent-stat CSVs, requiring explicit consent to combine files."""
    if len(selected_files) > 1 and confirm_disjoint is not True:
        raise ValueError(
            "Multiple snapshots may overlap. Set confirm_disjoint=True only after confirming "
            "the selected exports contain disjoint results."
        )
    records = []
    for file_path in selected_files:
        imported = parse_karabast_csv(
            file_path,
            leader_lookup=leader_lookup,
            base_lookup=base_lookup,
        )
        for opponent in imported.rows:
            leader = opponent.normalized_leader or opponent.opponent_leader.strip()
            leader_data = get_leader_data(leader, leader_lookup)
            base_data = get_base_data(opponent.normalized_base, base_lookup)
            leader_aspects = (
                list(opponent.leader_aspects) if opponent.leader_status == "matched" else None
            )
            record = dict(opponent.raw_fields)
            record.update({
                "OpponentLeader": opponent.opponent_leader,
                "OpponentBase": opponent.opponent_base,
                "Wins": opponent.wins,
                "Losses": opponent.losses,
                "LeaderNorm": leader,
                "BaseNorm": opponent.normalized_base,
                "LeaderAspects": leader_aspects,
                "LeaderSubtitle": leader_data.get("subtitle"),
                "LeaderSet": leader_data.get("set"),
                "LeaderNumber": leader_data.get("number"),
                "BaseAspect": base_data.get("aspect"),
                "BaseHP": base_data.get("hp"),
                "LeaderAspectsStr": (
                    format_aspects(leader_aspects) if leader_aspects is not None else "Unknown"
                ),
            })
            if leader_aspects is None:
                deck_aspects = str(record["BaseAspect"]) if record["BaseAspect"] else "Unknown"
            else:
                combined_aspects = list(leader_aspects)
                if record["BaseAspect"]:
                    combined_aspects.append(str(record["BaseAspect"]))
                deck_aspects = format_aspects(combined_aspects)
            record["DeckAspects"] = deck_aspects
            records.append(record)
    if not records:
        return None
    return pd.DataFrame(records)