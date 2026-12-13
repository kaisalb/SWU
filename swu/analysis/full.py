"""Pandas-backed match processing for the full report workflow."""

import pandas as pd

from .common import format_aspects, get_leader_data, normalize_base


def normalize_leader(name):
    return name.strip()


def process_match_data(selected_files, leader_lookup, base_lookup):
    """Read and normalize CSV files using explicitly supplied card lookups."""
    dataframes = []
    for file_path in selected_files:
        try:
            dataframes.append(pd.read_csv(file_path))
        except Exception as error:
            print(f"Error loading {file_path}: {error}")
    if not dataframes:
        return None

    df = pd.concat(dataframes, ignore_index=True)
    df["LeaderNorm"] = df["OpponentLeader"].apply(normalize_leader)
    df["BaseNorm"] = df["OpponentBase"].apply(normalize_base)
    leader_data = df["LeaderNorm"].apply(lambda name: get_leader_data(name, leader_lookup))
    df["LeaderAspects"] = leader_data.apply(lambda data: data.get("aspects"))
    df["LeaderSubtitle"] = leader_data.apply(lambda data: data.get("subtitle"))
    df["LeaderSet"] = leader_data.apply(lambda data: data.get("set"))
    df["LeaderNumber"] = leader_data.apply(lambda data: data.get("number"))

    def base_data(name):
        entry = base_lookup.get(name, {})
        aspect = entry.get("aspect")
        if aspect:
            return entry
        name_lower = str(name).lower()
        for candidate in ("aggression", "cunning", "vigilance", "command"):
            if candidate in name_lower:
                return {"aspect": candidate.title(), "hp": entry.get("hp")}
        return entry

    normalized_bases = df["BaseNorm"].apply(base_data)
    df["BaseAspect"] = normalized_bases.apply(lambda data: data.get("aspect"))
    df["BaseHP"] = normalized_bases.apply(lambda data: data.get("hp"))
    df["Wins"] = pd.to_numeric(df["Wins"], errors="coerce").fillna(0)
    df["Losses"] = pd.to_numeric(df["Losses"], errors="coerce").fillna(0)
    df["LeaderAspectsStr"] = df["LeaderAspects"].apply(
        lambda aspects: format_aspects(aspects) if isinstance(aspects, list) else "Unknown"
    )

    def combined_aspects(row):
        aspects = row["LeaderAspects"]
        if not isinstance(aspects, list):
            aspects = get_leader_data(row["LeaderNorm"], leader_lookup).get("aspects")
        if not isinstance(aspects, list):
            return str(row["BaseAspect"]) if pd.notna(row["BaseAspect"]) and row["BaseAspect"] else "Unknown"
        combined = [str(aspect) for aspect in aspects if aspect is not None]
        if row["BaseAspect"] and pd.notna(row["BaseAspect"]):
            combined.append(str(row["BaseAspect"]))
        return format_aspects(combined)

    df["DeckAspects"] = df.apply(combined_aspects, axis=1)
    return df