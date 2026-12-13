"""Card catalog loading, searching, and lookup construction."""

import json
import os
import sys
import unicodedata
from pathlib import Path


def get_resource_path(relative_path):
    """Resolve bundled resources for development and PyInstaller builds."""
    base_path = getattr(sys, "_MEIPASS", None)
    if base_path:
        return os.path.join(base_path, relative_path)
    return os.path.join(Path(__file__).resolve().parents[1], relative_path)


def load_cards(path=None):
    """Load card records from a JSON file, preferring the compact catalog."""
    if path is not None:
        paths = [Path(path)]
    else:
        resource_names = ("all_cards_min.json", "all_cards.json")
        if getattr(sys, "_MEIPASS", None):
            paths = [Path(get_resource_path(name)) for name in resource_names]
            paths.extend(Path.cwd() / name for name in resource_names)
        else:
            paths = [Path.cwd() / name for name in resource_names]
            paths.extend(Path(get_resource_path(name)) for name in resource_names)

    for candidate in paths:
        if candidate.is_file():
            with candidate.open("r", encoding="utf-8") as cards_file:
                cards = json.load(cards_file)
            if not isinstance(cards, list):
                raise ValueError(f"Card catalog must contain a JSON list: {candidate}")
            return cards
    return []


class CardCatalog:
    """In-memory card catalog with simple case-insensitive field filtering."""

    def __init__(self, cards):
        self.cards = list(cards)

    @classmethod
    def from_json(cls, path=None):
        return cls(load_cards(path))

    def search(self, query="", card_type=None, set_code=None):
        query = str(query or "").casefold().strip()
        card_type = str(card_type).casefold() if card_type else None
        set_code = str(set_code).casefold() if set_code else None
        matches = []
        for card in self.cards:
            searchable = " ".join(
                str(card.get(field, "") or "")
                for field in ("Name", "Subtitle", "Set", "Number", "Type")
            ).casefold()
            if query and query not in searchable:
                continue
            if card_type and str(card.get("Type", "")).casefold() != card_type:
                continue
            if set_code and str(card.get("Set", "")).casefold() != set_code:
                continue
            matches.append(card)
        return matches


def strip_accents(value):
    return "".join(
        char for char in unicodedata.normalize("NFD", value)
        if unicodedata.category(char) != "Mn"
    )


def build_lookups(cards):
    """Build leader and base maps using the full workflow's first-name policy."""
    leader_lookup = {}
    base_lookup = {}
    for card in cards:
        name = card.get("Name")
        subtitle = card.get("Subtitle")
        card_type = card.get("Type")
        if not name:
            continue
        if card_type == "Leader":
            entry = {
                "aspects": sorted(card.get("Aspects", [])),
                "subtitle": subtitle,
                "set": card.get("Set"),
                "number": card.get("Number"),
            }
            if subtitle:
                key = f"{name} | {subtitle}".lower()
                leader_lookup[key] = entry
                leader_lookup[strip_accents(key)] = entry
            name_key = name.lower()
            name_key_stripped = strip_accents(name_key)
            if name_key not in leader_lookup:
                leader_lookup[name_key] = entry
            if name_key_stripped not in leader_lookup:
                leader_lookup[name_key_stripped] = entry
        elif card_type == "Base":
            aspects = card.get("Aspects", [])
            base_lookup[name] = {
                "aspect": aspects[0] if aspects else None,
                "hp": card.get("HP"),
            }
    return leader_lookup, base_lookup
