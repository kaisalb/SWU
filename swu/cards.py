"""Card catalog loading, searching, and lookup construction."""

import json
import re
import unicodedata

from .analysis.common import identity_key


def matches_card_query(query, searchable):
    query = str(query or "").casefold().strip()
    searchable = str(searchable or "").casefold()
    if not query:
        return True
    if "*" not in query:
        return query in searchable
    pattern = ".*".join(re.escape(part) for part in query.split("*"))
    return re.search(pattern, searchable, flags=re.DOTALL) is not None


def load_cards(database_path=None):
    """Load records from the local SQLite catalog."""
    from .database import load_database_cards

    return load_database_cards(database_path)


def load_card_records(database_path=None):
    """Load all stored database, normalized, and original-source card fields."""
    from .database import load_database_card_records

    return load_database_card_records(database_path)


class CardCatalog:
    """In-memory card catalog with simple case-insensitive field filtering."""

    def __init__(self, cards):
        self.cards = list(cards)

    @classmethod
    def from_database(cls, path=None):
        from .database import load_database_cards

        return cls(load_database_cards(path))

    def search(self, query="", card_type=None, set_code=None):
        query = str(query or "").casefold().strip()
        card_type = str(card_type).casefold() if card_type else None
        set_code = str(set_code).casefold() if set_code else None
        matches = []
        for card in self.cards:
            searchable = json.dumps(card, ensure_ascii=False, sort_keys=True, default=str)
            if not matches_card_query(query, searchable):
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


class IdentityLookup(dict):
    """Dictionary of exact identities with keys that were deliberately left unresolved."""

    def __init__(self):
        super().__init__()
        self.ambiguous_keys = set()


def _add_lookup(lookup, identities, key, identity, value):
    if key in lookup.ambiguous_keys:
        return
    if key not in identities:
        lookup[key] = value
        identities[key] = identity
    elif identities[key] != identity:
        lookup.pop(key, None)
        identities.pop(key, None)
        lookup.ambiguous_keys.add(key)


def build_lookups(cards):
    """Build exact leader and base indexes without guessing colliding names."""
    leader_lookup = IdentityLookup()
    base_lookup = IdentityLookup()
    leader_identities = {}
    base_identities = {}
    for card in cards:
        name = card.get("Name")
        subtitle = card.get("Subtitle")
        card_type = card.get("Type")
        if not name:
            continue
        if card_type == "Leader":
            canonical_name = f"{name} | {subtitle}" if subtitle else str(name)
            aspects = card.get("Aspects") or []
            entry = {
                "aspects": sorted(aspects),
                "subtitle": subtitle,
                "set": card.get("Set"),
                "number": card.get("Number"),
                "canonical_name": canonical_name,
            }
            identity = (identity_key(name), identity_key(subtitle))
            _add_lookup(leader_lookup, leader_identities, identity_key(canonical_name), identity, entry)
            _add_lookup(leader_lookup, leader_identities, identity_key(name), identity, entry)
        elif card_type == "Base":
            aspects = card.get("Aspects") or []
            hp = card.get("HP")
            entry = {
                "aspect": aspects[0] if aspects else None,
                "hp": hp,
                "name": name,
            }
            hp_value = str(hp).strip() if hp is not None else ""
            if hp_value.lower().endswith(" hp"):
                hp_value = hp_value[:-3].strip()
            identity = (identity_key(name), identity_key(hp_value), identity_key(entry["aspect"]))
            _add_lookup(base_lookup, base_identities, identity_key(name), identity, entry)
            if hp_value:
                variant = f"{name} ({hp_value} HP)"
                _add_lookup(base_lookup, base_identities, identity_key(variant), identity, entry)
    return leader_lookup, base_lookup
