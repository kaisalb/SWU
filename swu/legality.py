"""Offline, editable card legality reference data and catalog annotations."""

from copy import deepcopy
from datetime import date
import re

from .analysis.common import identity_key


FORMAT_LABELS = {
    "premier": "Premier",
    "twin_suns": "Twin Suns",
    "eternal": "Eternal",
}

OFFICIAL_SOURCES = (
    "https://starwarsunlimited.com/articles/eternally-unlimited",
    "https://starwarsunlimited.com/articles/unlimited-icons",
    "https://starwarsunlimited.com/articles/premier-format-update-november-2026",
    "https://starwarsunlimited.com/articles/eternal-format-update-april-2026",
    "https://starwarsunlimited.com/articles/eternal-format-update-november-2026",
    "https://starwarsunlimited.com/articles/twin-suns-101",
    "https://starwarsunlimited.com/articles/made-for-multiplayer",
    "https://starwarsunlimited.com/articles/updates-and-rotations",
)

DEFAULT_LEGALITY_RULES = {
    "reviewed_at": "2026-12-13",
    "premier_legal_sets": ["JTL", "LOF", "SEC", "LAW", "ASH", "HMW", "IC27"],
    "suspended": {
        "premier": [
            "Chimaera | A Frightening Reality",
            "Koska Reeves | Warrior of Mandalore",
            "Neel | The Cutest Boy",
            "Aggressive Negotiations",
        ],
        "twin_suns": [],
        "eternal": ["Data Vault"],
    },
    "sources": list(OFFICIAL_SOURCES),
}


def card_identity_key(name, subtitle=None):
    """Return a conservative, accent-insensitive name/subtitle identity."""
    name_key = identity_key(name)
    subtitle_key = identity_key(subtitle)
    return (name_key, subtitle_key)


def parse_identity(value):
    name, separator, subtitle = str(value or "").partition("|")
    name = name.strip()
    subtitle = subtitle.strip() if separator else ""
    if not name:
        raise ValueError("Suspended card entries need a card name")
    return name, subtitle or None


def normalize_legality_rules(rules=None):
    """Return usable rules, falling back safely for missing or stale preferences."""
    defaults = deepcopy(DEFAULT_LEGALITY_RULES)
    if not isinstance(rules, dict):
        return defaults

    reviewed_at = rules.get("reviewed_at")
    try:
        date.fromisoformat(str(reviewed_at))
    except (TypeError, ValueError):
        reviewed_at = defaults["reviewed_at"]
    defaults["reviewed_at"] = str(reviewed_at)

    legal_sets = rules.get("premier_legal_sets")
    if isinstance(legal_sets, list) and all(isinstance(code, str) for code in legal_sets):
        defaults["premier_legal_sets"] = sorted(
            {code.strip().upper() for code in legal_sets if code.strip()}
        )

    suspended = rules.get("suspended")
    if isinstance(suspended, dict):
        for format_key in FORMAT_LABELS:
            entries = suspended.get(format_key)
            if isinstance(entries, list) and all(isinstance(item, str) for item in entries):
                try:
                    defaults["suspended"][format_key] = _clean_identities(entries)
                except ValueError:
                    continue

    sources = rules.get("sources")
    if isinstance(sources, list) and all(isinstance(item, str) for item in sources):
        defaults["sources"] = [item.strip() for item in sources if item.strip()]
    return defaults


def build_legality_rules(reviewed_at, premier_legal_sets, suspended_by_format):
    """Validate and normalize values entered in the catalog legality editor."""
    reviewed_at = str(reviewed_at or "").strip()
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", reviewed_at):
        raise ValueError("Reviewed date must use YYYY-MM-DD format")
    try:
        date.fromisoformat(reviewed_at)
    except ValueError:
        raise ValueError("Reviewed date must use YYYY-MM-DD format") from None

    if isinstance(premier_legal_sets, str):
        set_codes = [item.strip().upper() for item in premier_legal_sets.replace(",", "\n").splitlines()]
    else:
        set_codes = [str(item).strip().upper() for item in premier_legal_sets]
    set_codes = sorted({code for code in set_codes if code})
    if any(not code.replace("-", "").isalnum() for code in set_codes):
        raise ValueError("Premier set codes must contain only letters, numbers, or hyphens")

    suspended = {}
    for format_key in FORMAT_LABELS:
        entries = suspended_by_format.get(format_key, ())
        if isinstance(entries, str):
            entries = entries.splitlines()
        suspended[format_key] = _clean_identities(entries)
    return {
        "reviewed_at": reviewed_at,
        "premier_legal_sets": set_codes,
        "suspended": suspended,
        "sources": list(OFFICIAL_SOURCES),
    }


def _clean_identities(entries):
    cleaned = []
    seen = set()
    for entry in entries:
        if not str(entry).strip():
            continue
        name, subtitle = parse_identity(entry)
        canonical = f"{name} | {subtitle}" if subtitle else name
        key = card_identity_key(name, subtitle)
        if key not in seen:
            cleaned.append(canonical)
            seen.add(key)
    return cleaned


def _record_identity(card):
    name = card.get("Database.name") or card.get("Catalog.Name") or card.get("Source.name")
    subtitle = (
        card.get("Database.subtitle")
        or card.get("Catalog.Subtitle")
        or card.get("Source.subtitle")
    )
    if not name:
        return None
    return card_identity_key(name, subtitle)


def _record_set_codes(card):
    value = (
        card.get("Database.set_code")
        or card.get("Catalog.Set")
        or card.get("Source.setCode")
        or card.get("Source.set_code")
    )
    if isinstance(value, (tuple, list, set)):
        values = value
    elif value is None or value == "":
        values = ()
    else:
        values = (value,)
    return {str(item).strip().upper() for item in values if str(item).strip()}


def _suspended_keys(entries):
    result = set()
    for entry in entries:
        name, subtitle = parse_identity(entry)
        result.add(card_identity_key(name, subtitle))
    return result


def annotate_legality(cards, rules=None):
    """Copy catalog rows with format status fields; unknown source data stays unknown."""
    rules = normalize_legality_rules(rules)
    records = [dict(card) for card in cards]
    premier_sets = set(rules["premier_legal_sets"])
    premier_reprints = {
        identity
        for card in records
        if (identity := _record_identity(card)) is not None
        and _record_set_codes(card).intersection(premier_sets)
    }
    suspensions = {
        format_key: _suspended_keys(entries)
        for format_key, entries in rules["suspended"].items()
    }

    for card in records:
        identity = _record_identity(card)
        set_codes = _record_set_codes(card)
        if identity is None:
            statuses = {format_key: "Unknown" for format_key in FORMAT_LABELS}
        else:
            statuses = {}
            for format_key in FORMAT_LABELS:
                if identity in suspensions[format_key]:
                    statuses[format_key] = "Suspended"
                elif not set_codes:
                    statuses[format_key] = "Unknown"
                elif format_key == "premier":
                    if not premier_sets:
                        statuses[format_key] = "Unknown"
                    elif identity in premier_reprints:
                        statuses[format_key] = "Legal"
                    else:
                        statuses[format_key] = "Outside Premier set pool"
                else:
                    statuses[format_key] = "Legal"
        for format_key, label in FORMAT_LABELS.items():
            card[f"Legality.{label}"] = statuses[format_key]
    return records