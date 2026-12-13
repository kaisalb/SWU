"""Shared, lookup-driven analysis helpers."""

from dataclasses import dataclass
import re
import unicodedata


def strip_accents(value):
    return "".join(
        char for char in unicodedata.normalize("NFD", value)
        if unicodedata.category(char) != "Mn"
    )


def identity_key(value):
    text = " ".join(str(value or "").strip().split())
    if "|" in text:
        text = " | ".join(part.strip() for part in text.split("|"))
    return strip_accents(text.casefold())


@dataclass(frozen=True)
class LeaderResolution:
    status: str
    normalized_name: str = None
    data: dict = None


def resolve_leader(name, leader_lookup):
    """Resolve only exact, unambiguous leader identities from the catalog."""
    if not name or not str(name).strip():
        return LeaderResolution("unknown")
    key = identity_key(name)
    if key in getattr(leader_lookup, "ambiguous_keys", ()):
        return LeaderResolution("ambiguous")
    data = leader_lookup.get(key)
    if not data:
        return LeaderResolution("unknown")
    return LeaderResolution("matched", data.get("canonical_name", str(name).strip()), data)


def get_leader_data(name, leader_lookup):
    resolution = resolve_leader(name, leader_lookup)
    return resolution.data or {}


def format_aspects(aspects):
    if not isinstance(aspects, list) or not aspects:
        return ""
    priority = {
        "Vigilance": 0, "Command": 1, "Aggression": 2, "Cunning": 3,
        "Heroism": 4, "Villainy": 5, "Neutral": 6,
    }
    cleaned = {str(aspect).strip().title() for aspect in aspects if aspect is not None}
    return ", ".join(sorted(cleaned, key=lambda aspect: (priority.get(aspect, 99), aspect)))


def normalize_base(name):
    if not name or not isinstance(name, str):
        return name
    descriptor = name.strip()
    match = re.fullmatch(r"(\d+)\s*hp[-_\s]+(.+?)[-_\s]+base", descriptor, re.IGNORECASE)
    if not match:
        return descriptor
    hp, base_name = match.groups()
    display_name = " ".join(part.title() for part in re.split(r"[-_\s]+", base_name) if part)
    return f"{display_name} Base ({hp} HP)"


def get_base_data(name, base_lookup):
    """Resolve an exact base name or an explicitly HP-qualified export descriptor."""
    if not name:
        return {}
    normalized = normalize_base(str(name))
    key = identity_key(normalized)
    if key in getattr(base_lookup, "ambiguous_keys", ()):
        return {}
    data = base_lookup.get(key)
    if data:
        return data

    match = re.fullmatch(r"(.+?) Base \((\d+) HP\)", normalized, re.IGNORECASE)
    if not match:
        return {}
    base_name, hp = match.groups()
    aspect_names = {
        "vigilance": "Vigilance",
        "vigilance force": "Vigilance",
        "command": "Command",
        "command force": "Command",
        "aggression": "Aggression",
        "aggression force": "Aggression",
        "cunning": "Cunning",
        "cunning force": "Cunning",
    }
    aspect = aspect_names.get(base_name.casefold())
    return {"aspect": aspect, "hp": hp} if aspect else {}