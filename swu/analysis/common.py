"""Shared, lookup-driven analysis helpers."""

import unicodedata


def strip_accents(value):
    return "".join(
        char for char in unicodedata.normalize("NFD", value)
        if unicodedata.category(char) != "Mn"
    )


def get_leader_data(name, leader_lookup):
    if not name:
        return {}
    name_lower = str(name).lower()
    for key in (name_lower, strip_accents(name_lower)):
        data = leader_lookup.get(key)
        if data:
            return data
    if " | " in name_lower:
        base_name = name_lower.split(" | ", 1)[0].strip()
        for key in (base_name, strip_accents(base_name)):
            data = leader_lookup.get(key)
            if data:
                return data
    for key, data in leader_lookup.items():
        if len(key) > 5 and len(name_lower) > 5 and (key in name_lower or name_lower in key):
            return data
    return {}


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
    base_map = {
        "30hp-cunning-base": "Cunning Base",
        "30hp-aggression-base": "Aggression Base",
        "30hp-vigilance-base": "Vigilance Base",
        "30hp-command-base": "Command Base",
        "28hp-cunning-force-base": "Cunning Base",
        "28hp-aggression-force-base": "Aggression Base",
        "28hp-vigilance-force-base": "Vigilance Base",
        "28hp-command-force-base": "Command Base",
        "Aggression Base": "Aggression Base",
        "Cunning Base": "Cunning Base",
        "Vigilance Base": "Vigilance Base",
        "Command Base": "Command Base",
    }
    return base_map.get(name, name.strip())