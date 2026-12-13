"""Workbook-to-card-catalog conversion."""

import json
import re
from pathlib import Path

import pandas as pd


SHEET_MAP = {
    "1  - Spark of Rebellion": "SOR",
    "2 - Shadows of the Galaxy": "SHD",
    "3 - Twilight of the Republic": "TWI",
    "4 - Jump to Lightspeed": "JTL",
    "5 - Legends of the Force": "LOF",
    "6 - Secrets of Power": "SEC",
    "7 - A Lawless Time": "LAW",
    "Promos": "PRM",
}


def normalize_card_number(num):
    if not num:
        return "000"
    num_str = str(num).split(".")[0]
    return num_str.zfill(3)


def extract_subtitle(name, row=None):
    if " | " in name:
        parts = name.split(" | ", 1)
        return parts[0].strip(), parts[1].strip()
    if " - " in name:
        parts = name.split(" - ", 1)
        return parts[0].strip(), parts[1].strip()
    if row is not None:
        subtitle_val = str(row.get("Subtitle", "")).strip()
        if subtitle_val and subtitle_val.lower() != "nan":
            return name.strip(), subtitle_val
    return name.strip(), None


def infer_alignment(traits, card_name=""):
    hero_traits = ["REBEL", "REPUBLIC", "RESISTANCE", "JEDI", "NABOO", "NEW REPUBLIC"]
    villain_traits = ["IMPERIAL", "SEPARATIST", "FIRST ORDER", "SITH", "BOUNTY HUNTER", "UNDERWORLD", "TROOPER", "INQUISITOR"]
    for trait in traits:
        if any(hint in trait.upper() for hint in hero_traits):
            return "Heroism"
        if any(hint in trait.upper() for hint in villain_traits):
            return "Villainy"
    return None


def process_set(xl, sheet_name, set_code, subtitle_lookup=None):
    print(f"Processing set: {sheet_name} ({set_code})")
    df = pd.read_excel(xl, sheet_name=sheet_name, header=None)
    header_row_idx = None
    for index, row in df.iterrows():
        if any(str(cell).strip() == "Card #" for cell in row):
            header_row_idx = index
            break
    if header_row_idx is None:
        print(f"Warning: Could not find header row in {sheet_name}")
        return []

    header_row_info = [str(header) for header in df.iloc[header_row_idx].tolist()]
    aspect_idx = -1
    card_name_idx = -1
    for index, header in enumerate(header_row_info):
        if "Aspect(s)" in header:
            aspect_idx = index
        if "Card Name" in header:
            card_name_idx = index

    df.columns = header_row_info
    df = df.iloc[header_row_idx + 1:].reset_index(drop=True)
    processed_cards = []
    for _, row in df.iterrows():
        card_num = normalize_card_number(row.get("Card #"))
        if not card_num or card_num == "000":
            continue
        full_name = str(row.get("Card Name", "")).strip()
        if isinstance(full_name, pd.Series):
            full_name = str(full_name.iloc[0]).strip()
        if not full_name or full_name == "nan":
            continue

        name, subtitle = extract_subtitle(full_name, row)
        type_str = str(row.get("Type(s)", "")).strip()
        final_type = "Unit"
        if "Leader" in type_str:
            final_type = "Leader"
        elif "Base" in type_str:
            final_type = "Base"
        elif "Upgrade" in type_str:
            final_type = "Upgrade"
        elif "Event" in type_str:
            final_type = "Event"
        if final_type == "Leader" and subtitle_lookup:
            subtitle = subtitle_lookup.get(f"{set_code}_{card_num}", subtitle)

        traits_val = str(row.get("Trait(s)", "")).strip()
        traits = [trait.strip().upper() for trait in re.split(r"[,/]", traits_val) if trait.strip()]
        raw_aspects = []
        if aspect_idx != -1:
            limit = card_name_idx if card_name_idx != -1 else aspect_idx + 3
            for index in range(aspect_idx, limit):
                if index >= len(row):
                    break
                value = str(row.iloc[index]).strip()
                if value and value.lower() != "nan":
                    for aspect in (part.strip().title() for part in value.split(",")):
                        if aspect and aspect.lower() != name.lower():
                            raw_aspects.append(aspect)
        aspects = sorted(set(raw_aspects))
        if final_type in ("Leader", "Base") and not any(
            aspect in ("Heroism", "Villainy") for aspect in aspects
        ):
            alignment = infer_alignment(traits, name)
            if alignment:
                aspects.append(alignment)

        arena_val = str(row.get("Arena", "")).strip()
        arenas = [arena_val.title()] if arena_val and arena_val != "nan" else []
        cost = str(row.get("Cost", "")).split(".")[0]
        power = str(row.get("Power", "")).split(".")[0]
        hp = str(row.get("HP", "")).split(".")[0]
        processed_cards.append({
            "Set": set_code,
            "Number": card_num,
            "Name": name,
            "Subtitle": subtitle,
            "Type": final_type,
            "Aspects": sorted(aspects),
            "Traits": traits,
            "Arenas": arenas,
            "Cost": cost if cost != "nan" else None,
            "Power": power if power != "nan" else "-",
            "HP": hp if hp != "nan" else "-",
            "FrontText": str(row.get("Ability", "-")),
            "Rarity": str(row.get("Rarity", None)),
            "Unique": final_type in ("Leader", "Base") or "Unique" in str(row.get("Unique", "")),
            "VariantType": "Normal",
        })
    return processed_cards


def convert_workbook(excel_file="all_sets.xlsx", output_file="all_cards.json",
                     subtitles_file="leader_subtitles.json", sheet_map=None):
    """Convert available workbook sheets and write their card records to JSON."""
    excel_path = Path(excel_file)
    if not excel_path.is_file():
        print(f"Error: {excel_file} not found.")
        return []

    with pd.ExcelFile(excel_path) as workbook:
        subtitles_path = Path(subtitles_file) if subtitles_file is not None else None
        subtitle_lookup = {}
        if subtitles_path and subtitles_path.is_file():
            with subtitles_path.open("r", encoding="utf-8") as subtitle_file:
                subtitle_lookup = json.load(subtitle_file)

        all_cards = []
        for sheet_name, set_code in (SHEET_MAP if sheet_map is None else sheet_map).items():
            if sheet_name in workbook.sheet_names:
                all_cards.extend(process_set(workbook, sheet_name, set_code, subtitle_lookup))
            else:
                print(f"Warning: Sheet {sheet_name} not found in Excel file.")

    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8") as output:
        json.dump(all_cards, output, indent=2)
    print(f"Successfully processed {len(all_cards)} cards and updated {output_file}")
    return all_cards