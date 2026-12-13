import json
import importlib.util
import tempfile
import unittest
from pathlib import Path

HAS_WORKBOOK_DEPENDENCIES = all(
    importlib.util.find_spec(dependency) is not None
    for dependency in ("pandas", "openpyxl")
)
if HAS_WORKBOOK_DEPENDENCIES:
    import pandas as pd
    from swu.card_import import convert_workbook


@unittest.skipUnless(HAS_WORKBOOK_DEPENDENCIES, "pandas and openpyxl are required for workbook conversion")
class WorkbookImportTests(unittest.TestCase):
    def test_subtitle_override_and_missing_optional_sheet(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            workbook_path = root / "sets.xlsx"
            output_path = root / "generated" / "cards.json"
            subtitles_path = root / "subtitles.json"
            subtitles_path.write_text(json.dumps({"TST_001": "Determined Warrior"}), encoding="utf-8")

            columns = [
                "Card #", "Aspect(s)", "Alignment", "Card Name", "Type(s)",
                "Trait(s)", "Arena", "Cost", "Power", "HP", "Ability", "Rarity", "Unique",
            ]
            row = [1, "Vigilance", "Heroism", "Ahsoka Tano", "Leader", "Jedi", "Ground", 6, 4, 7, "", "Rare", "Yes"]
            with pd.ExcelWriter(workbook_path) as writer:
                pd.DataFrame([columns, row]).to_excel(writer, sheet_name="Test Set", header=False, index=False)

            cards = convert_workbook(
                workbook_path,
                output_path,
                subtitles_path,
                sheet_map={"Test Set": "TST", "Optional Set": "OPT"},
            )

            self.assertEqual(len(cards), 1)
            self.assertEqual(cards[0]["Number"], "001")
            self.assertEqual(cards[0]["Subtitle"], "Determined Warrior")
            self.assertEqual(cards[0]["Aspects"], ["Heroism", "Vigilance"])
            self.assertEqual(json.loads(output_path.read_text(encoding="utf-8")), cards)


if __name__ == "__main__":
    unittest.main()