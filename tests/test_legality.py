import unittest

from swu.legality import (
    DEFAULT_LEGALITY_RULES,
    annotate_legality,
    build_legality_rules,
    normalize_legality_rules,
)


class CardLegalityTests(unittest.TestCase):
    def test_default_suspensions_and_reprint_legality_are_format_specific(self):
        cards = [
            {
                "Database.name": "Old Unit", "Database.subtitle": "Field Operative",
                "Database.set_code": "SOR",
            },
            {
                "Database.name": "Old Unit", "Database.subtitle": "Field Operative",
                "Database.set_code": "JTL",
            },
            {
                "Database.name": "Data Vault", "Database.subtitle": None,
                "Database.set_code": "JTL",
            },
            {
                "Database.name": "Chimaera", "Database.subtitle": "Other Printing",
                "Database.set_code": "ASH",
            },
            {"Database.name": "Unknown", "Database.subtitle": None},
        ]

        result = annotate_legality(cards)

        self.assertEqual(result[0]["Legality.Premier"], "Legal")
        self.assertEqual(result[0]["Legality.Twin Suns"], "Legal")
        self.assertEqual(result[0]["Legality.Eternal"], "Legal")
        self.assertEqual(result[2]["Legality.Premier"], "Legal")
        self.assertEqual(result[2]["Legality.Eternal"], "Suspended")
        self.assertEqual(result[3]["Legality.Premier"], "Legal")
        self.assertEqual(result[3]["Legality.Twin Suns"], "Legal")
        self.assertEqual(result[4]["Legality.Premier"], "Unknown")
        self.assertEqual(result[4]["Legality.Twin Suns"], "Unknown")

    def test_premier_rotation_and_suspensions_are_not_conflated(self):
        cards = [
            {"Database.name": "Rotated Card", "Database.set_code": "SOR"},
            {
                "Database.name": "Chimaera", "Database.subtitle": "A Frightening Reality",
                "Database.set_code": "ASH",
            },
            {
                "Database.name": "Neel", "Database.subtitle": "The Cutest Boy",
                "Database.set_code": "ASH",
            },
            {"Database.name": "Aggressive Negotiations", "Database.set_code": "SEC"},
        ]

        result = annotate_legality(cards)

        self.assertEqual(result[0]["Legality.Premier"], "Outside Premier set pool")
        self.assertEqual(result[0]["Legality.Twin Suns"], "Legal")
        self.assertEqual(result[1]["Legality.Premier"], "Suspended")
        self.assertEqual(result[2]["Legality.Premier"], "Suspended")
        self.assertEqual(result[3]["Legality.Premier"], "Suspended")

    def test_custom_rules_are_validated_and_persist_as_normalized_values(self):
        rules = build_legality_rules(
            "2026-12-13",
            "xyz\nABC\nXYZ",
            {
                "premier": "Example Card | New Subtitle\nExample Card | New Subtitle",
                "twin_suns": "",
                "eternal": "Another Card",
            },
        )

        self.assertEqual(rules["premier_legal_sets"], ["ABC", "XYZ"])
        self.assertEqual(rules["suspended"]["premier"], ["Example Card | New Subtitle"])
        self.assertEqual(rules["suspended"]["twin_suns"], [])
        self.assertEqual(
            normalize_legality_rules(rules)["suspended"]["eternal"], ["Another Card"]
        )
        self.assertEqual(DEFAULT_LEGALITY_RULES["reviewed_at"], "2026-12-13")

        with self.assertRaisesRegex(ValueError, "YYYY-MM-DD"):
            build_legality_rules("yesterday", "JTL", {})
        with self.assertRaisesRegex(ValueError, "set codes"):
            build_legality_rules("2026-12-13", "bad code", {})
        with self.assertRaisesRegex(ValueError, "card name"):
            build_legality_rules("2026-12-13", "JTL", {"premier": "| Missing name"})


if __name__ == "__main__":
    unittest.main()