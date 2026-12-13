import sqlite3
import tempfile
import unittest
from pathlib import Path

from swu.analysis.common import resolve_leader
from swu.cards import CardCatalog, build_lookups, load_cards
from swu.database import import_export


class CardCatalogTests(unittest.TestCase):
    def setUp(self):
        self.cards = [
            {
                "Name": "Darth Vader", "Subtitle": "Dark Lord", "Type": "Leader",
                "Set": "SOR", "Number": "005", "text": "Deal 3 damage to an enemy unit.",
                "backText": "You may play a card.",
            },
            {"Name": "Vader's Lightsaber", "Type": "Upgrade", "Set": "SHD", "Number": "120"},
        ]

    def test_search_filters_query_type_and_set_case_insensitively(self):
        catalog = CardCatalog(self.cards)
        self.assertEqual(catalog.search("DARK LORD", card_type="leader", set_code="sor"), [self.cards[0]])
        self.assertEqual(catalog.search("vader", card_type="Upgrade"), [self.cards[1]])
        self.assertEqual(catalog.search("missing"), [])
        self.assertEqual(catalog.search("*deal*damage*"), [self.cards[0]])
        self.assertEqual(catalog.search("*play a card*"), [self.cards[0]])
        self.assertEqual(catalog.search("damage*enemy*unit"), [self.cards[0]])

    def test_load_cards_reads_only_sqlite_catalogs(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "cards.sqlite3"
            import_export({
                "cards": [
                    {
                        "uuid": "vader-printing", "name": "Darth Vader", "subtitle": "Dark Lord",
                        "type": "Leader", "setCode": "SOR", "cardNumber": "005",
                    },
                    {
                        "uuid": "lightsaber-printing", "name": "Vader's Lightsaber",
                        "type": "Upgrade", "setCode": "SHD", "cardNumber": "120",
                    },
                ],
                "sets": [],
                "meta": {"totalCards": 2, "totalSets": 0},
            }, path)
            self.assertEqual(load_cards(path)[0]["Name"], self.cards[0]["Name"])
            self.assertEqual(CardCatalog.from_database(path).search("005"), [load_cards(path)[0]])

            json_path = Path(temp_dir) / "cards.json"
            json_path.write_text("[]", encoding="utf-8")
            with self.assertRaises(sqlite3.DatabaseError):
                load_cards(json_path)

    def test_duplicate_leader_names_are_ambiguous_but_subtitle_lookups_are_exact(self):
        cards = [
            {"Name": "Han Solo", "Subtitle": "Leader One", "Type": "Leader", "Aspects": ["Heroism"]},
            {"Name": "Han Solo", "Subtitle": "Leader Two", "Type": "Leader", "Aspects": ["Villainy"]},
        ]
        leader_lookup, _ = build_lookups(cards)
        self.assertEqual(leader_lookup["han solo | leader one"]["subtitle"], "Leader One")
        self.assertEqual(leader_lookup["han solo | leader two"]["subtitle"], "Leader Two")
        self.assertEqual(resolve_leader("Han Solo", leader_lookup).status, "ambiguous")
        self.assertEqual(resolve_leader("Han Solo | Leader Two", leader_lookup).status, "matched")


if __name__ == "__main__":
    unittest.main()