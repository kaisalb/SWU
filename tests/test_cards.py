import json
import tempfile
import unittest
from pathlib import Path

from swu.cards import CardCatalog, build_lookups, load_cards


class CardCatalogTests(unittest.TestCase):
    def setUp(self):
        self.cards = [
            {"Name": "Darth Vader", "Subtitle": "Dark Lord", "Type": "Leader", "Set": "SOR", "Number": "005"},
            {"Name": "Vader's Lightsaber", "Type": "Upgrade", "Set": "SHD", "Number": "120"},
        ]

    def test_search_filters_query_type_and_set_case_insensitively(self):
        catalog = CardCatalog(self.cards)
        self.assertEqual(catalog.search("DARK LORD", card_type="leader", set_code="sor"), [self.cards[0]])
        self.assertEqual(catalog.search("vader", card_type="Upgrade"), [self.cards[1]])
        self.assertEqual(catalog.search("missing"), [])

    def test_load_cards_reads_explicit_json_path(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "cards.json"
            path.write_text(json.dumps(self.cards), encoding="utf-8")
            self.assertEqual(load_cards(path), self.cards)
            self.assertEqual(CardCatalog.from_json(path).search("005"), [self.cards[0]])

    def test_duplicate_leader_names_keep_first_entry_and_subtitle_lookups(self):
        cards = [
            {"Name": "Han Solo", "Subtitle": "Leader One", "Type": "Leader", "Aspects": ["Heroism"]},
            {"Name": "Han Solo", "Subtitle": "Leader Two", "Type": "Leader", "Aspects": ["Villainy"]},
        ]
        leader_lookup, _ = build_lookups(cards)
        self.assertEqual(leader_lookup["han solo"]["subtitle"], "Leader One")
        self.assertEqual(leader_lookup["han solo | leader one"]["subtitle"], "Leader One")
        self.assertEqual(leader_lookup["han solo | leader two"]["subtitle"], "Leader Two")


if __name__ == "__main__":
    unittest.main()