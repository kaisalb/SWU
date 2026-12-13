import io
import json
import tempfile
from pathlib import Path
import unittest
from unittest.mock import patch
from urllib.error import URLError

from swu.decklists import (
    DecklistError, fetch_decklist, load_deck_file, parse_json_deck, parse_text_deck,
    resolve_decklist, validate_deck_url,
)


URL = "https://swudb.com/deck/example123"
PAYLOAD = {
    "metadata": {"name": "Example", "author": "A"},
    "leader": {"id": "HMW_003", "count": 1},
    "secondleader": {"id": "SOR_002", "count": 1},
    "base": {"id": "HMW_020", "count": 1},
    "deck": [{"id": "JTL_056", "count": 3}],
    "sideboard": [{"id": "JTL_056", "count": 1}],
}
RECORDS = [
    {"Source.id": "HMW_003", "Database.set_code": "HMW", "Database.collector_number": "3",
     "Database.name": "Doctor Hemlock", "Database.subtitle": "Emotion Has No Place Here",
     "Database.card_type": "Leader", "Catalog.Cost": 6, "Catalog.Aspects": ["Vigilance"],
     "Catalog.FrontText": "Leader text"},
    {"Source.id": "HMW_T003", "Database.set_code": "HMW", "Database.collector_number": "3",
     "Database.name": "Beast", "Database.card_type": "Token"},
    {"Source.id": "JTL_056", "Database.set_code": "JTL", "Database.collector_number": "56",
     "Database.name": "Hondo Ohnaka", "Database.subtitle": "Superfluous Swindler",
     "Database.card_type": "Unit", "Catalog.Cost": 4, "Catalog.Aspects": ["Vigilance"]},
]


class DecklistTests(unittest.TestCase):
    def test_json_sections_resolution_and_missing_cards(self):
        deck = resolve_decklist(parse_json_deck(PAYLOAD), records=RECORDS)
        self.assertEqual([card.section for card in deck.cards],
                         ["Leader", "Second leader", "Base", "Main deck", "Sideboard"])
        self.assertEqual(deck.cards[0].name, "Doctor Hemlock")
        self.assertEqual(deck.cards[0].card_id, "HMW_003")
        self.assertEqual(deck.cards[0].text, "Leader text")
        self.assertEqual(deck.cards[1].resolution, "Not in local catalog")
        self.assertEqual(deck.cards[3].count, 3)
        self.assertEqual(deck.cards[4].count, 1)

    def test_text_export_is_name_only_and_ambiguous_names_are_not_guessed(self):
        text = ("Leader\n1 | Doctor Hemlock | Emotion Has No Place Here\n\nBase\n"
                "1 | Great Grass Plains\nMainDeck\n3 | Hondo Ohnaka | Superfluous Swindler\n"
                "Sideboard\n1 | Hondo Ohnaka | Superfluous Swindler\n")
        deck = resolve_decklist(parse_text_deck(text), records=RECORDS)
        self.assertEqual(deck.cards[0].resolution, "Name only; printing unspecified")
        self.assertEqual(deck.cards[0].card_id, "")
        changed = dict(RECORDS[2], **{"Catalog.FrontText": "different"})
        self.assertEqual(resolve_decklist(parse_text_deck(text), records=RECORDS + [changed]).cards[2].resolution,
                         "Ambiguous")

    def test_bad_rows_counts_and_files_are_actionable(self):
        for value in (0, -1, 1.5, True, "3"):
            payload = dict(PAYLOAD, deck=[{"id": "JTL_056", "count": value}])
            with self.subTest(value=value), self.assertRaises(DecklistError):
                parse_json_deck(payload)
        with self.assertRaisesRegex(DecklistError, "count"):
            parse_json_deck(dict(PAYLOAD, deck=[{"id": "JTL_056"}]))
        with self.assertRaisesRegex(DecklistError, "Line 2"):
            parse_text_deck("MainDeck\nthree | Unit")
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "deck.txt"
            path.write_text("MainDeck\n2 | Unit\n", encoding="utf-8-sig")
            self.assertEqual(load_deck_file(path).cards[0].count, 2)
            path.write_bytes(b"\xff")
            with self.assertRaisesRegex(DecklistError, "UTF-8"):
                load_deck_file(path)

    def test_links_reject_unsafe_hosts_and_credentials(self):
        self.assertEqual(validate_deck_url(URL), URL)
        self.assertEqual(validate_deck_url("https://swudb.com/deck/view/abc"), "https://swudb.com/deck/view/abc")
        for url in ("http://swudb.com/deck/id", "https://swudb.com.evil.test/deck/id",
                    "https://user@swudb.com/deck/id", "https://swudb.com/deck/id?token=x",
                    "https://swudb.com:443/deck/id", "https://swudb.com/notdeck/id"):
            with self.subTest(url=url), self.assertRaises(DecklistError):
                validate_deck_url(url)

    def test_mocked_decoder_response_and_network_failure(self):
        data = json.dumps({"deck": PAYLOAD}).encode()
        opener = unittest.mock.MagicMock()
        opener.open.return_value.__enter__.return_value = io.BytesIO(data)
        with patch("swu.decklists.make_deck_qr", return_value=b"png"), patch(
            "swu.decklists.build_opener", return_value=opener
        ):
            deck = fetch_decklist(URL)
            self.assertEqual(deck.name, "Example")
            self.assertEqual(deck.cards[1].section, "Second leader")
            request = opener.open.call_args.args[0]
            self.assertEqual(request.full_url, "https://api.swuapi.com/qr/decode")
            self.assertIn(b'name="image"', request.data)
            opener.open.side_effect = URLError("offline")
            with self.assertRaisesRegex(DecklistError, "offline"):
                fetch_decklist(URL)

    def test_decoder_rejects_malformed_and_oversized_responses(self):
        opener = unittest.mock.MagicMock()
        with patch("swu.decklists.make_deck_qr", return_value=b"png"), patch(
            "swu.decklists.build_opener", return_value=opener
        ), patch("swu.decklists.MAX_DECK_BYTES", 40):
            opener.open.return_value.__enter__.return_value = io.BytesIO(b"{" )
            with self.assertRaisesRegex(DecklistError, "JSON"):
                fetch_decklist(URL)
            opener.open.return_value.__enter__.return_value = io.BytesIO(b"x" * 41)
            with self.assertRaisesRegex(DecklistError, "size limit"):
                fetch_decklist(URL)
            opener.open.return_value.__enter__.return_value = io.BytesIO(b'{}')
            with self.assertRaisesRegex(DecklistError, "invalid deck response"):
                fetch_decklist(URL)


if __name__ == "__main__":
    unittest.main()