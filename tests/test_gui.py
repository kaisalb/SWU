import csv
from datetime import datetime
import importlib
import io
import json
import sqlite3
import struct
import tempfile
import threading
import time
import tkinter as tk
from tkinter import ttk
import unittest
import zlib
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from swu.analysis.meta import (
    CARD_REQUIRED_COLUMNS,
    MATCHUP_REQUIRED_COLUMNS,
    META_REQUIRED_COLUMNS,
    import_hri_csv,
)
from swu.analysis.storage import import_karabast, set_snapshot_outcome_unit
from swu.database import import_export
from swu.decklists import DeckCard, Decklist
import swu.gui as gui


class TkImportSafetyTests(unittest.TestCase):
    def test_import_does_not_create_a_tk_root(self):
        with patch("tkinter.Tk") as root_constructor:
            importlib.reload(gui)
            root_constructor.assert_not_called()

    def test_main_maximizes_root_and_unsupported_zoom_uses_screen_geometry(self):
        class FakeWindow:
            def __init__(self, fail_zoom=False):
                self.fail_zoom = fail_zoom
                self.window_state = "normal"
                self.geometry_value = None
                self.mainloop_called = False

            def state(self, value=None):
                if value is not None:
                    if self.fail_zoom:
                        raise tk.TclError("zoom state is unsupported")
                    self.window_state = value
                return self.window_state

            def winfo_screenwidth(self):
                return 1920

            def winfo_screenheight(self):
                return 1080

            def geometry(self, value):
                self.geometry_value = value

            def mainloop(self):
                self.mainloop_called = True

        root = FakeWindow()
        with patch.object(gui.tk, "Tk", return_value=root), patch.object(
            gui, "SWUAnalysisApp"
        ), patch.object(gui, "maximize_window", wraps=gui.maximize_window) as maximize:
            gui.main()
        maximize.assert_called_once_with(root)
        self.assertEqual(root.window_state, "zoomed")
        self.assertIsNone(root.geometry_value)
        self.assertTrue(root.mainloop_called)

        fallback = FakeWindow(fail_zoom=True)
        self.assertFalse(gui.maximize_window(fallback))
        self.assertEqual(fallback.geometry_value, "1920x1080+0+0")


class SWUAnalysisGuiTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.directory = Path(self.temp_dir.name)
        self.analysis_path = self.directory / "analysis.sqlite3"
        self.card_path = self.directory / "card_catalog.sqlite3"
        self.personal_csv = self.directory / "personal.csv"
        try:
            self.root = tk.Tk()
            self.root.withdraw()
        except tk.TclError as error:
            self.temp_dir.cleanup()
            raise unittest.SkipTest(f"Tk display is unavailable: {error}") from error
        self.app = gui.SWUAnalysisApp(
            self.root,
            analysis_database_path=self.analysis_path,
            card_database_path=self.card_path,
        )

    def tearDown(self):
        try:
            self.app.close()
        except (AttributeError, tk.TclError):
            pass
        self.temp_dir.cleanup()

    def _wait_for_idle(self, timeout=10):
        deadline = time.monotonic() + timeout
        while self.app._busy and time.monotonic() < deadline:
            self.root.update()
            time.sleep(0.01)
        self.root.update()
        self.assertFalse(
            self.app._busy,
            f"background action did not finish in time; active={self.app._active_operations}; "
            f"status={self.app.status_var.get()}",
        )

    def _write_personal_csv(self, path=None):
        path = path or self.personal_csv
        path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses,WinPercent\n"
            "Luke Skywalker | Jedi Knight,Cunning Base,3,1,75\n"
            "Leia Organa | Alliance General,Command Base,2,2,50\n",
            encoding="utf-8-sig",
        )
        return path

    def _make_snapshot_match_source(self, snapshot_id=None):
        snapshot_id = snapshot_id or self.app._selected_snapshot_id
        connection = sqlite3.connect(self.analysis_path)
        try:
            connection.execute(
                "UPDATE snapshots SET source_name = 'Synthetic match source' WHERE snapshot_id = ?",
                (snapshot_id,),
            )
            connection.commit()
        finally:
            connection.close()
        set_snapshot_outcome_unit(snapshot_id, "match", self.analysis_path)
        self.app.refresh_snapshots()
        self.app.select_snapshot(snapshot_id)

    def test_deck_window_link_persistence_offline_import_and_direct_refresh(self):
        self._write_personal_csv()
        result = import_karabast(
            self.personal_csv, "Example", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        self.app.refresh_snapshots()
        self.app.select_snapshot(result.snapshot_id)
        self.assertTrue(self.app.open_deck_window())
        url = "https://swudb.com/deck/example"
        self.app.deck_link_var.set(url)
        self.assertTrue(self.app.show_deck_qr())
        self.assertIsNotNone(self.app._deck_qr_photo)
        self.assertTrue(self.app.save_deck_link())
        self.assertEqual(self.app._gui_preferences["deck_links"][str(result.snapshot_id)], url)
        persisted = json.loads(self.app.preferences_path.read_text(encoding="utf-8"))
        self.assertEqual(persisted["deck_links"][str(result.snapshot_id)], url)
        export = self.directory / "deck.txt"
        export.write_text("Leader\n1 | Example Leader\nMainDeck\n3 | Example Unit\nSideboard\n1 | Other\n", encoding="utf-8")
        with patch("swu.gui.filedialog.askopenfilename", return_value=str(export)):
            self.assertTrue(self.app.choose_deck_file())
            self._wait_for_idle()
        self.assertEqual(len(self.app.deck_tree.get_children()), 3)
        self.assertIn("Main deck: 3", self.app.deck_info_var.get())
        self.assertIn("not a historical", self.app.deck_status_var.get())
        with patch("swu.gui.webbrowser.open", return_value=True) as browser:
            self.assertTrue(self.app.open_deck_source())
            browser.assert_called_once_with(url)
        self.app.close_deck_window()
        self.assertTrue(self.app.open_deck_window())
        self.assertEqual(self.app.deck_link_var.get(), url)

        from swu.decklists import parse_json_deck
        online_deck = parse_json_deck({
            "metadata": {"name": "Online"},
            "deck": [{"id": "JTL_001", "count": 2}],
            "sideboard": [{"id": "JTL_002", "count": 1}],
        })
        with patch("swu.gui.messagebox.askyesno") as confirmation, patch(
            "swu.gui.fetch_decklist", return_value=online_deck
        ) as fetch:
            self.assertTrue(self.app.refresh_deck_online())
            self._wait_for_idle()
            fetch.assert_called_once_with(url)
            confirmation.assert_not_called()
        self.assertIn("Online", self.app.deck_info_var.get())
        with patch("swu.gui.messagebox.askyesno") as confirmation, patch(
            "swu.gui.fetch_decklist", side_effect=ValueError("offline")
        ):
            self.assertTrue(self.app.refresh_deck_online())
            self._wait_for_idle()
            confirmation.assert_not_called()
        self.assertEqual(self.app.deck_tree.get_children(), ())
        self.assertEqual(self.app._deck_cards, ())
        self.assertIn("offline", self.app.deck_status_var.get())

    def test_deck_table_filters_are_multiselectable_clearable_and_survive_refresh(self):
        from swu.decklists import parse_json_deck, parse_text_deck

        self._write_personal_csv()
        result = import_karabast(
            self.personal_csv, "Example", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        self.app.refresh_snapshots()
        self.app.select_snapshot(result.snapshot_id)
        self.app.open_deck_window()
        self.app.deck_link_var.set("https://swudb.com/deck/example")
        original = parse_text_deck(
            "Leader\n1 | Example Leader\nMainDeck\n3 | Main card\n2 | Another card\n"
            "Sideboard\n1 | Sideboard card\n"
        )
        self.app._show_decklist(original)
        self.assertEqual(len(self.app.deck_tree.get_children()), 4)
        self.assertIn("Main deck: 5", self.app.deck_info_var.get())
        self.assertIn("Sideboard: 1", self.app.deck_info_var.get())

        tree = self.app.deck_tree
        event = SimpleNamespace(widget=tree, x=10, y=2)
        with patch.object(tree, "identify_region", return_value="heading"), patch.object(
            tree, "identify_column", return_value="#1"
        ):
            self.assertEqual(self.app._on_deck_right_click(event), "break")
        self.assertEqual(set(self._selection_values()), {"Leader", "Main deck", "Sideboard"})
        for value, variable in self.app._selection_dialog_variables.items():
            variable.set(value in {"Main deck", "Sideboard"})
        self.app._selection_dialog_apply.invoke()
        self.root.update()
        self.assertEqual(self._deck_sections(), ["Main deck", "Main deck", "Sideboard"])
        self.assertIn("Main deck: 5", self.app.deck_info_var.get())

        self.app._open_deck_column_filter("name")
        for value, variable in self.app._selection_dialog_variables.items():
            variable.set(value in {"Main card", "Sideboard card"})
        self.app._selection_dialog_apply.invoke()
        self.root.update()
        self.assertEqual(self._deck_names(), ["Main card", "Sideboard card"])

        self.app.clear_deck_filters()
        self.app._open_deck_column_filter("section")
        for value, variable in self.app._selection_dialog_variables.items():
            variable.set(value == "Sideboard")
        self.app._selection_dialog_apply.invoke()
        self.root.update()
        self.assertEqual(self._deck_sections(), ["Sideboard"])

        refreshed = parse_json_deck({
            "metadata": {"name": "Refreshed"},
            "deck": [{"id": "JTL_001", "count": 2}],
            "sideboard": [{"id": "JTL_002", "count": 1}],
        })
        with patch("swu.gui.fetch_decklist", return_value=refreshed):
            self.assertTrue(self.app.refresh_deck_online())
            self._wait_for_idle()
        self.assertEqual(self._deck_sections(), ["Sideboard"])
        self.assertEqual(self.app._deck_column_filters["section"], ("Sideboard",))

        self.app._open_deck_column_filter("section")
        self.assertEqual(set(self._selection_values()), {"Main deck", "Sideboard"})
        self.app._selection_dialog_deselect_all.invoke()
        self.app._selection_dialog_apply.invoke()
        self.root.update()
        self.assertEqual(self.app.deck_tree.get_children(), ())

        self.app._open_deck_column_filter("section")
        self.assertEqual(set(self._selection_values()), {"Main deck", "Sideboard"})
        self.assertFalse(any(variable.get() for variable in self._selection_values().values()))
        self.app._selection_dialog_select_all.invoke()
        self.app._selection_dialog_apply.invoke()
        self.root.update()
        self.assertEqual(len(self.app.deck_tree.get_children()), 2)
        self.assertTrue(self.app.clear_deck_filters())
        self.assertEqual(self.app._deck_column_filters, {})
        self.assertEqual(len(self.app.deck_tree.get_children()), 2)

    def test_deck_card_text_detail_preserves_full_text_and_clears_stale_selection(self):
        from swu.decklists import DeckCard, Decklist

        self._write_personal_csv()
        result = import_karabast(
            self.personal_csv, "Example", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        self.app.refresh_snapshots()
        self.app.select_snapshot(result.snapshot_id)
        self.app.open_deck_window()

        long_text = "First rule line.\n" + ("A detailed rule effect that continues across the card. " * 24)
        duplicate_text = "Different printing text remains attached to its own row."
        deck = Decklist("Readable deck", "", (
            DeckCard("Main deck", "SET_001", 3, name="Twin Unit", text=long_text),
            DeckCard("Main deck", "SET_002", 2, name="Twin Unit", text=duplicate_text),
            DeckCard("Sideboard", "SET_003", 1, name="No Text Unit"),
        ))
        self.app._show_decklist(deck)
        preview = self.app.deck_tree.set("deck-card-0", "text")
        self.assertNotIn("\n", preview)
        self.assertLessEqual(len(preview), 120)
        self.assertTrue(preview.endswith("…"))
        self.assertEqual(self.app.deck_text.cget("wrap"), "word")

        self.app.deck_tree.selection_set("deck-card-0")
        self.root.update()
        self.assertEqual(self.app.deck_text.get("1.0", "end-1c"), long_text)
        self.assertLess(self.app.deck_text.yview()[1], 1.0)

        self.app.deck_tree.selection_set("deck-card-1")
        self.root.update()
        self.assertEqual(self.app.deck_text.get("1.0", "end-1c"), duplicate_text)
        self.assertIn("Twin Unit", self.app.deck_text_title_var.get())

        self.app._sort_tree(self.app.deck_tree, "id")
        self.assertEqual(self.app.deck_tree.selection(), ("deck-card-1",))
        self.assertEqual(self.app.deck_text.get("1.0", "end-1c"), duplicate_text)

        self.app._apply_deck_column_filter("id", ("SET_002",))
        self.root.update()
        self.assertEqual(self.app.deck_tree.selection(), ("deck-card-1",))
        self.assertEqual(self.app.deck_text.get("1.0", "end-1c"), duplicate_text)
        self.app._apply_deck_column_filter("section", ("Sideboard",))
        self.root.update()
        self.assertEqual(self.app.deck_text.get("1.0", "end-1c"), "")
        self.assertIn("Select a row", self.app.deck_text_title_var.get())

        self.app.clear_deck_filters()
        self.app.deck_tree.selection_set("deck-card-2")
        self.root.update()
        self.assertIn("No card text is available", self.app.deck_text.get("1.0", "end-1c"))

        self.app.clear_deck_filters()
        replacement_text = "Text from a newly loaded deck."
        self.app._show_decklist(Decklist(
            "Replacement", "", (DeckCard("Main deck", "SET_004", 1, name="New Unit", text=replacement_text),)
        ))
        self.root.update()
        self.assertEqual(self.app.deck_tree.selection(), ())
        self.assertEqual(self.app.deck_text.get("1.0", "end-1c"), "")
        self.app.deck_tree.selection_set("deck-card-0")
        self.root.update()
        self.assertEqual(self.app.deck_text.get("1.0", "end-1c"), replacement_text)
        self.app._invalidate_deck_view()
        self.assertEqual(self.app.deck_text.get("1.0", "end-1c"), "")
        self.assertEqual(self.app.deck_tree.get_children(), ())

    def _selection_values(self):
        return self.app._selection_dialog_variables

    def _deck_sections(self):
        return [
            self.app.deck_tree.item(item, "values")[0]
            for item in self.app.deck_tree.get_children()
        ]

    def _deck_names(self):
        return [
            self.app.deck_tree.item(item, "values")[2]
            for item in self.app.deck_tree.get_children()
        ]

    def test_deck_window_discards_result_after_link_change(self):
        self._write_personal_csv()
        result = import_karabast(
            self.personal_csv, "Example", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        self.app.refresh_snapshots()
        self.app.select_snapshot(result.snapshot_id)
        self.app.open_deck_window()
        self.app.deck_link_var.set("https://swudb.com/deck/first")
        started = threading.Event()
        release = threading.Event()
        from swu.decklists import parse_text_deck

        def delayed():
            started.set()
            release.wait(5)
            return parse_text_deck("MainDeck\n1 | Stale card\n")

        self.assertTrue(self.app._start_deck_load(delayed, "Loading"))
        self.assertTrue(started.wait(5))
        self.app.deck_link_var.set("https://swudb.com/deck/second")
        release.set()
        self._wait_for_idle()
        self.assertEqual(self.app.deck_tree.get_children(), ())
        self.assertEqual(self.app._deck_cards, ())
        self.assertIn("Link changed", self.app.deck_status_var.get())

    def test_theme_styles_and_six_aspect_badges_are_available(self):
        from swu.theme import ASPECT_STYLES, PALETTE

        self.assertEqual(
            set(ASPECT_STYLES),
            {"Vigilance", "Command", "Aggression", "Cunning", "Heroism", "Villainy"},
        )
        self.assertEqual(len({style["color"] for style in ASPECT_STYLES.values()}), 6)
        self.assertEqual(set(self.app._aspect_badges), set(ASPECT_STYLES))
        self.assertTrue(all(badge.width() == badge.height() for badge in self.app._aspect_badges.values()))
        badge_pixels = {
            tuple(
                badge.get(x, y)
                for y in range(badge.height())
                for x in range(badge.width())
            )
            for badge in self.app._aspect_badges.values()
        }
        self.assertEqual(len(badge_pixels), 6)
        self.assertNotEqual(PALETTE["background"], PALETTE["panel"])
        self.assertEqual(
            ttk.Style(self.root).lookup("Header.TLabel", "foreground"),
            PALETTE["gold"],
        )
        self.assertEqual(
            ttk.Style(self.root).lookup("Treeview.Heading", "background"),
            PALETTE["grid"],
        )
        self.assertEqual(self.app.notebook.tab(self.app.personal_tab, "text"), "Deck Snapshot")

    def test_swulab_branding_sets_window_title_logo_and_multiresolution_icon(self):
        self.assertEqual(self.root.title(), "SWULab | Deck Analysis")
        self.assertEqual(self.app.brand_name_label.cget("text"), "SWULab")
        self.assertEqual(
            self.app.brand_logo_label.cget("image"), (str(self.app._brand_logo_image),)
        )
        self.assertEqual((self.app._brand_logo_image.width(), self.app._brand_logo_image.height()),
                         (56, 56))
        self.assertEqual(
            [(image.width(), image.height()) for image in self.app._window_icon_images],
            [(16, 16), (32, 32), (64, 64)],
        )
        image_names = self.root.tk.call("image", "names")
        for image in (self.app._brand_logo_image, *self.app._window_icon_images):
            self.assertIn(str(image), image_names)
        with patch.object(self.root, "iconphoto", wraps=self.root.iconphoto) as iconphoto:
            self.app._apply_application_icon()
        iconphoto.assert_called_once_with(True, *self.app._window_icon_images)

    def test_aspect_filter_choices_use_badges_only_for_exact_aspects(self):
        self.app._filter_choices["aspect"] = (
            "Vigilance", "Aggression", "Heroism, Vigilance", "Unknown",
        )

        self.app._open_analysis_filter("aspect")

        badges = self.app._selection_dialog_badge_labels
        self.assertEqual(set(badges), {"Vigilance", "Aggression"})
        self.assertIsNotNone(badges["Vigilance"].cget("image"))
        self.assertEqual(
            set(self.app._selection_dialog_variables),
            {"Vigilance", "Aggression", "Heroism, Vigilance", "Unknown"},
        )
        self.app._selection_dialog_window.destroy()

        self._install_filter_test_catalog()
        self.app._open_catalog_column_filter("Catalog.Aspects")
        self.assertEqual(
            set(self.app._selection_dialog_badge_labels),
            {"Heroism", "Vigilance", "Cunning", "Aggression"},
        )
        self.app._selection_dialog_window.destroy()

    def test_aspect_breakdown_colors_only_single_known_aspects(self):
        from swu.theme import ASPECT_STYLES

        def group(label):
            return SimpleNamespace(
                label=label, row_count=1, wins=1, losses=0, outcomes=1,
                win_rate=1.0, wilson_95=(0.2, 1.0), frequency_share=0.5,
                resolution_status="matched", low_sample=False,
            )

        self.app._last_summary = SimpleNamespace(
            by_aspect=(group("Vigilance"), group("Heroism, Vigilance"), group("Unknown")),
        )
        self.app.breakdown_var.set("Aspect")
        self.app._render_breakdown()

        items = self.app.breakdown_tree.get_children("")
        self.assertEqual(len(items), 3)
        self.assertEqual(self.app.breakdown_tree.item(items[0], "tags"), ("aspect-vigilance",))
        self.assertFalse(self.app.breakdown_tree.item(items[1], "tags"))
        self.assertFalse(self.app.breakdown_tree.item(items[2], "tags"))
        self.assertEqual(
            str(self.app.breakdown_tree.tag_configure("aspect-vigilance", "foreground")),
            ASPECT_STYLES["Vigilance"]["text"],
        )

    def test_wilson_breakdown_sort_uses_interval_bounds_and_keeps_undefined_last(self):
        def group(label, wins, interval):
            return SimpleNamespace(
                label=label, row_count=1, wins=wins, losses=0, outcomes=wins,
                win_rate=1.0, wilson_95=interval, frequency_share=0.5,
                resolution_status="matched", low_sample=False,
            )

        self.app._last_summary = SimpleNamespace(by_leader=(
            group("High lower bound", 8, (0.8, 0.9)),
            group("Low wide interval", 2, (0.2, 0.9)),
            group("Low narrow interval", 3, (0.2, 0.4)),
            group("Middle interval", 5, (0.5, 0.6)),
            group("Tied interval", 4, (0.2, 0.4)),
            group("Undefined", 0, None),
        ))
        self.app.breakdown_var.set("Leader")
        self.app._render_breakdown()
        self.assertIn("low, then high", self.app.breakdown_tree.heading("interval", "text"))

        def sort_by_heading(column):
            command = self.app.breakdown_tree.heading(column, "command")
            self.root.tk.call(command)
            return [
                self.app.breakdown_tree.set(item, "label")
                for item in self.app.breakdown_tree.get_children("")
            ]

        self.assertEqual(
            sort_by_heading("interval"),
            ["Low narrow interval", "Tied interval", "Low wide interval", "Middle interval", "High lower bound", "Undefined"],
        )
        self.assertEqual(
            sort_by_heading("interval"),
            ["High lower bound", "Middle interval", "Low wide interval", "Low narrow interval", "Tied interval", "Undefined"],
        )
        self.assertEqual(
            sort_by_heading("wins"),
            ["Undefined", "Low wide interval", "Low narrow interval", "Tied interval", "Middle interval", "High lower bound"],
        )

    @staticmethod
    def _png_pixel():
        def chunk(name, data):
            return (
                struct.pack(">I", len(data)) + name + data
                + struct.pack(">I", zlib.crc32(name + data) & 0xFFFFFFFF)
            )

        return (
            b"\x89PNG\r\n\x1a\n"
            + chunk(b"IHDR", struct.pack(">2I5B", 1, 1, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(b"\x00\xff\xff\xff"))
            + chunk(b"IEND", b"")
        )

    @staticmethod
    def _api_payload():
        cards = [
            {
                "uuid": "leader-printing", "id": "SOR_001", "name": "Luke Skywalker",
                "subtitle": "Faithful Friend", "setCode": "SOR", "cardNumber": "001",
                "type": "Leader", "aspects": ["Heroism", "Vigilance"],
                "text": "Deal 3 damage to an enemy unit.", "backText": "You may play a card.",
            },
            {
                "uuid": "base-printing", "id": "SOR_002", "name": "Data Vault",
                "setCode": "SOR", "cardNumber": "002", "type": "Base", "aspects": ["Cunning"],
                "hp": 30,
            },
        ]
        return {
            "cards": cards,
            "sets": [{"setCode": "SOR", "name": "Spark of Rebellion"}],
            "meta": {"totalCards": len(cards), "totalSets": 1},
        }

    def _install_filter_test_catalog(self):
        def card(name, card_type, set_code, aspects, source_id, printing_id, subtitle=""):
            return {
                "Source.id": source_id,
                "Database.name": name,
                "Database.subtitle": subtitle,
                "Database.card_type": card_type,
                "Database.printing_id": printing_id,
                "Catalog.Name": name,
                "Catalog.Type": card_type,
                "Catalog.Set": set_code,
                "Catalog.Aspects": aspects,
                "Catalog.FrontText": "Shared text",
                "Catalog.VariantType": "Standard",
            }

        self.app._cards = [
            card("Luke Skywalker", "Leader", "SOR", ("Heroism", "Vigilance"), "luke", "luke-sor", "Faithful Friend"),
            card("Luke Skywalker", "Leader", "PROMO", ("Heroism", "Vigilance"), "luke", "luke-promo", "Faithful Friend"),
            card("Data Vault", "Base", "SOR", ("Cunning",), "vault", "vault-sor"),
            card("Han Solo", "Leader", "SHD", ("Heroism", "Aggression"), "han", "han-shd", "Worth the Risk"),
            card("Asteroid Sanctuary", "Event", "SHD", ("Cunning", "Vigilance"), "event", "event-shd"),
        ]
        self.app._display_cards = self.app._group_catalog_printings(self.app._cards)
        self.app._catalog_columns = {
            key: self.app._catalog_heading(key)
            for key in ("Catalog.Name", "Catalog.Type", "Catalog.Set", "Catalog.Aspects")
        }
        self.app._apply_catalog_visible_columns(("Catalog.Name",))
        self.app._update_catalog_filters()
        self.app._render_cards()

    def _select_catalog_values(self, key, selected):
        self.app._open_catalog_column_filter(key)
        self.app._selection_dialog_deselect_all.invoke()
        for value in selected:
            self.app._selection_dialog_variables[value].set(True)
        self.app._selection_dialog_apply.invoke()

    @staticmethod
    def _write_csv(path, fields, row):
        with path.open("w", encoding="utf-8", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=fields)
            writer.writeheader()
            writer.writerow(row)

    def _write_hri_fixture(self):
        matchup_path = self.directory / "archetype_matchup_pair_stats.csv"
        cards_path = self.directory / "archetype_cards.csv"
        metas_path = self.directory / "metas.csv"
        matchup = {field: "" for field in MATCHUP_REQUIRED_COLUMNS}
        matchup.update({
            "id": "25001", "meta_id": "11", "format": "premier",
            "leader_a_id": "1", "base_a_id": "3", "base_a_category": "",
            "leader_b_id": "2", "base_b_id": "4", "base_b_category": "",
            "total_wins": "10", "total_losses": "5", "total_draws": "1",
            "game_wins": "20", "game_losses": "18", "clean_wins": "4",
            "close_wins": "5", "close_losses": "3", "clean_losses": "2",
            "distinct_players_a": "6", "populated_bands": "3", "bands_with_min_five": "2",
            "band_span": "300", "band_span_with_min_five": "200", "slope_delta_pct": "0.5",
            "confidence_tier": "full", "last_aggregated_at": "2026-12-07 07:00:00 UTC",
        })
        self._write_csv(matchup_path, sorted(MATCHUP_REQUIRED_COLUMNS), matchup)

        cards = [
            {"id": "1", "card_uid": "vader", "name": "Darth Vader", "normalized_name": "darth vader, dark lord", "card_type": "leader", "base_category": "", "expansion_id": "1"},
            {"id": "2", "card_uid": "luke", "name": "Luke Skywalker", "normalized_name": "luke skywalker, jedi knight", "card_type": "leader", "base_category": "", "expansion_id": "1"},
            {"id": "3", "card_uid": "data-vault", "name": "Data Vault", "normalized_name": "data vault", "card_type": "base", "base_category": "Cunning", "expansion_id": "1"},
            {"id": "4", "card_uid": "cunning-base", "name": "Cunning Base", "normalized_name": "cunning base", "card_type": "base", "base_category": "Cunning", "expansion_id": "1"},
        ]
        self._write_csv(cards_path, sorted(CARD_REQUIRED_COLUMNS), cards[0])
        with cards_path.open("a", encoding="utf-8", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=sorted(CARD_REQUIRED_COLUMNS))
            writer.writerow(cards[1])
            writer.writerow(cards[2])
            writer.writerow(cards[3])
        meta = {
            "id": "11", "slug": "jump-to-lightspeed", "name": "Jump to Lightspeed",
            "display_name": "Jump to Lightspeed", "format": "premier",
            "started_at": "2025-03-14T00:00:00Z", "ended_at": "2025-07-10T00:00:00Z",
        }
        self._write_csv(metas_path, sorted(META_REQUIRED_COLUMNS), meta)
        return matchup_path, cards_path, metas_path

    def test_import_duplicate_selection_filter_and_csv_export(self):
        self.assertIsNone(self.app._selected_snapshot_id)
        self._write_personal_csv()
        self.app.personal_file_var.set(str(self.personal_csv))
        self.app.deck_var.set("Hemlock Blue")

        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        self.assertEqual(len(self.app.snapshot_tree.get_children()), 1)
        self.assertEqual(self.app._last_summary.wins, 5)
        self.assertEqual(self.app._last_summary.losses, 3)
        self.assertIn("95% Wilson", self.app.deck_stats_tree.heading("interval", "text"))
        self.assertEqual(self.app.deck_stats_tree.item("filtered", "values")[1:4], ("5", "3", "8"))
        self.assertEqual(tuple(self.app.snapshot_tree.cget("columns")),
                         ("id", "deck", "file", "imported", "rows"))
        snapshot_values = self.app.snapshot_tree.item(
            self.app.snapshot_tree.get_children()[0], "values"
        )
        self.assertEqual(snapshot_values[3].split()[0], datetime.now().astimezone().date().isoformat())
        self.assertEqual(snapshot_values[4], "2")

        self.app.filter_vars["leader"].set("Luke Skywalker | Jedi Knight")
        self.app._on_filter_changed()
        self.assertEqual(self.app._last_summary.wins, 3)
        self.assertEqual(len(self.app.breakdown_tree.get_children()), 1)

        export_path = self.directory / "personal-summary.csv"
        self.app._export_analysis_to(export_path)
        self.assertIn("denominator_definition", export_path.read_text(encoding="utf-8"))

        self.app.filter_vars["leader"].set(gui.ALL_FILTERS)
        self.app.personal_file_var.set(str(self.personal_csv))
        self.app.deck_var.set("Hemlock Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        self.assertEqual(len(self.app.snapshot_tree.get_children()), 1)
        self.assertIn("exact duplicate", self.app.status_var.get())

    def test_deck_stats_table_tracks_unfiltered_filtered_and_combined_results(self):
        first_path = self._write_personal_csv(self.directory / "Iteration 1.csv")
        second_path = self.directory / "Iteration 2.csv"
        second_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses,WinPercent\n"
            "Luke Skywalker | Jedi Knight,Cunning Base,1,1,50\n"
            "Leia Organa | Alliance General,Command Base,4,0,100\n",
            encoding="utf-8-sig",
        )
        first = import_karabast(
            first_path, "Blue v1", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        second = import_karabast(
            second_path, "Blue v2", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        self.app.refresh_snapshots()
        self.assertTrue(self.app.select_snapshot(first.snapshot_id))

        self.assertEqual(
            self.app.deck_stats_tree.item("overall", "values"),
            ("Overall", "5", "3", "8", "62.5%", "30.6%–86.3%"),
        )
        self.assertEqual(
            self.app.deck_stats_tree.item("filtered", "values"),
            ("Filtered", "5", "3", "8", "62.5%", "30.6%–86.3%"),
        )

        self.app._apply_analysis_filter("leader", ("Luke Skywalker | Jedi Knight",))
        self.assertEqual(
            self.app.deck_stats_tree.item("overall", "values")[1:4],
            ("5", "3", "8"),
        )
        self.assertEqual(
            self.app.deck_stats_tree.item("filtered", "values")[1:4],
            ("3", "1", "4"),
        )
        self.assertTrue(self.app.clear_analysis_filters())
        self.assertEqual(
            self.app.deck_stats_tree.item("filtered", "values")[1:4],
            ("5", "3", "8"),
        )

        self.app.open_snapshot_combination()
        selected_snapshot_labels = tuple(self.app._snapshot_selection_labels)
        with patch("swu.gui.messagebox.askyesno", return_value=True):
            self.assertTrue(self.app._apply_snapshot_combination(selected_snapshot_labels))
        self.app._selection_dialog_window.destroy()
        self.assertEqual(self.app._combined_snapshot_ids, (first.snapshot_id, second.snapshot_id))
        self.assertEqual(
            self.app.deck_stats_tree.item("overall", "values")[1:4],
            ("10", "4", "14"),
        )
        self.app._apply_analysis_filter("leader", ("Luke Skywalker | Jedi Knight",))
        self.assertEqual(
            self.app.deck_stats_tree.item("filtered", "values")[1:4],
            ("4", "2", "6"),
        )

    def test_deck_stats_table_handles_zero_games_and_failed_refresh_without_stale_values(self):
        zero_games = self.directory / "zero-games.csv"
        zero_games.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses,WinPercent\nUnknown,Unknown Base,0,0,0\n",
            encoding="utf-8-sig",
        )
        imported = import_karabast(
            zero_games, "Empty Results", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        self.app.refresh_snapshots()
        self.app.select_snapshot(imported.snapshot_id)
        self.assertEqual(
            self.app.deck_stats_tree.item("overall", "values"),
            ("Overall", "0", "0", "0", "—", "—"),
        )

        with patch.object(gui, "summarize_snapshot", side_effect=RuntimeError("analysis failed")):
            self.app._update_summary()
        self.assertIsNone(self.app._last_summary)
        self.assertEqual(
            self.app.deck_stats_tree.item("overall", "values"),
            ("Overall", "—", "—", "—", "—", "—"),
        )

    def test_combined_snapshot_selection_filters_export_and_single_snapshot_return(self):
        first_path = self._write_personal_csv(self.directory / "Iteration 1.csv")
        second_path = self.directory / "Iteration 2.csv"
        second_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses,WinPercent\n"
            "Luke Skywalker | Jedi Knight,Cunning Base,1,1,50\n"
            "Leia Organa | Alliance General,Command Base,4,0,100\n",
            encoding="utf-8-sig",
        )
        first = import_karabast(
            first_path, "Blue v1", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        second = import_karabast(
            second_path, "Blue v2", database_path=self.analysis_path,
            leader_lookup={}, base_lookup={},
        )
        self.app.refresh_snapshots()
        self.assertTrue(self.app.select_snapshot(first.snapshot_id))
        self.app._apply_analysis_filter("leader", ("Luke Skywalker | Jedi Knight",))
        self.assertEqual(self.app._last_summary.wins, 3)

        self.app.open_snapshot_combination()
        labels = tuple(self.app._selection_dialog_variables)
        for variable in self.app._selection_dialog_variables.values():
            variable.set(True)
        with patch("swu.gui.messagebox.askyesno", return_value=False):
            self.app._selection_dialog_apply.invoke()
        self.root.update()
        self.assertIsNone(self.app._combined_snapshot_ids)
        self.assertEqual(self.app._last_summary.snapshot_id, first.snapshot_id)

        self.app.open_snapshot_combination()
        for variable in self.app._selection_dialog_variables.values():
            variable.set(True)
        with patch("swu.gui.messagebox.askyesno", return_value=True):
            self.app._selection_dialog_apply.invoke()
        self.root.update()
        self.assertEqual(self.app._combined_snapshot_ids, (first.snapshot_id, second.snapshot_id))
        self.assertIsNone(self.app._last_summary.snapshot_id)
        self.assertEqual(self.app._last_summary.snapshot_ids, (first.snapshot_id, second.snapshot_id))
        self.assertEqual((self.app._last_summary.wins, self.app._last_summary.losses), (10, 4))
        self.assertIn("Blue v1", self.app.snapshot_label_var.get())
        self.assertIn("Blue v2", self.app.snapshot_label_var.get())
        self.assertEqual(self.app._analysis_filter_selections, {})
        self.assertEqual(str(self.app.snapshot_rename_button.cget("state")), "disabled")
        self.assertNotIn("unit", self.app.snapshot_tree.cget("columns"))
        self.assertEqual(str(self.app.hri_compare_button.cget("state")), "disabled")

        self.app._apply_analysis_filter("leader", ("Luke Skywalker | Jedi Knight",))
        self.assertEqual((self.app._last_summary.wins, self.app._last_summary.losses), (4, 2))
        preferences = json.loads(self.app.preferences_path.read_text(encoding="utf-8"))
        combination_key = f"{first.snapshot_id},{second.snapshot_id}"
        self.assertEqual(
            preferences["combined_analysis_filters"][combination_key]["leader"],
            ["Luke Skywalker | Jedi Knight"],
        )
        self.assertEqual(
            preferences["analysis_filters"][str(first.snapshot_id)]["leader"],
            ["Luke Skywalker | Jedi Knight"],
        )

        export_path = self.directory / "combined-analysis.csv"
        self.app._export_analysis_to(export_path)
        with export_path.open(encoding="utf-8", newline="") as source:
            export_row = next(csv.DictReader(source))
        self.assertEqual(json.loads(export_row["snapshot_ids"]), [first.snapshot_id, second.snapshot_id])
        self.assertEqual(len(json.loads(export_row["source_snapshots"])), 2)

        preview_calls = []

        def fake_plot(selection, output_dir=None, filters=None, **_kwargs):
            preview_calls.append((selection, output_dir, filters))
            return {
                "directory": str(output_dir) if output_dir else None,
                "rows_plotted": 3,
                "charts": (),
                "warnings": (),
                "images": {},
            }

        chart_directory = self.directory / "combined-chart-export"
        with patch(
            "swu.gui.filedialog.askdirectory", return_value=str(chart_directory)
        ), patch("swu.gui.plot_snapshots", side_effect=fake_plot):
            self.assertTrue(self.app.plot_selected_snapshot())
            self._wait_for_idle()
        self.assertEqual(preview_calls[-1][0], (first.snapshot_id, second.snapshot_id))
        self.assertEqual(preview_calls[-1][1], str(chart_directory))
        self.assertEqual(preview_calls[-1][2], {"leader": ("Luke Skywalker | Jedi Knight",)})

        with patch("swu.gui.plot_snapshots", side_effect=fake_plot):
            self.app.open_chart_window()
            self._wait_for_idle()
        self.assertEqual(preview_calls[-1][0], (first.snapshot_id, second.snapshot_id))
        self.assertEqual(preview_calls[-1][2], {"leader": ("Luke Skywalker | Jedi Knight",)})
        self.app.close_chart_window()

        self.assertTrue(self.app.show_single_snapshot())
        self.assertIsNone(self.app._combined_snapshot_ids)
        self.assertEqual(self.app._last_summary.snapshot_id, first.snapshot_id)
        self.assertEqual(
            self.app._analysis_filter_selections["leader"],
            ("Luke Skywalker | Jedi Knight",),
        )

        self.app.open_snapshot_combination()
        for label, variable in self.app._selection_dialog_variables.items():
            variable.set(label in labels)
        with patch("swu.gui.messagebox.askyesno", return_value=True):
            self.app._selection_dialog_apply.invoke()
        self.root.update()
        self.assertEqual(
            self.app._analysis_filter_selections["leader"],
            ("Luke Skywalker | Jedi Knight",),
        )

    def test_invalid_input_is_visible_and_does_not_create_a_snapshot(self):
        bad_csv = self.directory / "invalid.csv"
        bad_csv.write_text("leader,wins\nLuke,2\n", encoding="utf-8")
        self.app.personal_file_var.set(str(bad_csv))
        self.app.deck_var.set("Deck")

        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        self.assertIn("Error:", self.app.status_var.get())
        self.assertIn("missing required columns", self.app.status_var.get())
        self.assertEqual(self.app.snapshot_tree.get_children(), ())

    def test_batch_import_keeps_decks_separate_and_reports_duplicates_and_errors(self):
        self._wait_for_idle()
        first = self._write_personal_csv(self.directory / "First Deck.csv")
        second = self._write_personal_csv(self.directory / "Second Deck.csv")
        invalid = self.directory / "invalid.csv"
        invalid.write_text("leader,wins\nLuke,2\n", encoding="utf-8")

        self.app.personal_file_var.set(str(first))
        self.app.deck_var.set("First Deck")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()

        with patch.object(
            gui.filedialog,
            "askopenfilenames",
            return_value=(str(first), str(second), str(invalid)),
        ):
            self.assertTrue(self.app.import_multiple_snapshots())
        self._wait_for_idle()

        outcomes = self.app._last_batch_import_results
        self.assertEqual(sum(row["result"] is not None and not row["result"].duplicate for row in outcomes), 1)
        self.assertEqual(sum(row["result"] is not None and row["result"].duplicate for row in outcomes), 1)
        self.assertEqual(sum(row["error"] is not None for row in outcomes), 1)
        snapshots = self.app.snapshot_tree.get_children()
        deck_names = {self.app.snapshot_tree.set(item, "deck") for item in snapshots}
        self.assertEqual(deck_names, {"First Deck", "Second Deck"})
        self.assertIn("1 added", self.app.status_var.get())
        self.assertIn("1 duplicate", self.app.status_var.get())
        self.assertIn("1 failed", self.app.status_var.get())

    def test_live_chart_window_refreshes_with_filters_and_exports_chart_images(self):
        self._wait_for_idle()
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("Hemlock Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        from PIL import Image

        image_buffer = io.BytesIO()
        Image.new("RGB", (1600, 1200), color="#304050").save(image_buffer, format="PNG")
        image = image_buffer.getvalue()
        calls = []

        def render(snapshot_id, output_dir=None, filters=None, **_kwargs):
            calls.append((snapshot_id, output_dir, filters))
            chart_names = (
                "win_rate_by_leader.png",
                "win_rate_by_leader_aspect.png",
                "win_rate_by_deck_aspect.png",
                "aspect_matchup_heatmap.png",
                "popularity_vs_winrate.png",
                "future_chart_type.png",
            )
            return {
                "rows_plotted": 1,
                "charts": chart_names,
                "warnings": (),
                "images": {name: image for name in chart_names},
            }

        with patch("swu.gui.plot_snapshot", side_effect=render):
            self.app.open_chart_window()
            self._wait_for_idle()
            self.assertEqual(calls[-1][1], None)
            self.assertIsNotNone(self.app._chart_photo)
            self.assertEqual(len(self.app._chart_photo_refs), 6)
            self.assertLess(self.app._chart_photo_refs["win_rate_by_leader.png"].width(), 1600)
            self.assertEqual(len(self.app._chart_gallery_frame.winfo_children()), 6)
            descriptions = (
                "Win Rate by Opponent Leader",
                "Win Rate by Opponent Leader Aspects",
                "Win Rate by Opponent Leader and Base Aspect",
                "Opponent Game Share by Leader and Base Aspects",
                "Opponent Leader Popularity vs. Win Rate",
                "Future Chart Type",
            )
            self.assertEqual(
                tuple(
                    card.winfo_children()[0].cget("text")
                    for card in self.app._chart_gallery_frame.winfo_children()
                ),
                descriptions,
            )
            self.assertEqual(
                tuple(self.app._chart_combo.cget("values")),
                (
                    "win_rate_by_leader.png",
                    "win_rate_by_leader_aspect.png",
                    "win_rate_by_deck_aspect.png",
                    "aspect_matchup_heatmap.png",
                    "popularity_vs_winrate.png",
                    "future_chart_type.png",
                ),
            )
            self.app._clear_chart_type_selection()
            self.assertEqual(self.app._chart_photo_refs, {})
            self.app._select_all_chart_types()
            self.assertEqual(len(self.app._chart_photo_refs), 6)
            self.app._chart_columns_combo.set("1")
            self.app._show_chart_preview()
            self.root.update()

            first_snapshot_id = calls[-1][0]
            second = self._write_personal_csv(self.directory / "Second Deck.csv")
            self.assertTrue(self.app.import_personal_files((second,)))
            self._wait_for_idle()
            self.assertNotEqual(calls[-1][0], first_snapshot_id)

            self.app._apply_analysis_filter("leader", ["Luke Skywalker | Jedi Knight"])
            self._wait_for_idle()
            self.assertEqual(
                calls[-1][2], {"leader": ("Luke Skywalker | Jedi Knight",)}
            )

            self.assertTrue(self.app.clear_analysis_filters())
            self._wait_for_idle()
            self.assertEqual(calls[-1][2], {})

            chart_export = self.directory / "selected-chart.png"
            with patch.object(
                gui.filedialog, "asksaveasfilename", return_value=str(chart_export)
            ) as save_dialog:
                self.app.export_selected_chart()
            self.assertEqual(chart_export.read_bytes(), image)
            self.assertEqual(
                save_dialog.call_args.kwargs["initialfile"],
                "win_rate_by_leader.png",
            )

            all_export = self.directory / "all-charts"
            with patch.object(gui.filedialog, "askdirectory", return_value=str(all_export)):
                self.app.export_all_charts()
            self.assertEqual(
                {path.name for path in all_export.glob("*.png")},
                {
                    "win_rate_by_leader.png",
                    "win_rate_by_leader_aspect.png",
                    "win_rate_by_deck_aspect.png",
                    "aspect_matchup_heatmap.png",
                    "popularity_vs_winrate.png",
                    "future_chart_type.png",
                },
            )
            self.app.close_chart_window()
            self.assertIsNone(self.app._chart_window)

    def test_chart_window_scrolls_over_dynamic_images_and_controls(self):
        self._wait_for_idle()
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("Hemlock Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        from PIL import Image

        image_buffer = io.BytesIO()
        Image.new("RGB", (1600, 1200), color="#304050").save(image_buffer, format="PNG")
        image = image_buffer.getvalue()

        def render(*_args, **_kwargs):
            return {
                "rows_plotted": 1,
                "charts": ("first.png", "second.png"),
                "warnings": (),
                "images": {"first.png": image, "second.png": image},
            }

        with patch("swu.gui.plot_snapshot", side_effect=render):
            self.app.open_chart_window()
            self._wait_for_idle()
            self.app._chart_columns_var.set("1")
            self.app._render_chart_gallery()
            self.root.update()

            first_card = self.app._chart_gallery_frame.winfo_children()[0]
            image_label = next(
                child for child in first_card.winfo_children()
                if isinstance(child, ttk.Label) and child.cget("image")
            )
            self.assertGreater(
                self.app._chart_canvas.cget("scrollregion").count(" "), 0
            )
            self.app._chart_canvas.yview_moveto(0)
            before = self.app._chart_canvas.yview()
            image_label.event_generate("<MouseWheel>", x=8, y=8, delta=-120)
            self.root.update()
            self.assertGreater(
                self.app._chart_canvas.yview()[0], before[0],
                "wheel over the dynamically rendered chart image should scroll the gallery",
            )

            self.app._chart_canvas.yview_moveto(0)
            before = self.app._chart_canvas.yview()
            self.app._chart_combo.event_generate("<MouseWheel>", x=8, y=8, delta=-120)
            self.root.update()
            self.assertGreater(
                self.app._chart_canvas.yview()[0], before[0],
                "wheel over chart controls should use the gallery fallback target",
            )

            canvas = self.app._chart_canvas
            canvas.yview_moveto(0)
            before = canvas.yview()
            image_label.event_generate("<Button-5>", x=8, y=8)
            self.root.update()
            self.assertGreater(canvas.yview()[0], before[0])

            chart_window = self.app._chart_window
            canvas.yview_moveto(0)
            canvas.xview_moveto(0)
            self.root.update()
            overlay = tk.Toplevel(self.root)
            overlay.geometry(
                f"{chart_window.winfo_width()}x{chart_window.winfo_height()}"
                f"+{chart_window.winfo_rootx()}+{chart_window.winfo_rooty()}"
            )
            self.root.update()
            overlap = tk.Canvas(overlay, width=80, height=80)
            overlap.place(
                x=image_label.winfo_rootx() - overlay.winfo_rootx(),
                y=image_label.winfo_rooty() - overlay.winfo_rooty(),
            )
            overlap.configure(scrollregion=(0, 0, 80, 800))
            self.app._register_scroll_widget(overlap, overlap)
            overlay.lower()
            chart_window.lift()
            self.root.update()

            canvas.yview_moveto(0)
            overlap.yview_moveto(0)
            before = canvas.yview()
            image_label.event_generate("<MouseWheel>", x=8, y=8, delta=-120)
            self.root.update()
            self.assertGreater(canvas.yview()[0], before[0])
            self.assertEqual(overlap.yview()[0], 0.0)
            overlay.destroy()

    def test_chart_window_filters_share_state_and_reject_stale_dialogs(self):
        self._wait_for_idle()
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("First Deck")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        first_snapshot_id = self.app._selected_snapshot_id
        chart_calls = []

        def render(snapshot_id, output_dir=None, filters=None, **_kwargs):
            chart_calls.append((snapshot_id, filters))
            return {
                "rows_plotted": 1,
                "charts": ("example.png",),
                "warnings": (),
                "images": {},
            }

        with patch("swu.gui.plot_snapshot", side_effect=render):
            self.app.open_chart_window()
            self._wait_for_idle()
            self.assertEqual(
                set(self.app._chart_filter_buttons),
                {"leader", "base", "aspect", "opponent"},
            )

            self.app._chart_filter_buttons["leader"].invoke()
            leader_dialog = self.app._selection_dialog_window
            self.assertEqual(str(leader_dialog.transient()), str(self.app._chart_window))
            self.app._selection_dialog_deselect_all.invoke()
            self.app._selection_dialog_variables[
                "Luke Skywalker | Jedi Knight"
            ].set(True)
            self.app._selection_dialog_apply.invoke()
            self._wait_for_idle()
            self.assertEqual(
                self.app._analysis_filter_selections["leader"],
                ("Luke Skywalker | Jedi Knight",),
            )
            self.assertEqual(
                chart_calls[-1][1],
                {"leader": ("Luke Skywalker | Jedi Knight",)},
            )
            self.assertEqual(self.app.filter_vars["leader"].get(), "1 selected")
            self.app._chart_clear_filters_button.invoke()
            self._wait_for_idle()
            self.assertEqual(self.app._analysis_filter_selections, {})
            self.assertEqual(self.app.filter_vars["leader"].get(), "All")
            self.assertEqual(chart_calls[-1][1], {})

            second_csv = self._write_personal_csv(self.directory / "Second Deck.csv")
            second = import_karabast(
                second_csv,
                "Second Deck",
                database_path=self.analysis_path,
                leader_lookup={},
                base_lookup={},
            )
            self.app.refresh_snapshots()
            self.app.select_snapshot(second.snapshot_id)
            self.app._chart_filter_buttons["base"].invoke()
            stale_dialog = self.app._selection_dialog_window
            self.app._selection_dialog_deselect_all.invoke()
            self.app._selection_dialog_variables["Cunning Base"].set(True)
            self.app.select_snapshot(first_snapshot_id)
            self.app._selection_dialog_apply.invoke()
            self.assertEqual(self.app._selected_snapshot_id, first_snapshot_id)
            self.assertNotIn("base", self.app._analysis_filter_selections)
            self.assertIn("selection changed", self.app.status_var.get().casefold())
            self.assertFalse(stale_dialog.winfo_exists())

            self.app._chart_filter_buttons["opponent"].invoke()
            opponent_dialog = self.app._selection_dialog_window
            self.assertEqual(str(opponent_dialog.transient()), str(self.app._chart_window))
            self.app._selection_dialog_deselect_all.invoke()
            opponent = next(iter(self.app._selection_dialog_variables))
            self.app._selection_dialog_variables[opponent].set(True)
            self.app._selection_dialog_apply.invoke()
            self._wait_for_idle()
            self.assertEqual(self.app._analysis_filter_selections["opponent"], (opponent,))
            self.assertEqual(chart_calls[-1][1], {"opponent": (opponent,)})

            self.app._chart_filter_buttons["base"].invoke()
            opponent_dialog = self.app._selection_dialog_window
            self.app.close_chart_window()
            self.assertFalse(opponent_dialog.winfo_exists())

    def test_chart_preview_discards_stale_render_and_clears_empty_filter_results(self):
        self._wait_for_idle()
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("Hemlock Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        first_started = threading.Event()
        release_first = threading.Event()
        calls = []
        image = self._png_pixel()

        def render(snapshot_id, output_dir=None, filters=None, **_kwargs):
            calls.append((snapshot_id, output_dir, filters))
            if len(calls) == 1:
                first_started.set()
                release_first.wait(5)
                return {
                    "rows_plotted": 2,
                    "charts": ("win_rate_by_leader.png",),
                    "warnings": (),
                    "images": {"win_rate_by_leader.png": image},
                }
            raise ValueError("No opponent rows match the active filters")

        with patch("swu.gui.plot_snapshot", side_effect=render):
            self.app.open_chart_window()
            self.assertTrue(first_started.wait(5), "initial plot did not start")
            luke = next(value for value in self.app._filter_choices["leader"] if value.startswith("Luke"))
            command = next(value for value in self.app._filter_choices["base"] if "Command" in value)
            self.app._apply_analysis_filter("leader", [luke])
            self.app._apply_analysis_filter("base", [command])
            release_first.set()
            self._wait_for_idle()

        self.assertEqual(len(calls), 2)
        self.assertEqual(
            calls[-1][2], {"leader": (luke,), "base": (command,)}
        )
        self.assertEqual(self.app._chart_images, {})
        self.assertIn("No opponent rows match", self.app._chart_status_var.get())

    def test_analysis_filter_menu_applies_and_restores_saved_selections(self):
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("Hemlock Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        snapshot_id = self.app._selected_snapshot_id

        self.app._open_analysis_filter("leader")
        self.app._selection_dialog_deselect_all.invoke()
        self.app._selection_dialog_variables["Luke Skywalker | Jedi Knight"].set(True)
        self.app._selection_dialog_apply.invoke()
        self.assertEqual(self.app._last_summary.wins, 3)
        saved = json.loads((self.directory / "gui_preferences.json").read_text(encoding="utf-8"))
        self.assertEqual(
            saved["analysis_filters"][str(snapshot_id)]["leader"],
            ["Luke Skywalker | Jedi Knight"],
        )

        second_root = tk.Tk()
        second_root.withdraw()
        second_app = gui.SWUAnalysisApp(
            second_root,
            analysis_database_path=self.analysis_path,
            card_database_path=self.card_path,
        )
        try:
            deadline = time.monotonic() + 10
            while second_app._busy and time.monotonic() < deadline:
                second_root.update()
                time.sleep(0.01)
            second_app.select_snapshot(snapshot_id)
            self.assertEqual(second_app._last_summary.wins, 3)
            self.assertEqual(second_app.filter_vars["leader"].get(), "1 selected")
        finally:
            second_app.close()

    def test_clear_analysis_filters_is_snapshot_scoped_and_persistent(self):
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("First Deck")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        first_snapshot_id = self.app._selected_snapshot_id
        self.app._apply_analysis_filter("base", ["Command Base"])
        first_breakdown_filter = f"{first_snapshot_id}|Opponent matchups|wins"
        self.app._breakdown_column_filters[first_breakdown_filter] = ("2",)

        second_csv = self._write_personal_csv(self.directory / "Second Deck.csv")
        self.app.personal_file_var.set(str(second_csv))
        self.app.deck_var.set("Second Deck")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        second_snapshot_id = self.app._selected_snapshot_id
        second_breakdown_filter = f"{second_snapshot_id}|Opponent matchups|wins"
        self.app._breakdown_column_filters[second_breakdown_filter] = ("3",)
        self.app._apply_analysis_filter("leader", ["Luke Skywalker | Jedi Knight"])
        self.assertEqual(self.app._last_summary.wins, 3)

        self.assertTrue(self.app.clear_analysis_filters())
        self.assertEqual(self.app._last_summary.wins, 5)
        self.assertTrue(all(variable.get() == gui.ALL_FILTERS for variable in self.app.filter_vars.values()))
        self.assertIn(first_breakdown_filter, self.app._breakdown_column_filters)
        self.assertNotIn(second_breakdown_filter, self.app._breakdown_column_filters)
        saved = json.loads((self.directory / "gui_preferences.json").read_text(encoding="utf-8"))
        self.assertEqual(
            saved["analysis_filters"][str(first_snapshot_id)]["base"], ["Command Base"]
        )
        self.assertEqual(saved["analysis_filters"][str(second_snapshot_id)], {})
        self.assertEqual(set(saved["breakdown_column_filters"]), {first_breakdown_filter})

    def test_hri_comparison_shows_attribution_compatibility_and_exports(self):
        self.assertEqual(self.app.hri_import_form.winfo_manager(), "")
        self.app._toggle_hri_setup()
        self.assertEqual(self.app.hri_import_form.winfo_manager(), "pack")
        self.app._toggle_hri_setup()
        self.assertEqual(self.app.hri_import_form.winfo_manager(), "")
        personal_path = self.directory / "matchups.csv"
        personal_path.write_text(
            "OpponentLeader,OpponentBase,Wins,Losses\n"
            "Luke Skywalker | Jedi Knight,Cunning Base,5,3\n",
            encoding="utf-8",
        )
        self.app.personal_file_var.set(str(personal_path))
        self.app.deck_var.set("Darth Vader Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()

        matchup_path, cards_path, metas_path = self._write_hri_fixture()
        self.app.hri_matchup_path_var.set(str(matchup_path))
        self.app.hri_cards_path_var.set(str(cards_path))
        self.app.hri_metas_path_var.set(str(metas_path))
        self.assertTrue(self.app.import_hri())
        self._wait_for_idle()
        self.assertEqual(
            len(self.app.benchmark_tree.get_children()), 1, self.app.status_var.get()
        )
        benchmark_item = self.app.benchmark_tree.get_children()[0]
        self.assertEqual(self.app.benchmark_tree.selection(), (benchmark_item,))
        self.assertEqual(self.app.compare_meta_var.get(), "")
        meta_options = self.app.compare_meta_combo.cget("values")
        self.assertTrue(meta_options)
        self.app.compare_meta_var.set(meta_options[0])
        self.assertIn("Darth Vader | Dark Lord", self.app._hri_leader_options)
        self.assertIn("Data Vault", self.app._hri_base_options)
        self.app.personal_leader_var.set("Darth Vader | Dark Lord")
        self.app.personal_base_var.set("Data Vault")
        result = self.app.compare_hri()
        self.assertTrue(result.available)
        self.assertEqual(result.outcome_unit, "game")
        self.assertIsNotNone(result.overall)
        self.assertEqual(result.overall.hri_wins, 20)
        self.assertEqual(result.overall.hri_losses, 18)
        self.assertIn("game", self.app.hri_overall_tree.heading("hri_wins", "text").casefold())
        self.assertEqual(len(self.app.hri_overall_tree.get_children()), 1)
        self.assertEqual(len(self.app.comparison_tree.get_children()), 1)
        self.assertIn("Attribution", self.app.hri_details_var.get())
        self.assertIn("CC BY 4.0", self.app.hri_details_var.get())
        self.assertIn("https://hri.gg/data", self.app.hri_details_var.get())
        self.assertIn("95% Wilson", self.app.comparison_tree.heading("personal_ci", "text"))

        output_path = self.directory / "comparison.csv"
        self.app._export_hri_to(output_path)
        with output_path.open("r", encoding="utf-8", newline="") as exported:
            rows = list(csv.DictReader(exported))
        self.assertEqual([row["scope"] for row in rows], ["overall", "matchup"])
        self.assertEqual(rows[0]["outcome_unit"], "game")
        self.assertEqual(rows[0]["attribution"], gui.HRI_ATTRIBUTION)
        self.assertEqual(rows[0]["license"], gui.HRI_LICENSE)

        self._make_snapshot_match_source()
        match_result = self.app.compare_hri()
        self.assertTrue(match_result.available)
        self.assertEqual(match_result.outcome_unit, "match")
        self.assertEqual(match_result.overall.hri_draws, 1)
        self.assertIn("match", self.app.comparison_tree.heading("hri_n", "text").casefold())

    def test_hri_library_controls_explain_source_and_manual_file_names(self):
        self.assertIn("Holocron Rating Index", self.app.hri_intro_label.cget("text"))
        self.assertIn("CC BY 4.0", " ".join(
            child.cget("text") for child in self.app.hri_tab.winfo_children()[0].winfo_children()
            if isinstance(child, ttk.Label)
        ))
        self.assertIn("Required credit", " ".join(
            child.cget("text") for child in self.app.hri_tab.winfo_children()[0].winfo_children()
            if isinstance(child, ttk.Label)
        ))
        self.assertIn("archetype_matchup_pair_stats.csv", self.app.hri_file_instructions_label.cget("text"))
        self.assertIn("archetype_cards.csv", self.app.hri_file_instructions_label.cget("text"))
        self.assertIn("metas.csv", self.app.hri_file_instructions_label.cget("text"))
        self.assertIn("manifest.json", self.app.hri_file_instructions_label.cget("text"))
        self.assertEqual(self.app.hri_import_form.winfo_manager(), "")
        self.app.hri_setup_button.invoke()
        self.assertEqual(self.app.hri_import_form.winfo_manager(), "pack")

        with patch.object(gui.webbrowser, "open", return_value=True) as open_browser:
            self.app.hri_open_data_button.invoke()
        open_browser.assert_called_once_with("https://hri.gg/data")

    def test_hri_uses_loaded_deck_list_identity_without_manual_leader_or_base_entry(self):
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("Darth Vader Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        snapshot_id = self.app._selected_snapshot_id

        self.assertTrue(self.app.open_deck_window())
        self.app._show_decklist(Decklist(
            name="Current Vader Deck",
            author="Tester",
            cards=(
                DeckCard("Leader", "TST_001", 1, name="Darth Vader", subtitle="Dark Lord", resolution="Resolved"),
                DeckCard("Base", "TST_002", 1, name="Data Vault", resolution="Resolved"),
            ),
            source="https://swudb.com/deck/example",
            retrieved_at="2026-12-13T14:00:00+00:00",
        ))
        self.assertEqual(self.app._deck_identity_by_snapshot[str(snapshot_id)]["leader"], "Darth Vader | Dark Lord")
        self.assertEqual(self.app._deck_identity_by_snapshot[str(snapshot_id)]["base"], "Data Vault")

        matchup_path, cards_path, metas_path = self._write_hri_fixture()
        benchmark = import_hri_csv(
            matchup_path,
            cards_path=cards_path,
            metas_path=metas_path,
            database_path=self.analysis_path,
        )
        item_id = str(benchmark.benchmark_id)
        self.app._on_hri_imported(benchmark)
        self.app.benchmark_tree.selection_set(item_id)
        self.app._on_benchmark_selected()
        self.app.compare_meta_var.set(self.app.compare_meta_combo.cget("values")[0])
        self.app._update_comparison_identity_controls()

        self.assertIn("Current deck list", self.app.compare_identity_var.get())
        self.assertEqual(self.app.compare_leader_combo.winfo_manager(), "")
        self.assertEqual(self.app.compare_base_combo.winfo_manager(), "")
        self.assertEqual(self.app.personal_leader_var.get(), "Darth Vader | Dark Lord")
        self.assertEqual(self.app.personal_base_var.get(), "Data Vault")
        self.assertTrue(self.app.compare_hri().available)

    def test_hri_library_download_works_without_snapshot_and_does_not_compare(self):
        matchup_path, cards_path, metas_path = self._write_hri_fixture()
        benchmark = import_hri_csv(
            matchup_path,
            cards_path=cards_path,
            metas_path=metas_path,
            database_path=self.analysis_path,
        )
        self.assertIsNone(self.app._selected_snapshot_id)

        with patch.object(gui, "download_latest_hri_benchmark", return_value=benchmark) as download, patch.object(
            gui.messagebox, "askyesno"
        ) as confirmation, patch.object(self.app, "compare_hri") as compare:
            self.app.hri_refresh_button.invoke()
            self._wait_for_idle()

        download.assert_called_once_with(database_path=self.analysis_path)
        confirmation.assert_not_called()
        compare.assert_not_called()
        self.assertEqual(
            self.app.benchmark_tree.selection(), (str(benchmark.benchmark_id),)
        )
        self.assertTrue(self.app.compare_meta_combo.cget("values"))
        self.assertEqual(self.app.comparison_tree.get_children(), ())
        self.assertIn("period to compare", self.app.status_var.get().casefold())

    def test_hri_library_download_remains_available_for_karabast_and_duplicate(self):
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("Hemlock Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        selected_snapshot = self.app._selected_snapshot_id

        matchup_path, cards_path, metas_path = self._write_hri_fixture()
        import_hri_csv(
            matchup_path,
            cards_path=cards_path,
            metas_path=metas_path,
            database_path=self.analysis_path,
        )
        duplicate = import_hri_csv(
            matchup_path,
            cards_path=cards_path,
            metas_path=metas_path,
            database_path=self.analysis_path,
        )
        self.assertTrue(duplicate.duplicate)

        with patch.object(gui, "download_latest_hri_benchmark", return_value=duplicate) as download, patch.object(
            gui.messagebox, "askyesno"
        ) as confirmation, patch.object(self.app, "compare_hri") as compare:
            self.app.hri_refresh_button.invoke()
            self._wait_for_idle()

        download.assert_called_once_with(database_path=self.analysis_path)
        confirmation.assert_not_called()
        compare.assert_not_called()
        self.assertEqual(self.app._selected_snapshot_id, selected_snapshot)
        self.assertIn("exact duplicate", self.app.status_var.get())
        self.assertIn("matching game or match counts", self.app.status_var.get())

    def test_hri_library_download_reports_failures_and_blocks_concurrent_imports(self):
        self._wait_for_idle()
        matchup_path, cards_path, metas_path = self._write_hri_fixture()
        benchmark = import_hri_csv(
            matchup_path,
            cards_path=cards_path,
            metas_path=metas_path,
            database_path=self.analysis_path,
        )
        self.app.refresh_benchmarks()
        previous_rows = self.app.benchmark_tree.get_children()

        started = threading.Event()
        release = threading.Event()
        self.assertTrue(self.app._start_background(
            "Waiting for a test operation…",
            lambda: (started.set(), release.wait(2)),
            lambda _result: None,
        ))
        self.assertTrue(started.wait(1))
        with patch.object(gui, "download_latest_hri_benchmark") as download:
            self.assertFalse(self.app.refresh_hri_library())
            download.assert_not_called()
        release.set()
        self._wait_for_idle()

        with patch.object(
            gui, "download_latest_hri_benchmark", side_effect=RuntimeError("network unavailable")
        ) as download:
            self.app.hri_refresh_button.invoke()
            self._wait_for_idle()

        download.assert_called_once_with(database_path=self.analysis_path)
        self.assertIn("network unavailable", self.app.status_var.get())
        self.assertEqual(self.app.benchmark_tree.get_children(), previous_rows)
        self.assertEqual(previous_rows, (str(benchmark.benchmark_id),))

    def test_latest_hri_poll_is_confirmed_and_offers_hri_identity_choices(self):
        personal_path = self._write_personal_csv()
        self.app.personal_file_var.set(str(personal_path))
        self.app.deck_var.set("Darth Vader Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        matchup_path, cards_path, metas_path = self._write_hri_fixture()
        benchmark = import_hri_csv(
            matchup_path,
            cards_path=cards_path,
            metas_path=metas_path,
            database_path=self.analysis_path,
        )

        with patch.object(gui.messagebox, "askyesno", return_value=False) as confirmation, patch.object(
            gui, "download_latest_hri_benchmark"
        ) as download:
            self.assertFalse(self.app.poll_hri_for_selected_snapshot())
            confirmation.assert_called_once()
            download.assert_not_called()
        self.assertIn("no network request", self.app.status_var.get())

        with patch.object(gui.messagebox, "askyesno", return_value=True), patch.object(
            gui, "download_latest_hri_benchmark", return_value=benchmark
        ) as download:
            self.assertTrue(self.app.poll_hri_for_selected_snapshot())
            self._wait_for_idle()
            download.assert_called_once_with(database_path=self.analysis_path)

        self.assertEqual(
            self.app.summary_pages.select(), str(self.app.snapshot_benchmark_page)
        )
        self.assertIn("Latest HRI data is ready", self.app.hri_summary_var.get())
        self.app.personal_leader_var.set("Darth Vader | Dark Lord")
        self.app.personal_base_var.set("Data Vault")
        result = self.app.compare_hri()
        self.assertTrue(result.available)
        self.assertIn("COMPARISON AVAILABLE", self.app.hri_summary_var.get())
        self.assertEqual(len(self.app.comparison_tree.get_children()), 1)

    def test_latest_hri_poll_is_blocked_while_analysis_write_is_active(self):
        self.app.personal_file_var.set(str(self._write_personal_csv()))
        self.app.deck_var.set("Darth Vader Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        self._make_snapshot_match_source()
        self.app.personal_leader_var.set("Darth Vader | Dark Lord")
        self.app.personal_base_var.set("Data Vault")

        self.app._active_operations.add("analysis")
        with patch.object(gui.messagebox, "askyesno", return_value=True), patch.object(
            gui, "download_latest_hri_benchmark"
        ) as download:
            self.assertFalse(self.app.poll_hri_for_selected_snapshot())
            download.assert_not_called()
        self.app._active_operations.remove("analysis")

    def test_card_catalog_load_is_local_and_searchable(self):
        import_export(self._api_payload(), self.card_path)
        self.assertTrue(self.app.load_catalog())
        self._wait_for_idle()
        self.assertEqual(len(self.app.card_tree.get_children()), 2)
        self.assertIn("Showing 2 of 2", self.app.catalog_status_var.get())
        self.assertIn("Catalog.FrontText", self.app.card_tree.cget("columns"))
        self.assertIn("Catalog.BackText", self.app.card_tree.cget("columns"))
        self.app.catalog_query_var.set("luke")
        self.app._render_cards()
        self.assertEqual(len(self.app.card_tree.get_children()), 1)
        columns = self.app.card_tree.cget("columns")
        name_index = columns.index("Catalog.Name")
        self.assertEqual(
            self.app.card_tree.item(self.app.card_tree.get_children()[0], "values")[name_index],
            "Luke Skywalker",
        )
        self.app.catalog_query_var.set("*deal*damage*")
        self.app._render_cards()
        self.assertEqual(len(self.app.card_tree.get_children()), 1)
        self.app.catalog_query_var.set("*may play a card*")
        self.app._render_cards()
        self.assertEqual(len(self.app.card_tree.get_children()), 1)
        self.app.catalog_query_var.set("*no matching rules*")
        self.app._render_cards()
        self.assertEqual(len(self.app.card_tree.get_children()), 0)

    def test_column_chooser_text_search_preserves_hidden_and_visible_choices(self):
        import_export(self._api_payload(), self.card_path)
        self.app.load_catalog()
        self._wait_for_idle()
        chooser = self.app._open_catalog_column_chooser()
        self.assertIsNotNone(chooser)
        self.assertIn("Catalog.FrontText", self.app._catalog_column_variables)
        self.app._catalog_column_search_var.set("Catalog.BackText")
        self.assertEqual(self.app._catalog_column_search_status_var.get(), "2 matching column(s)")
        self.assertEqual(len(self.app._catalog_column_variables), len(self.app._catalog_columns))
        self.assertTrue(self.app._catalog_column_variables["Catalog.Name"].get())
        self.assertTrue(self.app._catalog_column_variables["Catalog.BackText"].get())
        chooser.destroy()

    def test_selected_file_defaults_deck_name_and_existing_snapshot_can_be_renamed(self):
        source = self._write_personal_csv(self.directory / "Hemlock Blue typo.csv")
        self.app.personal_file_var.set(str(source))
        self.app._on_personal_file_selected()
        self.assertEqual(self.app.deck_var.get(), "Hemlock Blue typo")

        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        snapshot_id = self.app._selected_snapshot_id
        self.app.deck_var.set("Hemlock Blue corrected")
        self.assertTrue(self.app.rename_selected_snapshot())
        self.assertEqual(
            self.app._snapshots_by_id[snapshot_id]["deck_id"], "Hemlock Blue corrected"
        )
        self.assertIn("Renamed snapshot", self.app.status_var.get())

    def test_catalog_column_filter_dialog_and_filters_persist(self):
        import_export(self._api_payload(), self.card_path)
        self.assertTrue(self.app.load_catalog())
        self._wait_for_idle()
        self.assertTrue(self.app.card_tree.bind("<Button-3>"))
        self.root.deiconify()
        self.app.notebook.select(self.app.catalog_tab)
        self.root.update()
        columns = self.app.card_tree.cget("columns")
        type_column_index = columns.index("Catalog.Type")
        type_column_x = sum(
            self.app.card_tree.column(column, "width") for column in columns[:type_column_index]
        ) + 20
        event = SimpleNamespace(widget=self.app.card_tree, x=type_column_x, y=5)
        self.assertEqual(self.app.card_tree.identify_region(event.x, event.y), "heading")
        self.assertEqual(self.app._on_catalog_right_click(event), "break")

        dialog = self.app._selection_dialog_window
        self.app._selection_dialog_search_var.set("lead")
        self.assertEqual(set(self.app._selection_dialog_variables), {"Leader"})
        self.app._selection_dialog_search_var.set("")
        self.app._selection_dialog_select_all.invoke()
        self.assertTrue(all(variable.get() for variable in self.app._selection_dialog_variables.values()))
        self.app._selection_dialog_deselect_all.invoke()
        self.assertFalse(any(variable.get() for variable in self.app._selection_dialog_variables.values()))
        self.app._selection_dialog_variables["Leader"].set(True)
        self.app._selection_dialog_apply.invoke()
        self.assertTrue(dialog.winfo_exists() == 0)
        self.assertEqual(self.app._catalog_value_filters["Catalog.Type"], ("Leader",))
        self.assertEqual(len(self.app.card_tree.get_children()), 1)
        saved = json.loads((self.directory / "gui_preferences.json").read_text(encoding="utf-8"))
        self.assertEqual(saved["catalog_value_filters"]["Catalog.Type"], ["Leader"])

    def test_catalog_toolbar_filters_allow_multiple_values_and_clear_together(self):
        self._install_filter_test_catalog()
        self.assertEqual(len(self.app.card_tree.get_children()), 4)

        self._select_catalog_values("Catalog.Type", ("Leader", "Base"))
        self.assertEqual(len(self.app.card_tree.get_children()), 3)
        self.assertEqual(self.app._catalog_filter_vars["Catalog.Type"].get(), "Type: 2 selected")

        luke = next(card for card in self.app._display_cards if card["Catalog.Name"] == "Luke Skywalker")
        luke_sets = self.app._catalog_field_values(luke, "Catalog.Set")
        self.assertEqual(set(luke_sets), {"PROMO", "SOR"})
        self._select_catalog_values("Catalog.Set", luke_sets)
        self.assertEqual(len(self.app.card_tree.get_children()), 2)

        self._select_catalog_values("Catalog.Aspects", ("Heroism", "Cunning"))
        self.assertEqual(len(self.app.card_tree.get_children()), 2)
        saved = json.loads((self.directory / "gui_preferences.json").read_text(encoding="utf-8"))
        self.assertEqual(saved["catalog_value_filters"]["Catalog.Type"], ["Base", "Leader"])
        self.assertEqual(saved["catalog_value_filters"]["Catalog.Set"], ["PROMO", "SOR"])
        self.assertEqual(saved["catalog_value_filters"]["Catalog.Aspects"], ["Cunning", "Heroism"])

        self.app._open_catalog_column_filter("Catalog.Aspects")
        self.assertTrue(self.app._selection_dialog_variables["Heroism"].get())
        self.assertTrue(self.app._selection_dialog_variables["Cunning"].get())
        self.assertFalse(self.app._selection_dialog_variables["Vigilance"].get())
        self.app._selection_dialog_window.destroy()

        self.app.catalog_query_var.set("no matching card")
        self.app._render_cards()
        self.assertEqual(len(self.app.card_tree.get_children()), 0)
        self.assertTrue(self.app.clear_catalog_filters())
        self.assertEqual(self.app.catalog_query_var.get(), "")
        self.assertEqual(self.app._catalog_value_filters, {})
        self.assertEqual(len(self.app.card_tree.get_children()), 4)
        self.assertTrue(all(variable.get().endswith(": All") for variable in self.app._catalog_filter_vars.values()))
        saved = json.loads((self.directory / "gui_preferences.json").read_text(encoding="utf-8"))
        self.assertEqual(saved["catalog_value_filters"], {})

    def test_wheel_scroll_routes_to_tree_under_pointer(self):
        self.root.deiconify()
        for index in range(40):
            self.app.snapshot_tree.insert("", "end", values=(index, "Deck", "file.csv", "today", 1))
        self.root.update()
        tree = self.app.snapshot_tree
        tree.yview_moveto(0)
        before = tree.yview()
        self.app._on_mousewheel(
            SimpleNamespace(
                x_root=tree.winfo_rootx() + 10,
                y_root=tree.winfo_rooty() + 10,
                delta=-120,
                state=0,
            )
        )
        self.assertGreater(tree.yview()[0], before[0])

        import_export(self._api_payload(), self.card_path)
        self.assertTrue(self.app.load_catalog())
        self._wait_for_idle()
        self.app.notebook.select(self.app.catalog_tab)
        self.root.update()
        self.app.card_tree.xview_moveto(0)
        before = self.app.card_tree.xview()
        card_tree = self.app.card_tree
        self.app._on_mousewheel(
            SimpleNamespace(
                x_root=card_tree.winfo_rootx() + 10,
                y_root=card_tree.winfo_rooty() + 10,
                delta=-120,
                state=0x0001,
            )
        )
        self.assertGreater(card_tree.xview()[0], before[0])

    def test_catalog_groups_only_matching_printings_and_can_show_each_printing(self):
        cards = [
            {
                "uuid": "printing-standard", "id": "SOR_005", "name": "Luke Skywalker",
                "subtitle": "Faithful Friend", "setCode": "SOR", "cardNumber": "005",
                "type": "Leader", "aspects": ["Heroism", "Vigilance"],
                "text": "Same rules text", "variantType": "Standard",
            },
            {
                "uuid": "printing-hyperspace", "id": "SOR_005", "name": "Luke Skywalker",
                "subtitle": "Faithful Friend", "setCode": "SOR", "cardNumber": "005",
                "type": "Leader", "aspects": ["Heroism", "Vigilance"],
                "text": "Same rules text", "variantType": "Hyperspace",
            },
            {
                "uuid": "printing-promo", "id": "SOR_005", "name": "Luke Skywalker",
                "subtitle": "Faithful Friend", "setCode": "PROMO", "cardNumber": "P-001",
                "type": "Leader", "aspects": ["Heroism", "Vigilance"],
                "text": "Same rules text", "variantType": "Promo",
            },
            {
                "uuid": "printing-other-text", "id": "SOR_005", "name": "Luke Skywalker",
                "subtitle": "Faithful Friend", "setCode": "SOR", "cardNumber": "005",
                "type": "Leader", "aspects": ["Heroism", "Vigilance"],
                "text": "Different rules text", "variantType": "Promo",
            },
        ]
        import_export(
            {"cards": cards, "sets": [{"setCode": "SOR", "name": "Spark of Rebellion"}],
             "meta": {"totalCards": 4, "totalSets": 1}},
            self.card_path,
        )
        self.assertTrue(self.app.load_catalog())
        self._wait_for_idle()
        self.assertEqual(len(self.app.card_tree.get_children()), 2)
        self.assertIn("Catalog.Printings", self.app.card_tree.cget("columns"))
        grouped_values = self.app.card_tree.item(self.app.card_tree.get_children()[0], "values")
        columns = self.app.card_tree.cget("columns")
        self.assertIn("PROMO", grouped_values[columns.index("Catalog.Set")])
        self.assertIn("SOR #005 (Standard)", grouped_values[columns.index("Database.set_card_pairs")])
        self.assertIn("PROMO #P-001 (Promo)", grouped_values[columns.index("Database.set_card_pairs")])
        self.assertTrue(any("Hyperspace" in value for item in self.app.card_tree.get_children()
                            for value in self.app.card_tree.item(item, "values")))
        self.assertTrue(any("PROMO" in value for item in self.app.card_tree.get_children()
                            for value in self.app.card_tree.item(item, "values")))

        self.app.catalog_group_variants_var.set(False)
        self.app._on_catalog_grouping_changed()
        self.assertEqual(len(self.app.card_tree.get_children()), 4)

    def test_legality_filters_reprints_suspensions_and_editable_rules(self):
        self._wait_for_idle()

        def card(name, subtitle, set_code, number, printing_id, text="Shared rules"):
            return {
                "Database.name": name,
                "Database.subtitle": subtitle,
                "Database.card_type": "Unit",
                "Database.set_code": set_code,
                "Database.collector_number": number,
                "Database.printing_id": printing_id,
                "Catalog.Name": name,
                "Catalog.Subtitle": subtitle,
                "Catalog.Type": "Unit",
                "Catalog.Set": set_code,
                "Catalog.Number": number,
                "Catalog.Aspects": ("Heroism", "Vigilance"),
                "Catalog.FrontText": text,
                "Catalog.VariantType": "Standard" if set_code == "SHD" else "Hyperspace Foil",
                "Source.uuid": printing_id,
                "Source.id": f"source-{printing_id}",
            }

        cards = [
            card("Veteran Pilot", "Frontier", "SHD", "001", "old-printing"),
            card("Veteran Pilot", "Frontier", "JTL", "042", "reprint"),
            card("Rotated Card", "Only Printing", "SOR", "002", "rotated"),
            card("Data Vault", None, "JTL", "024", "data-vault"),
            card("No Set Record", None, None, None, "unknown"),
        ]
        self.app._on_catalog_loaded(cards)

        def rows_by_name():
            columns = self.app.card_tree.cget("columns")
            rows = {}
            for item in self.app.card_tree.get_children(""):
                values = self.app.card_tree.item(item, "values")
                rows[values[columns.index("Catalog.Name")]] = dict(zip(columns, values))
            return rows

        rows = rows_by_name()
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows["Veteran Pilot"]["Legality.Premier"], "Legal")
        self.assertIn("SHD #001", rows["Veteran Pilot"]["Database.set_card_pairs"])
        self.assertIn("JTL #042", rows["Veteran Pilot"]["Database.set_card_pairs"])
        self.assertEqual(rows["Rotated Card"]["Legality.Premier"], "Outside Premier set pool")
        self.assertEqual(rows["No Set Record"]["Legality.Premier"], "Unknown")
        self.assertEqual(rows["Data Vault"]["Legality.Eternal"], "Suspended")

        self.app._catalog_legality_vars["premier"].set(True)
        self.app._on_catalog_legality_filter_changed()
        self.assertEqual(set(rows_by_name()), {"Veteran Pilot", "Data Vault"})
        persisted_filters = json.loads(self.app.preferences_path.read_text(encoding="utf-8"))
        self.assertEqual(persisted_filters["catalog_legal_formats"], ["premier"])
        self.app._catalog_legality_vars["twin_suns"].set(True)
        self.app._catalog_legality_vars["eternal"].set(True)
        self.app._on_catalog_legality_filter_changed()
        self.assertEqual(set(rows_by_name()), {"Veteran Pilot"})
        self.app.clear_catalog_filters()
        self.assertEqual(len(rows_by_name()), 4)

        self._select_catalog_values("Legality.Eternal", ["Suspended"])
        self.assertEqual(set(rows_by_name()), {"Data Vault"})
        self.app.clear_catalog_filters()

        editor = self.app._open_legality_editor()
        fields = self.app._legality_editor_fields
        twin_suns = fields["suspended"]["twin_suns"]
        twin_suns.delete("1.0", "end")
        twin_suns.insert("1.0", "Veteran Pilot | Frontier")
        actions = editor.winfo_children()[-1]
        save_button = next(
            child for child in actions.winfo_children()
            if isinstance(child, ttk.Button) and child.cget("text") == "Save rules"
        )
        save_button.invoke()
        self.root.update()

        self.assertEqual(rows_by_name()["Veteran Pilot"]["Legality.Twin Suns"], "Suspended")
        persisted = json.loads(self.app.preferences_path.read_text(encoding="utf-8"))
        self.assertIn(
            "Veteran Pilot | Frontier",
            persisted["catalog_legality_rules"]["suspended"]["twin_suns"],
        )
        self.app._catalog_legality_vars["twin_suns"].set(True)
        self.app._on_catalog_legality_filter_changed()
        self.assertEqual(set(rows_by_name()), {"Data Vault", "Rotated Card"})

    def test_snapshot_plot_action_passes_active_filters_and_reports_errors(self):
        source = self._write_personal_csv()
        self.app.personal_file_var.set(str(source))
        self.app.deck_var.set("Hemlock Blue")
        self.assertTrue(self.app.import_snapshot())
        self._wait_for_idle()
        self.app._analysis_filter_selections["leader"] = ("Luke Skywalker | Jedi Knight",)
        self.app.filter_vars["leader"].set("1 selected")
        output = self.directory / "charts"
        captured = {}

        def fail_plot(snapshot_id, output_dir, **kwargs):
            captured.update(kwargs)
            raise RuntimeError("plot failed")

        with patch("swu.gui.filedialog.askdirectory", return_value=str(output)):
            with patch("swu.gui.plot_snapshot", side_effect=fail_plot):
                self.assertTrue(self.app.plot_selected_snapshot())
                self._wait_for_idle()

        self.assertEqual(captured["filters"], {"leader": ("Luke Skywalker | Jedi Knight",)})
        self.assertIn("plot failed", self.app.status_var.get())

    def test_personal_import_folder_discovers_supported_files(self):
        self._wait_for_idle()
        source = self._write_personal_csv(self.directory / "outside.csv")
        added = self.app._copy_valid_personal_csv(source)
        invalid = self.app.personal_import_directory / "not-karabast.csv"
        invalid.write_text("leader,wins\nLuke,2\n", encoding="utf-8")
        self.assertEqual(added.parent, self.app.personal_import_directory)

        self.assertTrue(self.app._refresh_personal_files())
        self._wait_for_idle()
        paths = self.app.personal_file_combo.cget("values")
        self.assertIn(str(added), paths)
        self.assertNotIn(str(invalid), paths)
        self.assertIn("1 file(s) need attention", self.app.personal_folder_var.get())

    def test_catalog_auto_load_filters_all_fields_and_persists_columns(self):
        import_export(self._api_payload(), self.card_path)

        second_root = tk.Tk()
        second_root.withdraw()
        second_app = gui.SWUAnalysisApp(
            second_root,
            analysis_database_path=self.analysis_path,
            card_database_path=self.card_path,
        )
        try:
            deadline = time.monotonic() + 10
            while second_app._busy and time.monotonic() < deadline:
                second_root.update()
                time.sleep(0.01)
            second_root.update()
            self.assertFalse(second_app._busy)
            self.assertEqual(len(second_app._cards), 2)
            self.assertIn("Source.uuid", second_app._catalog_columns)
            self.assertIn("Source.cardNumber", second_app._catalog_columns)
            self.assertIn("Database.printing_id", second_app._catalog_columns)

            second_app._open_catalog_column_filter("Catalog.Type")
            second_app._selection_dialog_deselect_all.invoke()
            second_app._selection_dialog_variables["Leader"].set(True)
            second_app._selection_dialog_apply.invoke()
            self.assertEqual(len(second_app.card_tree.get_children()), 1)
            second_app.clear_catalog_filters()
            self.assertEqual(len(second_app.card_tree.get_children()), 2)
            self.assertTrue(
                second_app._apply_catalog_visible_columns(
                    ("Source.uuid", "Catalog.Name"), persist=True
                )
            )
            self.assertEqual(
                tuple(second_app.card_tree.cget("columns")), ("Source.uuid", "Catalog.Name")
            )
            saved = json.loads((self.directory / "gui_preferences.json").read_text(encoding="utf-8"))
            self.assertEqual(saved["catalog_visible_columns"], ["Source.uuid", "Catalog.Name"])
        finally:
            second_app.close()

        corrupted = self.directory / "bad-preferences.json"
        corrupted.write_text("{bad json", encoding="utf-8")
        third_root = tk.Tk()
        third_root.withdraw()
        third_app = gui.SWUAnalysisApp(
            third_root,
            analysis_database_path=self.analysis_path,
            card_database_path=self.card_path,
            preferences_path=corrupted,
        )
        try:
            deadline = time.monotonic() + 10
            while third_app._busy and time.monotonic() < deadline:
                third_root.update()
                time.sleep(0.01)
            third_root.update()
            self.assertIn("Catalog.Name", third_app.card_tree.cget("columns"))
        finally:
            third_app.close()

    def test_background_result_callback_runs_on_tk_main_thread(self):
        callback_threads = []
        main_thread = threading.get_ident()
        self.assertTrue(
            self.app._start_background(
                "Running test work…",
                lambda: threading.get_ident(),
                lambda result: callback_threads.append((threading.get_ident(), result)),
            )
        )
        self._wait_for_idle()
        self.assertEqual(callback_threads, [(main_thread, callback_threads[0][1])])
        self.assertNotEqual(callback_threads[0][1], main_thread)


if __name__ == "__main__":
    unittest.main()