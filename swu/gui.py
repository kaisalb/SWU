"""Star Wars-inspired desktop testing interface for offline SWU analysis."""

import base64
import io
import json
from datetime import datetime
from pathlib import Path
import queue
import shutil
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import webbrowser

from .analysis.common import identity_key
from .analysis.meta import (
    HRI_ATTRIBUTION,
    HRI_DATA_URL,
    HRI_LICENSE,
    compare_snapshot_to_hri,
    download_latest_hri_benchmark,
    import_hri_csv,
    list_hri_benchmarks,
    list_hri_card_options,
    list_hri_metas,
)
from .analysis.imports import parse_karabast_csv
from .analysis.statistics import summarize_snapshot, summarize_snapshots
from .analysis.storage import (
    KARABAST_GAME_UNIT_NOTICE,
    default_analysis_database_path,
    import_karabast,
    list_snapshots,
    rename_snapshot,
)
from .cards import load_card_records, matches_card_query
from .database import default_database_path
from .decklists import (
    SECTIONS, DecklistError, fetch_decklist, load_deck_file, make_deck_qr,
    resolve_decklist, validate_deck_url,
)
from .legality import (
    FORMAT_LABELS,
    annotate_legality,
    build_legality_rules,
    card_identity_key,
    normalize_legality_rules,
)
from .reporting import (
    export_analysis_csv,
    export_hri_comparison_csv,
    plot_snapshot,
    plot_snapshots,
)
from .theme import (
    ASPECT_STYLES,
    PALETTE as COLORS,
    aspect_style,
    aspect_tag,
    configure_ttk_styles,
    create_aspect_badges,
    create_swulab_icons,
    create_swulab_logo,
)


ALL_FILTERS = "All"
DEFAULT_CATALOG_COLUMNS = (
    "Database.printing_count",
    "Database.printing_ids",
    "Database.set_card_pairs",
    "Catalog.Name",
    "Catalog.Subtitle",
    "Catalog.Type",
    "Legality.Premier",
    "Legality.Twin Suns",
    "Legality.Eternal",
    "Catalog.Aspects",
    "Catalog.FrontText",
    "Catalog.BackText",
    "Catalog.Set",
    "Catalog.Number",
    "Catalog.HP",
    "Catalog.VariantType",
    "Catalog.Printings",
)
MAX_FILTER_VALUES_SHOWN = 500
CHART_DESCRIPTIONS = {
    "win_rate_by_leader.png": "Win Rate by Opponent Leader",
    "win_rate_by_leader_aspect.png": "Win Rate by Opponent Leader Aspects",
    "win_rate_by_deck_aspect.png": "Win Rate by Opponent Leader and Base Aspect",
    "aspect_matchup_heatmap.png": "Opponent Game Share by Leader and Base Aspects",
    "popularity_vs_winrate.png": "Opponent Leader Popularity vs. Win Rate",
}


def _chart_description(chart_name):
    filename = Path(str(chart_name)).name
    description = CHART_DESCRIPTIONS.get(filename)
    if description:
        return description
    fallback = Path(filename).stem.replace("_", " ").replace("-", " ").title()
    return fallback or "Unknown Chart"


def _percentage(value):
    return "—" if value is None else f"{value * 100:.1f}%"


def _interval(value):
    if not value:
        return "—"
    return f"{value[0] * 100:.1f}%–{value[1] * 100:.1f}%"


def _display_import_date(value):
    if not value:
        return "—"
    try:
        imported_at = datetime.fromisoformat(value.replace("Z", "+00:00"))
        if imported_at.tzinfo is not None:
            imported_at = imported_at.astimezone()
        return imported_at.strftime("%Y-%m-%d %H:%M")
    except (AttributeError, TypeError, ValueError):
        return str(value)


def maximize_window(window):
    try:
        window.state("zoomed")
        if window.state() == "zoomed":
            return True
    except (AttributeError, tk.TclError):
        pass
    try:
        window.geometry(
            f"{window.winfo_screenwidth()}x{window.winfo_screenheight()}+0+0"
        )
    except (AttributeError, tk.TclError):
        return False
    return False


class SWUAnalysisApp:
    """Tk interface that delegates imports and calculations to dialog-free services."""

    def __init__(
        self, root, analysis_database_path=None, card_database_path=None, preferences_path=None
    ):
        self.root = root
        self.analysis_database_path = Path(
            analysis_database_path or default_analysis_database_path()
        )
        self.card_database_path = Path(card_database_path or default_database_path())
        self.personal_import_directory = self.analysis_database_path.parent / "imports"
        self.preferences_path = Path(
            preferences_path or self.card_database_path.parent / "gui_preferences.json"
        )
        self._gui_preferences = self._read_gui_preferences()
        self._legality_rules = normalize_legality_rules(
            self._gui_preferences.get("catalog_legality_rules")
        )
        saved_legal_formats = self._gui_preferences.get("catalog_legal_formats", [])
        self._catalog_legal_formats = {
            format_key for format_key in saved_legal_formats
            if isinstance(format_key, str) and format_key in FORMAT_LABELS
        } if isinstance(saved_legal_formats, list) else set()
        saved_columns = self._gui_preferences.get("catalog_visible_columns")
        self._catalog_preferences = (
            saved_columns
            if isinstance(saved_columns, list) and saved_columns
            and all(isinstance(item, str) for item in saved_columns)
            else None
        )
        self._catalog_value_filters = self._read_value_filters("catalog_value_filters")
        saved_analysis_filters = self._gui_preferences.get("analysis_filters", {})
        self._analysis_filter_preferences = (
            saved_analysis_filters if isinstance(saved_analysis_filters, dict) else {}
        )
        saved_combined_filters = self._gui_preferences.get("combined_analysis_filters", {})
        self._combined_analysis_filter_preferences = (
            saved_combined_filters if isinstance(saved_combined_filters, dict) else {}
        )
        saved_breakdown_filters = self._gui_preferences.get("breakdown_column_filters", {})
        self._breakdown_column_filters = {
            key: tuple(values)
            for key, values in saved_breakdown_filters.items()
            if isinstance(key, str)
            and isinstance(values, list)
            and values
            and all(isinstance(value, str) for value in values)
        } if isinstance(saved_breakdown_filters, dict) else {}
        self._analysis_filter_selections = {}
        saved_deck_identities = self._gui_preferences.get("deck_identities", {})
        self._deck_identity_by_snapshot = {
            str(snapshot_id): dict(identity)
            for snapshot_id, identity in saved_deck_identities.items()
            if isinstance(snapshot_id, str) and isinstance(identity, dict)
        } if isinstance(saved_deck_identities, dict) else {}
        self._hri_leader_options = {}
        self._hri_base_options = {}
        self._worker_queue = queue.Queue()
        self._busy = False
        self._active_operations = set()
        self._selected_snapshot_id = None
        self._combined_snapshot_ids = None
        self._snapshot_selection_labels = {}
        self._last_summary = None
        self._last_overall_summary = None
        self._last_comparison = None
        self._snapshots_by_id = {}
        self._benchmarks_by_id = {}
        self._metas_by_display = {}
        self._cards = []
        self._catalog_source_cards = []
        self._display_cards = []
        self._catalog_columns = {}
        self._visible_catalog_columns = []
        self._catalog_filter_options = {}
        self._catalog_filter_vars = {}
        self._catalog_legality_vars = {}
        self._filter_choices = {}
        self._selection_dialog_variables = {}
        self._scroll_targets = []
        self._wheel_tag = f"SWUAnalysisWheel{id(self)}"
        self._wheel_bound_toplevels = set()
        self._sort_directions = {}
        self._poll_after_id = None
        self._last_batch_import_results = []
        self._chart_window = None
        self._chart_filter_buttons = {}
        self._chart_filter_vars = {}
        self._chart_clear_filters_button = None
        self._chart_name_var = None
        self._chart_status_var = None
        self._chart_canvas = None
        self._chart_combo = None
        self._chart_images = {}
        self._chart_photo = None
        self._chart_photo_refs = {}
        self._chart_display_vars = {}
        self._chart_visible_names = None
        self._chart_gallery_frame = None
        self._chart_gallery_window_id = None
        self._chart_columns_var = None
        self._chart_gallery_resize_pending = False
        self._chart_render_version = 0
        self._chart_pending_request = None
        self._chart_rendering = False
        self._deck_window = None
        self._deck_request_version = 0
        self._deck_cards = ()
        self._deck_column_filters = {}
        self._deck_item_indexes = {}
        self._selected_deck_index = None
        self._updating_deck_rows = False

        self.root.title("SWULab | Deck Analysis")
        self.root.geometry("1180x850")
        self.root.minsize(940, 680)
        self.root.configure(bg=COLORS["background"])
        self._configure_styles()
        self._window_icon_images = create_swulab_icons(self.root)
        self._brand_logo_image = create_swulab_logo(self.root)
        self._apply_application_icon()
        self._aspect_badges = create_aspect_badges(self.root)
        self._selection_dialog_badge_labels = {}
        self._build_interface()
        self._bind_mousewheel()
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.refresh_snapshots()
        self.refresh_benchmarks()
        self._refresh_personal_files()
        if self.card_database_path.is_file():
            self.load_catalog()
        self._poll_after_id = self.root.after(80, self._drain_worker_results)

    def _configure_styles(self):
        configure_ttk_styles(ttk.Style(self.root))

    def _apply_application_icon(self):
        try:
            self.root.iconphoto(True, *self._window_icon_images)
        except tk.TclError:
            pass

    def _build_interface(self):
        header = ttk.Frame(self.root, padding=(18, 12, 18, 8))
        header.pack(fill="x")
        brand = ttk.Frame(header)
        brand.pack(anchor="w")
        self.brand_logo_label = ttk.Label(brand, image=self._brand_logo_image)
        self.brand_logo_label.pack(side="left", padx=(0, 12))
        brand_text = ttk.Frame(brand)
        brand_text.pack(side="left")
        self.brand_name_label = ttk.Label(brand_text, text="SWULab", style="Header.TLabel")
        self.brand_name_label.pack(anchor="w")
        ttk.Label(
            brand_text,
            text="DECK ANALYSIS",
            style="Subheader.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        legend = ttk.Frame(self.root, style="AspectLegend.TFrame", padding=(18, 0, 18, 8))
        legend.pack(fill="x")
        ttk.Label(
            legend, text="ASPECTS", style="Subheader.TLabel",
        ).pack(side="left", padx=(0, 12))
        for name, metadata in ASPECT_STYLES.items():
            ttk.Label(
                legend,
                text=name,
                image=self._aspect_badges[name],
                compound="left",
                style="AspectLegend.TLabel",
                foreground=metadata["text"],
            ).pack(side="left", padx=(0, 12))

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=14, pady=(0, 8))
        self.personal_tab = ttk.Frame(self.notebook, padding=10)
        self.hri_tab = ttk.Frame(self.notebook, padding=10)
        self.catalog_tab = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.personal_tab, text="Deck Snapshot")
        self.notebook.add(self.hri_tab, text="HRI Data Library")
        self.notebook.add(self.catalog_tab, text="Card Catalog")
        self._build_personal_tab()
        self._build_hri_tab()
        self._build_catalog_tab()

        self.status_var = tk.StringVar(value="Ready • Network requests require your action.")
        status = ttk.Label(
            self.root, textvariable=self.status_var, anchor="w", padding=(16, 5),
            foreground=COLORS["gold"],
        )
        status.pack(fill="x", side="bottom")

    @staticmethod
    def _panel(parent, title, padding=9):
        frame = ttk.Frame(parent, style="Panel.TFrame", padding=padding)
        ttk.Label(frame, text=title, style="Section.TLabel").pack(anchor="w", pady=(0, 7))
        return frame

    def _tree(self, parent, columns, headings, height=6, horizontal=False):
        container = ttk.Frame(parent)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=1)
        tree = ttk.Treeview(container, columns=columns, show="headings", height=height)
        vertical_scrollbar = ttk.Scrollbar(container, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vertical_scrollbar.set)
        self._register_scroll_widget(tree, tree)
        self._register_scroll_widget(vertical_scrollbar, tree)
        tree.grid(row=0, column=0, sticky="nsew")
        vertical_scrollbar.grid(row=0, column=1, sticky="ns")
        for column, heading in zip(columns, headings):
            tree.heading(column, text=heading)
            tree.column(column, width=105, minwidth=55, stretch=True, anchor="w")
        if horizontal:
            horizontal_scrollbar = ttk.Scrollbar(container, orient="horizontal", command=tree.xview)
            tree.configure(xscrollcommand=horizontal_scrollbar.set)
            horizontal_scrollbar.grid(row=1, column=0, sticky="ew")
            self._register_scroll_widget(horizontal_scrollbar, tree)
        return container, tree

    def _register_scroll_widget(self, widget, target):
        self._scroll_targets.append((widget, target))

    def _bind_mousewheel(self):
        for sequence, callback in self._wheel_event_handlers():
            self.root.bind_class(self._wheel_tag, sequence, callback)
        self._add_wheel_bindtag(self.root)

    def _wheel_event_handlers(self):
        return (
            ("<MouseWheel>", self._on_mousewheel),
            ("<Shift-MouseWheel>", self._on_mousewheel),
            ("<Button-4>", lambda event: self._scroll_at_pointer(event, -1)),
            ("<Button-5>", lambda event: self._scroll_at_pointer(event, 1)),
        )

    def _add_wheel_bindtag(self, widget):
        try:
            toplevel = widget.winfo_toplevel()
            toplevel_tag = str(toplevel)
            if toplevel_tag not in self._wheel_bound_toplevels:
                for sequence, callback in self._wheel_event_handlers():
                    self.root.bind_class(toplevel_tag, sequence, callback)
                self._wheel_bound_toplevels.add(toplevel_tag)
            tags = widget.bindtags()
            if self._wheel_tag not in tags:
                widget.bindtags((self._wheel_tag, *tags))
            for child in widget.winfo_children():
                self._add_wheel_bindtag(child)
        except tk.TclError:
            return

    def _scroll_target_at(self, x_root, y_root, toplevel=None):
        matches = []
        toplevel_tag = str(toplevel) if toplevel is not None else None
        for hit_widget, target in self._scroll_targets:
            try:
                if not hit_widget.winfo_exists() or not hit_widget.winfo_ismapped():
                    continue
                if (
                    toplevel_tag is not None
                    and str(hit_widget.winfo_toplevel()) != toplevel_tag
                ):
                    continue
                left, top = hit_widget.winfo_rootx(), hit_widget.winfo_rooty()
                right, bottom = left + hit_widget.winfo_width(), top + hit_widget.winfo_height()
                if left <= x_root < right and top <= y_root < bottom:
                    matches.append((hit_widget.winfo_width() * hit_widget.winfo_height(), target))
            except tk.TclError:
                continue
        return min(matches, key=lambda match: match[0])[1] if matches else None

    def _scroll_at_pointer(self, event, direction, horizontal=False):
        try:
            toplevel = event.widget.winfo_toplevel()
        except (AttributeError, tk.TclError):
            toplevel = None
        target = self._scroll_target_at(
            event.x_root, event.y_root, toplevel=toplevel
        )
        if target is None:
            return None
        try:
            if horizontal:
                target.xview_scroll(direction, "units")
            else:
                target.yview_scroll(direction, "units")
        except (AttributeError, tk.TclError):
            return None
        return "break"

    def _on_mousewheel(self, event):
        delta = getattr(event, "delta", 0)
        if not delta:
            return None
        horizontal = bool(getattr(event, "state", 0) & 0x0001)
        direction = -1 if delta > 0 else 1
        return self._scroll_at_pointer(event, direction, horizontal=horizontal)

    def _bind_sorting(self, tree, columns):
        for column in columns:
            tree.heading(
                column,
                command=lambda selected=column, target=tree: self._sort_tree(target, selected),
            )

    def _sort_tree(self, tree, column):
        rows = [(tree.set(item, column), item) for item in tree.get_children("")]
        descending = self._sort_directions.get((str(tree), column), False)

        if tree is self.breakdown_tree and column == "interval":
            defined_rows = [(value, item) for value, item in rows if value != "—"]
            undefined_rows = [(value, item) for value, item in rows if value == "—"]

            def interval_sort_value(pair):
                value = pair[0]
                try:
                    lower, upper = value.replace("%", "").split("–", 1)
                    return 0, float(lower), float(upper)
                except (AttributeError, ValueError):
                    return 1, str(value).casefold()

            defined_rows.sort(key=interval_sort_value, reverse=descending)
            rows = defined_rows + undefined_rows
        else:
            def sort_value(pair):
                value = pair[0]
                try:
                    return 0, float(value.replace("%", ""))
                except (AttributeError, ValueError):
                    return 1, str(value).casefold()

            rows.sort(key=sort_value, reverse=descending)
        for index, (_, item) in enumerate(rows):
            tree.move(item, "", index)
        self._sort_directions[(str(tree), column)] = not descending

    @staticmethod
    def _file_row(parent, row, label, variable, command):
        ttk.Label(parent, text=label, style="Panel.TLabel").grid(
            row=row, column=0, sticky="w", padx=(0, 8), pady=3
        )
        ttk.Entry(parent, textvariable=variable).grid(
            row=row, column=1, sticky="ew", pady=3
        )
        ttk.Button(parent, text="Browse…", command=command).grid(
            row=row, column=2, sticky="e", padx=(8, 0), pady=3
        )
        parent.columnconfigure(1, weight=1)

    def _browse_csv(self, variable, title):
        selected = filedialog.askopenfilename(
            title=title, filetypes=(("CSV files", "*.csv"), ("All files", "*.*"))
        )
        if selected:
            variable.set(selected)

    def _copy_valid_personal_csv(self, source_path):
        source = Path(source_path)
        parse_karabast_csv(source)
        self.personal_import_directory.mkdir(parents=True, exist_ok=True)
        if source.resolve().parent == self.personal_import_directory.resolve():
            return source

        destination = self.personal_import_directory / source.name
        suffix = 2
        while destination.exists():
            if destination.read_bytes() == source.read_bytes():
                return destination
            destination = self.personal_import_directory / f"{source.stem}-{suffix}{source.suffix}"
            suffix += 1
        shutil.copy2(source, destination)
        return destination

    def _add_personal_csv(self):
        initial_directory = (
            self.personal_import_directory
            if self.personal_import_directory.is_dir()
            else self.personal_import_directory.parent
        )
        selected = filedialog.askopenfilename(
            title="Add a Karabast opponent-stat CSV to the local import folder",
            initialdir=str(initial_directory),
            filetypes=(("CSV files", "*.csv"),),
        )
        if not selected:
            return False
        return self._start_background(
            "Checking the selected CSV format and adding it to the local import folder…",
            lambda: self._copy_valid_personal_csv(selected),
            self._on_personal_csv_added,
            operation="discovery",
        )

    def _on_personal_csv_added(self, path):
        self.status_var.set(f"Added validated personal export to {path.parent}.")
        self._refresh_personal_files(selected_path=path)

    def _discover_personal_files(self):
        valid = []
        invalid = []
        if self.personal_import_directory.is_dir():
            for path in sorted(
                self.personal_import_directory.glob("*.csv"),
                key=lambda item: item.name.casefold(),
            ):
                try:
                    parse_karabast_csv(path)
                except Exception as error:
                    invalid.append((path.name, str(error)))
                else:
                    valid.append(path)
        return valid, invalid

    def _refresh_personal_files(self, selected_path=None):
        return self._start_background(
            "Checking the local import folder for valid Karabast exports…",
            self._discover_personal_files,
            lambda result: self._on_personal_files_discovered(result, selected_path),
            operation="discovery",
        )

    def _on_personal_files_discovered(self, result, selected_path=None):
        valid, invalid = result
        paths = tuple(str(path) for path in valid)
        self.personal_file_combo.configure(values=paths)
        selected = str(selected_path) if selected_path is not None else ""
        current = self.personal_file_var.get().strip()
        if selected and selected in paths:
            self.personal_file_var.set(selected)
        elif current:
            self.personal_file_var.set(current)
        elif len(paths) == 1:
            self.personal_file_var.set(paths[0])
        else:
            self.personal_file_var.set("")

        message = (
            f"Local import folder: {self.personal_import_directory}  •  "
            f"{len(valid)} valid CSV file(s)"
        )
        if invalid:
            message += f"  •  {len(invalid)} file(s) need attention"
        self.personal_folder_var.set(message)
        if not valid:
            self.status_var.set(
                "No valid Karabast exports found. Use ‘Add CSV to folder…’ and select a CSV with "
                "OpponentLeader, OpponentBase, Wins, and Losses columns."
            )
        elif invalid:
            name, detail = invalid[0]
            self.status_var.set(
                f"Skipped {len(invalid)} unsupported CSV file(s), including {name}: {detail}. "
                "Only validated opponent-stat exports are selectable."
            )
        elif len(valid) > 1 and not self.personal_file_var.get():
            self.status_var.set("Choose one validated CSV and enter its deck name; files are not combined.")
        if self.personal_file_var.get().strip() != current:
            self.deck_var.set(Path(self.personal_file_var.get()).stem if self.personal_file_var.get() else "")

    def _on_personal_file_selected(self, _event=None):
        selected = self.personal_file_var.get().strip()
        self.deck_var.set(Path(selected).stem if selected else "")

    def import_multiple_snapshots(self):
        initial_directory = (
            self.personal_import_directory
            if self.personal_import_directory.is_dir()
            else self.personal_import_directory.parent
        )
        selected_paths = filedialog.askopenfilenames(
            title="Import multiple independent Karabast snapshots",
            initialdir=str(initial_directory),
            filetypes=(("CSV files", "*.csv"),),
        )
        if not selected_paths:
            return False
        return self.import_personal_files(selected_paths)

    def import_personal_files(self, paths):
        selected_paths = tuple(str(path) for path in paths)
        if not selected_paths:
            self.status_var.set("Choose one or more CSV files to import.")
            return False

        def action():
            outcomes = []
            for source_path in selected_paths:
                try:
                    local_path = self._copy_valid_personal_csv(source_path)
                    result = import_karabast(
                        local_path,
                        Path(local_path).stem,
                        database_path=self.analysis_database_path,
                        card_database_path=self.card_database_path,
                    )
                except Exception as error:
                    outcomes.append({
                        "source": source_path,
                        "path": source_path,
                        "result": None,
                        "error": str(error),
                    })
                else:
                    outcomes.append({
                        "source": source_path,
                        "path": str(local_path),
                        "result": result,
                        "error": None,
                    })
            return outcomes

        return self._start_background(
            f"Validating and importing {len(selected_paths)} independent snapshot file(s)…",
            action,
            self._on_batch_snapshots_imported,
            operation="batch-import",
        )

    def _on_batch_snapshots_imported(self, outcomes):
        self._last_batch_import_results = outcomes
        successes = [
            row for row in outcomes
            if row["result"] is not None and not row["result"].duplicate
        ]
        duplicates = [
            row for row in outcomes
            if row["result"] is not None and row["result"].duplicate
        ]
        failures = [row for row in outcomes if row["error"] is not None]
        message = (
            f"Batch import complete: {len(successes)} added, {len(duplicates)} duplicate(s) skipped, "
            f"{len(failures)} failed. Each deck remains a separate snapshot."
        )
        if failures:
            examples = "; ".join(
                f"{Path(row['source']).name}: {row['error']}" for row in failures[:2]
            )
            message += f" First error(s): {examples}"
        self.refresh_snapshots()
        completed = [row for row in outcomes if row["result"] is not None]
        if completed:
            self.select_snapshot(completed[-1]["result"].snapshot_id)
        added_paths = [Path(row["path"]) for row in outcomes if row["result"] is not None]
        self._refresh_personal_files(selected_path=added_paths[-1] if added_paths else None)
        self.status_var.set(message)

    def _build_personal_tab(self):
        tab = self.personal_tab
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(2, weight=1)

        import_frame = self._panel(tab, "01  IMPORT A PERSONAL SNAPSHOT")
        import_frame.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        form = ttk.Frame(import_frame, style="Panel.TFrame")
        form.pack(fill="x")
        self.personal_file_var = tk.StringVar()
        self.deck_var = tk.StringVar()
        form.columnconfigure(1, weight=1)
        ttk.Label(
            form,
            text="Karabast export",
            style="Panel.TLabel",
        ).grid(row=0, column=0, sticky="w", padx=(0, 8), pady=3)
        self.personal_file_combo = ttk.Combobox(
            form, textvariable=self.personal_file_var, state="readonly"
        )
        self.personal_file_combo.grid(row=0, column=1, sticky="ew", pady=3)
        self.personal_file_combo.bind("<<ComboboxSelected>>", self._on_personal_file_selected)
        file_actions = ttk.Frame(form, style="Panel.TFrame")
        file_actions.grid(row=0, column=2, sticky="e", padx=(8, 0), pady=3)
        ttk.Button(
            file_actions, text="Add CSV to folder…", command=self._add_personal_csv
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            file_actions, text="Rescan", command=self._refresh_personal_files
        ).pack(side="left")
        ttk.Button(
            file_actions, text="Import multiple…", command=self.import_multiple_snapshots
        ).pack(side="left", padx=(4, 0))
        ttk.Label(form, text="Deck name (required; editable after import)", style="Panel.TLabel").grid(
            row=1, column=0, sticky="w", padx=(0, 8), pady=3
        )
        ttk.Entry(form, textvariable=self.deck_var).grid(row=1, column=1, sticky="ew", pady=3)
        ttk.Label(
            form,
            text="Name the deck these results belong to; exact duplicate checks are per deck.",
            style="Panel.TLabel",
            wraplength=480,
        ).grid(row=1, column=2, sticky="w", padx=(8, 0), pady=3)
        self.personal_folder_var = tk.StringVar(
            value=f"Local import folder: {self.personal_import_directory}"
        )
        ttk.Label(
            form, textvariable=self.personal_folder_var, style="Panel.TLabel", wraplength=850
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(5, 2))
        import_actions = ttk.Frame(form, style="Panel.TFrame")
        import_actions.grid(row=2, column=2, sticky="e", pady=(5, 2))
        ttk.Button(
            import_actions, text="IMPORT SNAPSHOT", style="Accent.TButton", command=self.import_snapshot,
        ).pack(side="right")
        ttk.Label(
            import_frame,
            text="Import one selected snapshot, or choose multiple CSVs to import each file separately using its filename as the deck name. Import date is automatic; results are never combined.",
            style="Panel.TLabel",
            wraplength=950,
        ).pack(anchor="w", pady=(5, 0))

        snapshots_frame = self._panel(tab, "02  SAVED SNAPSHOTS  •  ONE SNAPSHOT IS ANALYZED AT A TIME")
        snapshots_frame.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        snapshot_actions = ttk.Frame(snapshots_frame, style="Panel.TFrame")
        snapshot_actions.pack(fill="x", pady=(0, 4))
        ttk.Button(
            snapshot_actions, text="Save name for selected snapshot", command=self.rename_selected_snapshot
        ).pack(side="right", padx=(5, 0))
        self.snapshot_rename_button = snapshot_actions.winfo_children()[-1]
        ttk.Button(snapshot_actions, text="Refresh", command=self.refresh_snapshots).pack(side="right")
        ttk.Button(
            snapshot_actions, text="Combine snapshots…", command=self.open_snapshot_combination
        ).pack(side="left", padx=(0, 5))
        self.single_snapshot_button = ttk.Button(
            snapshot_actions, text="Show one snapshot", command=self.show_single_snapshot
        )
        self.single_snapshot_button.pack(side="left")
        ttk.Button(
            snapshot_actions, text="View deck list…", command=self.open_deck_window
        ).pack(side="left", padx=(5, 0))
        tree_container, self.snapshot_tree = self._tree(
            snapshots_frame,
            ("id", "deck", "file", "imported", "rows"),
            ("ID", "Deck", "Source file", "Imported locally", "Rows"),
            height=5,
        )
        for column, width in (("id", 48), ("deck", 165), ("file", 240), ("imported", 145),
                              ("rows", 60)):
            self.snapshot_tree.column(column, width=width)
        self._bind_sorting(self.snapshot_tree, ("id", "deck", "file", "imported", "rows"))
        tree_container.pack(fill="x")
        self.snapshot_tree.bind("<<TreeviewSelect>>", self._on_snapshot_selected)

        summary_frame = self._panel(tab, "03  PERSONAL DECK RESULTS")
        summary_frame.grid(row=2, column=0, sticky="nsew")
        summary_frame.columnconfigure(0, weight=1)
        summary_pages = ttk.Notebook(summary_frame)
        summary_pages.pack(fill="both", expand=True)
        personal_results_page = ttk.Frame(summary_pages, style="Panel.TFrame", padding=5)
        self.snapshot_benchmark_page = ttk.Frame(summary_pages, style="Panel.TFrame", padding=5)
        summary_pages.add(personal_results_page, text="Personal Analysis")
        summary_pages.add(self.snapshot_benchmark_page, text="Compare with HRI")
        self.summary_pages = summary_pages
        toolbar = ttk.Frame(personal_results_page, style="Panel.TFrame")
        toolbar.pack(fill="x", pady=(0, 6))
        self.snapshot_label_var = tk.StringVar(value="Select a snapshot to see its results.")
        ttk.Label(toolbar, textvariable=self.snapshot_label_var, style="Panel.TLabel").pack(side="left", padx=(0, 12))
        ttk.Label(toolbar, text="Breakdown:", style="Panel.TLabel").pack(side="left", padx=(0, 4))
        self.breakdown_var = tk.StringVar(value="Opponent matchups")
        breakdown_combo = ttk.Combobox(
            toolbar, textvariable=self.breakdown_var,
            values=("Opponent matchups", "Leader", "Base", "Aspect"), state="readonly", width=17,
        )
        breakdown_combo.pack(side="left")
        breakdown_combo.bind("<<ComboboxSelected>>", lambda _event: self._render_breakdown())
        ttk.Button(
            toolbar, text="Export plot files…", command=self.plot_selected_snapshot
        ).pack(side="right", padx=(0, 6))
        ttk.Button(
            toolbar, text="View live plots…", command=self.open_chart_window
        ).pack(side="right", padx=(0, 6))
        ttk.Button(toolbar, text="Export CSV…", command=self.choose_analysis_export).pack(side="right")

        self.filter_vars = {
            field: tk.StringVar(value=ALL_FILTERS)
            for field in ("leader", "base", "aspect", "opponent")
        }
        filters = ttk.Frame(personal_results_page, style="Panel.TFrame")
        filters.pack(fill="x", pady=(0, 7))
        self.filter_combos = {}
        for field, label in (
            ("leader", "Leader"), ("base", "Base"), ("aspect", "Aspect"),
            ("opponent", "Opponent"),
        ):
            ttk.Label(filters, text=f"{label} filter", style="Panel.TLabel").pack(side="left", padx=(0, 4))
            button = ttk.Button(
                filters,
                textvariable=self.filter_vars[field],
                command=lambda selected=field: self._open_analysis_filter(selected),
            )
            button.pack(side="left", padx=(0, 10))
            self.filter_combos[field] = button
        ttk.Button(
            filters, text="Clear filters", command=self.clear_analysis_filters
        ).pack(side="right")

        overview = ttk.Frame(personal_results_page, style="Panel.TFrame")
        overview.pack(fill="x", pady=(0, 6))
        overview.columnconfigure(0, weight=2)
        overview.columnconfigure(1, weight=3)
        explanation = ttk.Frame(overview, style="Panel.TFrame")
        explanation.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        stats_frame = ttk.Frame(overview, style="Panel.TFrame")
        stats_frame.grid(row=0, column=1, sticky="nsew")
        ttk.Label(
            stats_frame,
            text="OVERALL AND FILTERED DECK STATS",
            style="Section.TLabel",
        ).pack(anchor="w", pady=(0, 4))
        self.deck_stats_tree = ttk.Treeview(
            stats_frame,
            columns=("scope", "wins", "losses", "games", "rate", "interval"),
            show="headings",
            height=2,
            selectmode="none",
        )
        for column, heading, width in (
            ("scope", "View", 90),
            ("wins", "Wins", 62),
            ("losses", "Losses", 62),
            ("games", "Games", 70),
            ("rate", "Win share", 85),
            ("interval", "95% Wilson", 125),
        ):
            self.deck_stats_tree.heading(column, text=heading)
            self.deck_stats_tree.column(
                column, width=width, minwidth=width, stretch=column == "interval",
                anchor="w" if column == "scope" else "center",
            )
        self.deck_stats_tree.pack(fill="x", expand=True)
        self._set_deck_stats(None, None)

        self.summary_definition_var = tk.StringVar(value="Opponent frequency is personal to the selected snapshot; it is not overall meta share.")
        ttk.Label(
            explanation, textvariable=self.summary_definition_var, style="Panel.TLabel",
            wraplength=1000,
        ).pack(anchor="w", pady=(0, 4))
        ttk.Label(
            explanation,
            text=(
                f"{KARABAST_GAME_UNIT_NOTICE} HRI comparisons use the same outcome unit as the selected snapshot; "
                "the application does not infer match wins or draws from game totals."
            ),
            style="Panel.TLabel", wraplength=1000,
        ).pack(anchor="w", pady=(0, 4))
        self.summary_warnings_var = tk.StringVar(value="")
        ttk.Label(
            explanation, textvariable=self.summary_warnings_var, style="Panel.TLabel",
            foreground=COLORS["gold"], wraplength=1000,
        ).pack(anchor="w", pady=(0, 6))
        breakdown_container, self.breakdown_tree = self._tree(
            personal_results_page,
            ("label", "rows", "wins", "losses", "decided", "rate", "interval", "frequency", "resolution"),
            ("Personal opponent group", "Rows", "Wins", "Losses", "Decided", "Win share", "95% Wilson (low, then high)", "Opponent frequency", "Identity"),
            height=7,
        )
        self.breakdown_tree.column("label", width=235)
        self.breakdown_tree.column("interval", width=175)
        self.breakdown_tree.column("frequency", width=145)
        self._bind_sorting(self.breakdown_tree, ("label", "rows", "wins", "losses", "decided", "rate", "interval", "frequency", "resolution"))
        self.breakdown_tree.bind("<Button-3>", self._on_breakdown_right_click)
        self.breakdown_tree.tag_configure("low-sample", font=("Segoe UI", 9, "bold"))
        for aspect, metadata in ASPECT_STYLES.items():
            self.breakdown_tree.tag_configure(
                aspect_tag(aspect), foreground=metadata["text"]
            )
        breakdown_container.pack(fill="both", expand=True)
        self._build_snapshot_benchmark_page()

    def _build_snapshot_benchmark_page(self):
        page = self.snapshot_benchmark_page
        page.columnconfigure(0, weight=1)
        page.rowconfigure(6, weight=1)
        ttk.Label(
            page,
            text=(
                "Compare the selected snapshot with an HRI tournament period. Overall results use a weighted "
                "aggregate of exact named-base rows; opponent matchups appear where exact rows exist. "
                "The current deck list supplies identity only and may not represent the historical snapshot."
            ),
            style="Panel.TLabel",
            wraplength=980,
        ).grid(row=0, column=0, sticky="w", pady=(0, 7))

        form = ttk.Frame(page, style="Panel.TFrame")
        form.grid(row=1, column=0, sticky="ew", pady=(0, 5))
        form.columnconfigure(1, weight=1)
        form.columnconfigure(3, weight=1)
        self.compare_snapshot_var = tk.StringVar()
        self.compare_meta_var = tk.StringVar()
        self.personal_leader_var = tk.StringVar()
        self.personal_base_var = tk.StringVar()
        ttk.Label(form, text="Selected snapshot", style="Panel.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 5)
        )
        ttk.Label(
            form, textvariable=self.compare_snapshot_var, style="Section.TLabel"
        ).grid(row=0, column=1, sticky="w", padx=(0, 12), pady=3)
        ttk.Label(form, text="HRI meta / period", style="Panel.TLabel").grid(
            row=0, column=2, sticky="w", padx=(0, 5)
        )
        self.compare_meta_combo = ttk.Combobox(
            form, textvariable=self.compare_meta_var, state="readonly", width=43
        )
        self.compare_meta_combo.grid(row=0, column=3, sticky="ew", pady=3)
        self.compare_meta_combo.bind(
            "<<ComboboxSelected>>", lambda _event: self._on_meta_period_selected()
        )
        self.compare_identity_var = tk.StringVar(value="Select a snapshot to load its deck identity.")
        ttk.Label(
            form, textvariable=self.compare_identity_var, style="Panel.TLabel", wraplength=980
        ).grid(row=1, column=0, columnspan=4, sticky="w", pady=(3, 5))
        ttk.Label(form, text="HRI leader", style="Panel.TLabel").grid(
            row=2, column=0, sticky="w", padx=(0, 5)
        )
        self.compare_leader_combo = ttk.Combobox(
            form, textvariable=self.personal_leader_var, state="readonly"
        )
        self.compare_leader_combo.grid(row=2, column=1, sticky="ew", padx=(0, 12), pady=3)
        self.compare_leader_combo.bind(
            "<<ComboboxSelected>>", lambda _event: self._on_hri_identity_selected()
        )
        ttk.Label(form, text="HRI base", style="Panel.TLabel").grid(
            row=2, column=2, sticky="w", padx=(0, 5)
        )
        self.compare_base_combo = ttk.Combobox(
            form, textvariable=self.personal_base_var, state="readonly"
        )
        self.compare_base_combo.grid(row=2, column=3, sticky="ew", pady=3)
        self.compare_base_combo.bind(
            "<<ComboboxSelected>>", lambda _event: self._on_hri_identity_selected()
        )
        ttk.Label(
            form,
            text="If no current deck list is loaded, choose the exact HRI identities; type to jump to a choice.",
            style="Panel.TLabel",
            wraplength=980,
        ).grid(row=3, column=0, columnspan=4, sticky="w", pady=(2, 0))

        actions = ttk.Frame(page, style="Panel.TFrame")
        actions.grid(row=2, column=0, sticky="ew", pady=(0, 5))
        self.hri_request_button = ttk.Button(
            actions,
            text="GET LATEST HRI & COMPARE…",
            style="Accent.TButton",
            command=self.poll_hri_for_selected_snapshot,
        )
        self.hri_request_button.pack(side="left")
        self.hri_compare_button = ttk.Button(
            actions, text="Compare selected snapshot", command=self.compare_hri
        )
        self.hri_compare_button.pack(side="left", padx=(6, 0))
        self.hri_export_button = ttk.Button(
            actions, text="Export comparison CSV…", command=self.choose_hri_export
        )
        self.hri_export_button.pack(side="right")

        self.hri_summary_var = tk.StringVar(
            value="Select an HRI period to compare the currently selected snapshot."
        )
        ttk.Label(
            page, textvariable=self.hri_summary_var, style="Panel.TLabel",
            foreground=COLORS["gold"], wraplength=1000,
        ).grid(row=3, column=0, sticky="w", pady=(0, 5))
        self.hri_details_var = tk.StringVar(value="")
        ttk.Label(
            page, textvariable=self.hri_details_var, style="Panel.TLabel", wraplength=1000,
        ).grid(row=4, column=0, sticky="new", pady=(0, 5))
        overall_container, self.hri_overall_tree = self._tree(
            page,
            (
                "scope", "personal_wins", "personal_losses", "personal_n", "personal_rate",
                "personal_ci", "hri_wins", "hri_losses", "hri_n", "hri_rate", "hri_ci",
                "hri_draws", "hri_total", "hri_rows",
            ),
            (
                "Scope", "Personal wins", "Personal losses", "Personal decided", "Personal win share",
                "Personal 95% Wilson", "HRI wins", "HRI losses", "HRI decided", "HRI win share",
                "HRI 95% Wilson", "HRI draws", "HRI total", "Exact HRI rows",
            ),
            height=2,
            horizontal=True,
        )
        overall_container.grid(row=5, column=0, sticky="ew", pady=(0, 5))
        comparison_container, self.comparison_tree = self._tree(
            page,
            (
                "opponent", "personal", "personal_ci", "personal_n", "hri", "hri_ci",
                "hri_n", "draws", "hri_n_total", "confidence",
            ),
            (
                "Opponent matchup", "Personal win share", "Personal 95% Wilson", "Personal decided",
                "HRI win share", "HRI 95% Wilson", "HRI decided", "HRI draws", "HRI total", "HRI confidence",
            ),
            height=6,
            horizontal=True,
        )
        self.comparison_tree.column("opponent", width=245)
        comparison_container.grid(row=6, column=0, sticky="nsew")

    def _build_hri_tab(self):
        tab = self.hri_tab
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(1, weight=1)
        source_frame = self._panel(tab, "HRI  •  HOLOCRON RATING INDEX")
        source_frame.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.hri_intro_label = ttk.Label(
            source_frame,
            text=(
                "The Holocron Rating Index (HRI) publishes weekly tournament matchup data. "
                "Use a saved period to compare your selected deck snapshot; refresh the local library "
                "or import a weekly file set below."
            ),
            style="Panel.TLabel",
            wraplength=980,
        )
        self.hri_intro_label.pack(anchor="w", pady=(0, 5))
        source_actions = ttk.Frame(source_frame, style="Panel.TFrame")
        source_actions.pack(fill="x")
        self.hri_refresh_button = ttk.Button(
            source_actions,
            text="Download latest weekly data",
            style="Accent.TButton",
            command=self.refresh_hri_library,
        )
        self.hri_refresh_button.pack(side="left", padx=(0, 6))
        self.hri_open_data_button = ttk.Button(
            source_actions,
            text="Open HRI data page",
            command=self.open_hri_data_page,
        )
        self.hri_open_data_button.pack(side="left")
        ttk.Label(
            source_frame,
            text=(
                f"Source: {HRI_DATA_URL}  •  Weekly dump license: {HRI_LICENSE}  •  "
                f"Required credit: {HRI_ATTRIBUTION}"
            ),
            style="Panel.TLabel",
            wraplength=980,
        ).pack(anchor="w", pady=(5, 0))
        ttk.Label(
            source_frame,
            text=(
                "Pressing Download contacts hri.gg and imports its validated weekly files as a separate benchmark. "
                "No request is made at startup."
            ),
            style="Panel.TLabel",
            wraplength=980,
        ).pack(anchor="w", pady=(5, 0))

        benchmark_frame = self._panel(tab, "01  AVAILABLE HRI TOURNAMENT BENCHMARKS  •  OPTIONAL")
        benchmark_frame.grid(row=1, column=0, sticky="nsew", pady=(0, 8))
        ttk.Label(
            benchmark_frame,
            text="Saved benchmarks are listed here. Select one to make its periods available on the selected snapshot's comparison page.",
            style="Panel.TLabel", wraplength=980,
        ).pack(anchor="w", pady=(0, 5))
        ttk.Button(benchmark_frame, text="Refresh saved benchmarks", command=self.refresh_benchmarks).pack(anchor="e", pady=(0, 4))
        benchmark_container, self.benchmark_tree = self._tree(
            benchmark_frame,
            ("id", "generation", "period", "format", "rows", "source", "license", "attribution"),
            ("ID", "Dataset date", "Period", "Format", "Rows", "Source file", "License", "Attribution"),
            height=4,
        )
        self._bind_sorting(
            self.benchmark_tree,
            ("id", "generation", "period", "format", "rows", "source", "license", "attribution"),
        )
        benchmark_container.pack(fill="x")
        self.benchmark_tree.bind("<<TreeviewSelect>>", self._on_benchmark_selected)

        import_frame = self._panel(tab, "02  OPTIONAL SETUP  •  ADD A LOCAL HRI WEEKLY DUMP")
        import_frame.grid(row=2, column=0, sticky="ew")
        self.hri_file_instructions_label = ttk.Label(
            import_frame,
            text=(
                "To import manually, open the HRI data page and download files from one weekly version. "
                "Required: archetype_matchup_pair_stats.csv. Optional reference files: archetype_cards.csv, "
                "metas.csv, and manifest.json. Choose the matchup file below, then select Import HRI files."
            ),
            style="Panel.TLabel",
            wraplength=980,
        )
        self.hri_file_instructions_label.pack(anchor="w", pady=(0, 5))
        ttk.Label(
            import_frame,
            text="Manual import is offline; it does not contact HRI.",
            style="Panel.TLabel",
        ).pack(anchor="w", pady=(0, 5))
        form = ttk.Frame(import_frame, style="Panel.TFrame")
        self.hri_import_form = form
        self.hri_matchup_path_var = tk.StringVar()
        self.hri_cards_path_var = tk.StringVar()
        self.hri_metas_path_var = tk.StringVar()
        self.hri_manifest_path_var = tk.StringVar()
        self.hri_population_var = tk.StringVar()
        self._file_row(form, 0, "Matchups (required)", self.hri_matchup_path_var,
                       lambda: self._browse_csv(self.hri_matchup_path_var, "Select archetype_matchup_pair_stats.csv"))
        self._file_row(form, 1, "Cards (optional)", self.hri_cards_path_var,
                       lambda: self._browse_csv(self.hri_cards_path_var, "Select archetype_cards.csv"))
        self._file_row(form, 2, "Metas (optional)", self.hri_metas_path_var,
                       lambda: self._browse_csv(self.hri_metas_path_var, "Select metas.csv"))
        self._file_row(form, 3, "Manifest (optional)", self.hri_manifest_path_var,
                       lambda: self._browse_json(self.hri_manifest_path_var))
        ttk.Label(form, text="Population note (optional scope description)", style="Panel.TLabel").grid(
            row=4, column=0, sticky="w", padx=(0, 8), pady=3
        )
        ttk.Entry(form, textvariable=self.hri_population_var).grid(row=4, column=1, sticky="ew", pady=3)
        ttk.Button(
            form, text="IMPORT HRI FILES", style="Accent.TButton", command=self.import_hri,
        ).grid(row=4, column=2, sticky="e", padx=(8, 0), pady=3)
        ttk.Label(
            import_frame,
            text="Cards, metas, and manifest files provide matchup identities and provenance when included. Attribution and source metadata are retained.",
            style="Panel.TLabel", wraplength=980,
        ).pack(anchor="w", pady=(5, 0))
        form.pack_forget()
        self.hri_setup_button = ttk.Button(
            import_frame, text="Choose downloaded HRI files…", command=self._toggle_hri_setup
        )
        self.hri_setup_button.pack(anchor="w", pady=(5, 0))

    def _toggle_hri_setup(self):
        if self.hri_import_form.winfo_manager():
            self.hri_import_form.pack_forget()
            self.hri_setup_button.configure(text="Choose downloaded HRI files…")
        else:
            self.hri_import_form.pack(fill="x", pady=(5, 0))
            self.hri_setup_button.configure(text="Hide HRI file-import fields")

    def open_hri_data_page(self):
        try:
            if not webbrowser.open(HRI_DATA_URL):
                raise OSError("No browser accepted the HRI data-page link")
        except OSError as error:
            self.status_var.set(f"Unable to open the HRI data page: {error}")
            return False
        self.status_var.set("Opened the HRI weekly data page in your browser.")
        return True

    def _browse_json(self, variable):
        selected = filedialog.askopenfilename(
            title="Select HRI manifest.json", filetypes=(("JSON files", "*.json"), ("All files", "*.*"))
        )
        if selected:
            variable.set(selected)

    def _build_catalog_tab(self):
        tab = self.catalog_tab
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(1, weight=1)
        intro = self._panel(tab, "LOCAL CARD CATALOG  •  FILTER AND EXPLORE STORED DATA")
        intro.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.catalog_status_var = tk.StringVar(
            value="An existing local catalog loads automatically. The catalog is separate from personal analysis."
        )
        ttk.Label(intro, textvariable=self.catalog_status_var, style="Panel.TLabel", wraplength=1000).pack(anchor="w")
        controls = ttk.Frame(intro, style="Panel.TFrame")
        controls.pack(fill="x", pady=(7, 0))
        self.catalog_query_var = tk.StringVar()
        ttk.Label(controls, text="Search", style="Panel.TLabel").pack(side="left", padx=(0, 5))
        query = ttk.Entry(controls, textvariable=self.catalog_query_var)
        query.pack(side="left", fill="x", expand=True, padx=(0, 8))
        query.bind("<KeyRelease>", lambda _event: self._render_cards())
        ttk.Label(
            controls,
            text="Use * for any text (example: *deal*damage*).",
            style="Panel.TLabel",
        ).pack(side="left", padx=(0, 8))
        ttk.Button(controls, text="Reload local catalog", command=self.load_catalog).pack(side="right")
        filters = ttk.Frame(intro, style="Panel.TFrame")
        filters.pack(fill="x", pady=(6, 0))
        for key, label in (
            ("Catalog.Type", "Type"),
            ("Catalog.Set", "Set"),
            ("Catalog.Aspects", "Aspect"),
        ):
            variable = tk.StringVar(value=f"{label}: All")
            self._catalog_filter_vars[key] = variable
            ttk.Button(
                filters,
                textvariable=variable,
                command=lambda selected=key: self._open_catalog_column_filter(selected),
            ).pack(side="left", padx=(0, 8))
        ttk.Button(
            filters, text="Clear filters", command=self.clear_catalog_filters
        ).pack(side="right", padx=(6, 0))
        ttk.Button(filters, text="Show / hide columns…", command=self._open_catalog_column_chooser).pack(side="right")
        self.catalog_group_variants_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            filters,
            text="Group matching printings",
            variable=self.catalog_group_variants_var,
            command=self._on_catalog_grouping_changed,
        ).pack(side="right", padx=(0, 10))
        legality_filters = ttk.Frame(intro, style="Panel.TFrame")
        legality_filters.pack(fill="x", pady=(7, 0))
        ttk.Label(
            legality_filters,
            text="Only legal in all selected formats:",
            style="Panel.TLabel",
        ).pack(side="left", padx=(0, 8))
        for format_key, label in FORMAT_LABELS.items():
            variable = tk.BooleanVar(value=format_key in self._catalog_legal_formats)
            self._catalog_legality_vars[format_key] = variable
            ttk.Checkbutton(
                legality_filters,
                text=label,
                variable=variable,
                command=self._on_catalog_legality_filter_changed,
            ).pack(side="left", padx=(0, 8))
        ttk.Button(
            legality_filters,
            text="Configure format rules…",
            command=self._open_legality_editor,
        ).pack(side="right")
        self.catalog_legality_status_var = tk.StringVar()
        self._update_legality_status()
        ttk.Label(
            intro,
            textvariable=self.catalog_legality_status_var,
            style="Panel.TLabel",
            wraplength=1000,
        ).pack(anchor="w", pady=(5, 0))
        card_frame = self._panel(tab, "CARD SEARCH  •  CATALOG AND ORIGINAL SOURCE FIELDS")
        card_frame.grid(row=1, column=0, sticky="nsew")
        card_frame.columnconfigure(0, weight=1)
        card_frame.rowconfigure(0, weight=1)
        initial_headings = [self._catalog_heading(key) for key in DEFAULT_CATALOG_COLUMNS]
        card_container, self.card_tree = self._tree(
            card_frame,
            DEFAULT_CATALOG_COLUMNS,
            initial_headings,
            height=20,
            horizontal=True,
        )
        card_container.pack(fill="both", expand=True)
        self.card_tree.bind("<Button-3>", self._on_catalog_right_click)

    @staticmethod
    def _catalog_heading(key):
        labels = {
            "Database.set_card_pairs": "Printings · Set / card #",
            "Legality.Premier": "Legality · Premier",
            "Legality.Twin Suns": "Legality · Twin Suns",
            "Legality.Eternal": "Legality · Eternal",
        }
        if key in labels:
            return labels[key]
        group, _, field = key.partition(".")
        return f"{group} · {field}"

    def _update_legality_status(self):
        if hasattr(self, "catalog_legality_status_var"):
            self.catalog_legality_status_var.set(
                f"Local format rules reviewed {self._legality_rules['reviewed_at']}; "
                "they are not automatically updated. Official suspensions are labeled "
                "‘Suspended’; unknown source/set information remains unknown."
            )

    def _on_catalog_legality_filter_changed(self):
        self._catalog_legal_formats = {
            format_key for format_key, variable in self._catalog_legality_vars.items()
            if variable.get()
        }
        self._render_cards()
        self._persist_gui_preferences()

    def _open_legality_editor(self):
        window = tk.Toplevel(self.root)
        window.title("Configure card format rules")
        window.transient(self.root)
        window.geometry("720x780")
        window.minsize(620, 620)
        window.configure(bg=COLORS["background"])
        ttk.Label(
            window,
            text=(
                "These local reference rules are not refreshed automatically. Premier checks "
                "the configured eligible set codes, including reprints in those sets. Enter "
                "one suspended card per line as Name | Subtitle; use Name alone when it has "
                "no subtitle. Unknown set/source information is not treated as legal."
            ),
            wraplength=680,
        ).pack(anchor="w", padx=14, pady=(12, 8))

        reviewed = ttk.Frame(window)
        reviewed.pack(fill="x", padx=14, pady=(0, 8))
        ttk.Label(reviewed, text="Rules reviewed on (YYYY-MM-DD)").pack(side="left", padx=(0, 8))
        reviewed_var = tk.StringVar(value=self._legality_rules["reviewed_at"])
        ttk.Entry(reviewed, textvariable=reviewed_var, width=16).pack(side="left")

        ttk.Label(window, text="Premier-eligible booster set codes (one per line)").pack(
            anchor="w", padx=14
        )
        set_codes = tk.Text(
            window, height=4, wrap="word", background=COLORS["input"],
            foreground=COLORS["text"], insertbackground=COLORS["gold"],
        )
        set_codes.pack(fill="x", padx=14, pady=(3, 8))
        set_codes.insert("1.0", "\n".join(self._legality_rules["premier_legal_sets"]))

        suspended_fields = {}
        for format_key, label in FORMAT_LABELS.items():
            ttk.Label(window, text=f"{label} suspended cards (one per line)").pack(
                anchor="w", padx=14
            )
            field = tk.Text(
                window, height=4, wrap="word", background=COLORS["input"],
                foreground=COLORS["text"], insertbackground=COLORS["gold"],
            )
            field.pack(fill="x", padx=14, pady=(3, 8))
            field.insert("1.0", "\n".join(self._legality_rules["suspended"][format_key]))
            suspended_fields[format_key] = field

        actions = ttk.Frame(window)
        actions.pack(fill="x", padx=14, pady=(4, 12))

        def restore_defaults():
            defaults = normalize_legality_rules()
            reviewed_var.set(defaults["reviewed_at"])
            set_codes.delete("1.0", "end")
            set_codes.insert("1.0", "\n".join(defaults["premier_legal_sets"]))
            for format_key, field in suspended_fields.items():
                field.delete("1.0", "end")
                field.insert("1.0", "\n".join(defaults["suspended"][format_key]))

        def save_rules():
            try:
                rules = build_legality_rules(
                    reviewed_var.get(),
                    set_codes.get("1.0", "end-1c"),
                    {
                        format_key: field.get("1.0", "end-1c")
                        for format_key, field in suspended_fields.items()
                    },
                )
            except ValueError as error:
                messagebox.showerror("Invalid format rules", str(error), parent=window)
                return
            self._legality_rules = rules
            self._refresh_legality_annotations()
            self._update_legality_status()
            self._persist_gui_preferences()
            self.status_var.set(
                f"Saved local card format rules reviewed {rules['reviewed_at']}."
            )
            window.destroy()

        ttk.Button(actions, text="Restore official defaults", command=restore_defaults).pack(
            side="left"
        )
        ttk.Button(actions, text="Cancel", command=window.destroy).pack(side="right")
        ttk.Button(
            actions, text="Save rules", style="Accent.TButton", command=save_rules
        ).pack(side="right", padx=(0, 6))
        self._legality_editor_fields = {
            "reviewed_at": reviewed_var,
            "premier_sets": set_codes,
            "suspended": suspended_fields,
        }
        self._add_wheel_bindtag(window)
        return window

    @classmethod
    def _catalog_pair_label(cls, card):
        set_code = card.get("Database.set_code") or card.get("Catalog.Set") or card.get("Source.setCode")
        number = (
            card.get("Database.collector_number")
            or card.get("Catalog.Number")
            or card.get("Source.cardNumber")
        )
        variant = card.get("Catalog.VariantType") or card.get("Source.variantType")
        if isinstance(set_code, (tuple, list, set)):
            set_code = ", ".join(str(item) for item in set_code)
        if isinstance(number, (tuple, list, set)):
            number = ", ".join(str(item) for item in number)
        label = " ".join(str(item) for item in (set_code, f"#{number}" if number else None) if item)
        if variant:
            label += f" ({cls._catalog_value(variant)})"
        return label or "Unknown set / card #"

    @staticmethod
    def _catalog_value(value):
        if value is None:
            return ""
        if isinstance(value, (dict, list, tuple)):
            return json.dumps(value, ensure_ascii=False, sort_keys=True)
        return str(value)

    def _read_gui_preferences(self):
        try:
            with self.preferences_path.open("r", encoding="utf-8") as source:
                preferences = json.load(source)
            return preferences if isinstance(preferences, dict) else {}
        except (OSError, ValueError, AttributeError, TypeError):
            return {}

    def _read_value_filters(self, key):
        filters = self._gui_preferences.get(key, {})
        if not isinstance(filters, dict):
            return {}
        return {
            field: tuple(values)
            for field, values in filters.items()
            if isinstance(field, str)
            and isinstance(values, list)
            and values
            and all(isinstance(value, str) for value in values)
        }

    def _write_catalog_preferences(self):
        self.preferences_path.parent.mkdir(parents=True, exist_ok=True)
        preferences = dict(self._gui_preferences)
        preferences["catalog_legality_rules"] = self._legality_rules
        preferences["catalog_legal_formats"] = sorted(self._catalog_legal_formats)
        if self._visible_catalog_columns:
            preferences["catalog_visible_columns"] = self._visible_catalog_columns
        preferences["catalog_value_filters"] = {
            field: list(values) for field, values in self._catalog_value_filters.items()
        }
        analysis_filters = dict(self._analysis_filter_preferences)
        if self._selected_snapshot_id is not None and not self._combined_snapshot_ids:
            analysis_filters[str(self._selected_snapshot_id)] = {
                field: list(values)
                for field, values in self._analysis_filter_selections.items()
                if values
            }
        preferences["analysis_filters"] = analysis_filters
        combined_filters = dict(self._combined_analysis_filter_preferences)
        if self._combined_snapshot_ids:
            key = self._combined_filter_key(self._combined_snapshot_ids)
            combined_filters[key] = {
                field: list(values)
                for field, values in self._analysis_filter_selections.items()
                if values
            }
        preferences["combined_analysis_filters"] = combined_filters
        preferences["breakdown_column_filters"] = {
            key: list(values) for key, values in self._breakdown_column_filters.items()
        }
        preferences["deck_identities"] = self._deck_identity_by_snapshot
        temporary_path = self.preferences_path.with_suffix(self.preferences_path.suffix + ".tmp")
        temporary_path.write_text(
            json.dumps(preferences, indent=2),
            encoding="utf-8",
        )
        temporary_path.replace(self.preferences_path)
        self._gui_preferences = preferences
        self._analysis_filter_preferences = analysis_filters
        self._combined_analysis_filter_preferences = combined_filters

    @classmethod
    def _catalog_field_values(cls, card, key):
        value = card.get(key)
        if value is None or value == "":
            return ("(Blank)",)
        if key == "Catalog.Printings" and isinstance(value, (list, tuple, set)):
            labels = []
            for printing in value:
                parts = (
                    printing.get("set"), printing.get("number"), printing.get("variant"),
                    printing.get("rarity"), printing.get("printing_id"),
                )
                labels.append(" · ".join(str(part) for part in parts if part))
            return tuple(labels) or ("(Blank)",)
        if isinstance(value, (list, tuple, set)):
            return tuple(cls._catalog_value(item) for item in value) or ("(Blank)",)
        return (cls._catalog_value(value),)

    def _persist_gui_preferences(self):
        try:
            self._write_catalog_preferences()
        except OSError as error:
            self.status_var.set(f"Unable to save filter preferences: {error}")

    def _analysis_view_label(self):
        if self._combined_snapshot_ids:
            return "combined snapshots " + ", ".join(map(str, self._combined_snapshot_ids))
        return f"snapshot {self._selected_snapshot_id}"

    def _on_catalog_grouping_changed(self):
        self._display_cards = (
            self._group_catalog_printings(self._cards)
            if self.catalog_group_variants_var.get()
            else list(self._cards)
        )
        self._update_catalog_filters()
        self._render_cards()

    @classmethod
    def _group_catalog_printings(cls, cards):
        groups = {}
        signature_fields = (
            ("Database.card_type", "Catalog.Type", "Source.type"),
            ("Catalog.Aspects", "Source.aspects"),
            ("Catalog.Traits", "Source.traits"),
            ("Catalog.Arenas", "Source.arenas", "Source.arena"),
            ("Catalog.Unique", "Source.unique"),
            ("Catalog.Cost", "Source.cost"),
            ("Catalog.Power", "Source.power"),
            ("Catalog.HP", "Source.hp"),
            ("Catalog.FrontText", "Catalog.text", "Source.text", "Source.frontText"),
            ("Catalog.BackText", "Catalog.backText", "Source.backText", "Source.back_text"),
        )
        for index, card in enumerate(cards):
            name = card.get("Database.name") or card.get("Catalog.Name") or card.get("Source.name")
            subtitle = (
                card.get("Database.subtitle")
                or card.get("Catalog.Subtitle")
                or card.get("Source.subtitle")
            )
            if not name:
                key = ("unidentified-printing", index)
            else:
                signature = tuple(
                    cls._catalog_value(next(
                        (card[field] for field in fields if card.get(field) is not None), None
                    ))
                    for fields in signature_fields
                )
                key = (card_identity_key(name, subtitle), signature)
            groups.setdefault(key, []).append(card)

        grouped = []
        for records in groups.values():
            card = dict(records[0])
            printing_details = []
            printing_ids = []
            variants = set()
            for record in records:
                printing_id = (
                    record.get("Database.printing_id")
                    or record.get("Source.uuid")
                    or record.get("Source.id")
                    or record.get("Catalog.id")
                )
                if printing_id:
                    printing_ids.append(str(printing_id))
                variant = (
                    record.get("Catalog.VariantType")
                    or record.get("Catalog.variantType")
                    or record.get("Source.variantType")
                )
                if variant:
                    variant_values = variant if isinstance(variant, (list, tuple, set)) else (variant,)
                    variants.update(cls._catalog_value(item) for item in variant_values if item)
                printing_details.append({
                    "source_id": record.get("Source.id") or record.get("Catalog.id"),
                    "set": record.get("Database.set_code") or record.get("Catalog.Set"),
                    "number": record.get("Database.collector_number") or record.get("Catalog.Number"),
                    "variant": variant,
                    "rarity": record.get("Catalog.Rarity") or record.get("Source.rarity"),
                    "printing_id": printing_id,
                    "fields": record,
                })
            card["Database.printing_count"] = len(records)
            card["Database.printing_ids"] = tuple(printing_ids)
            card["Database.set_card_pairs"] = " | ".join(
                cls._catalog_pair_label(record) for record in records
            )
            if len(records) > 1:
                card["Database.set_code"] = tuple(sorted(
                    {str(record["Database.set_code"]) for record in records if record.get("Database.set_code")},
                    key=str.casefold,
                ))
                card["Database.collector_number"] = tuple(sorted(
                    {str(record["Database.collector_number"]) for record in records
                     if record.get("Database.collector_number")},
                    key=str.casefold,
                ))
                card["Catalog.Set"] = tuple(sorted(
                    {str(record["Catalog.Set"]) for record in records if record.get("Catalog.Set")},
                    key=str.casefold,
                ))
                card["Catalog.Number"] = tuple(sorted(
                    {str(record["Catalog.Number"]) for record in records if record.get("Catalog.Number")},
                    key=str.casefold,
                ))
                card["Catalog.Printings"] = printing_details
            else:
                card["Catalog.Printings"] = None
            if variants and len(records) > 1:
                card["Catalog.VariantType"] = tuple(sorted(variants, key=str.casefold))
            grouped.append(card)
        return grouped

    def _apply_catalog_visible_columns(self, columns, persist=False):
        visible = [key for key in dict.fromkeys(columns) if key in self._catalog_columns]
        if not visible:
            self.status_var.set("Keep at least one available catalog column visible.")
            return False
        self._visible_catalog_columns = visible
        self.card_tree.configure(columns=tuple(visible))
        for key in visible:
            width = 210 if key in {"Catalog.Name", "Catalog.Subtitle"} else 150
            self.card_tree.heading(
                key,
                text=self._catalog_columns[key],
                command=lambda selected=key: self._sort_tree(self.card_tree, selected),
            )
            self.card_tree.column(key, width=width, minwidth=80, stretch=True, anchor="w")
        if persist:
            try:
                self._write_catalog_preferences()
            except OSError as error:
                self.status_var.set(f"Unable to save catalog column preferences: {error}")
                return False
        self._render_cards()
        return True

    def _open_catalog_column_chooser(self):
        if not self._catalog_columns:
            self.status_var.set("Load the local card catalog before choosing columns.")
            return None
        window = tk.Toplevel(self.root)
        window.title("Choose card catalog columns")
        window.transient(self.root)
        window.geometry("520x560")
        window.configure(bg=COLORS["background"])
        ttk.Label(
            window,
            text="Search the available fields, then select which columns appear. Your choice is saved locally.",
            wraplength=480,
        ).pack(anchor="w", padx=12, pady=10)
        search_row = ttk.Frame(window)
        search_row.pack(fill="x", padx=12, pady=(0, 8))
        ttk.Label(search_row, text="Search columns").pack(side="left", padx=(0, 6))
        search_var = tk.StringVar()
        search_entry = ttk.Entry(search_row, textvariable=search_var)
        search_entry.pack(side="left", fill="x", expand=True)
        self._catalog_column_search_var = search_var
        content = ttk.Frame(window)
        content.pack(fill="both", expand=True, padx=12)
        canvas = tk.Canvas(content, background=COLORS["background"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(content, orient="vertical", command=canvas.yview)
        options = ttk.Frame(canvas)
        options.bind(
            "<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=options, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        variables = {
            key: tk.BooleanVar(value=key in self._visible_catalog_columns)
            for key in self._catalog_columns
        }
        self._catalog_column_variables = variables

        def render_columns(*_args):
            for child in options.winfo_children():
                child.destroy()
            query = search_var.get().strip().casefold()
            matches = [
                (key, heading) for key, heading in self._catalog_columns.items()
                if not query or query in key.casefold() or query in heading.casefold()
            ]
            for key, heading in matches:
                ttk.Checkbutton(options, text=heading, variable=variables[key]).pack(
                    anchor="w", pady=1
                )
            self._catalog_column_search_status_var.set(
                f"{len(matches):,} matching column(s)"
            )

        self._catalog_column_search_status_var = tk.StringVar()
        ttk.Label(window, textvariable=self._catalog_column_search_status_var).pack(
            anchor="w", padx=12, pady=(0, 4)
        )
        search_var.trace_add("write", render_columns)
        render_columns()

        actions = ttk.Frame(window)
        actions.pack(fill="x", padx=12, pady=10)

        def save():
            selected = [key for key, variable in variables.items() if variable.get()]
            if self._apply_catalog_visible_columns(selected, persist=True):
                window.destroy()

        ttk.Button(actions, text="Cancel", command=window.destroy).pack(side="right")
        ttk.Button(actions, text="Save columns", style="Accent.TButton", command=save).pack(
            side="right", padx=(0, 6)
        )
        self._register_scroll_widget(canvas, canvas)
        self._register_scroll_widget(scrollbar, canvas)
        self._add_wheel_bindtag(window)
        search_entry.focus_set()
        return window

    def _update_catalog_filters(self):
        labels = {
            "Catalog.Type": "Type",
            "Catalog.Set": "Set",
            "Catalog.Aspects": "Aspect",
        }
        for key, variable in self._catalog_filter_vars.items():
            selected = self._catalog_value_filters.get(key)
            variable.set(
                f"{labels[key]}: {len(selected)} selected" if selected
                else f"{labels[key]}: All"
            )

    def _start_background(self, label, action, on_success, operation="analysis"):
        if operation in self._active_operations:
            self.status_var.set("This type of local operation is already in progress; wait for it to finish.")
            return False
        self._active_operations.add(operation)
        self._busy = bool(self._active_operations)
        self.status_var.set(label)

        def worker():
            try:
                result = action()
                self._worker_queue.put((operation, result, None, on_success))
            except Exception as error:
                self._worker_queue.put((operation, None, error, on_success))

        threading.Thread(target=worker, name="swu-local-work", daemon=True).start()
        return True

    def _drain_worker_results(self):
        try:
            while True:
                operation, result, error, on_success = self._worker_queue.get_nowait()
                self._active_operations.discard(operation)
                self._busy = bool(self._active_operations)
                if error is not None:
                    self.status_var.set(f"Error: {error}")
                    if on_success == self._on_catalog_loaded:
                        self.catalog_status_var.set(f"Catalog unavailable: {error}")
                else:
                    try:
                        on_success(result)
                    except Exception as callback_error:
                        self.status_var.set(f"Error: {callback_error}")
        except queue.Empty:
            pass
        try:
            self._poll_after_id = self.root.after(80, self._drain_worker_results)
        except tk.TclError:
            pass

    def close(self):
        if self._poll_after_id is not None:
            try:
                self.root.after_cancel(self._poll_after_id)
            except tk.TclError:
                pass
            self._poll_after_id = None
        for bindtag in (*self._wheel_bound_toplevels, self._wheel_tag):
            for sequence in ("<MouseWheel>", "<Shift-MouseWheel>", "<Button-4>", "<Button-5>"):
                try:
                    self.root.unbind_class(bindtag, sequence)
                except tk.TclError:
                    pass
        self._wheel_bound_toplevels.clear()
        self.close_chart_window()
        self.close_deck_window()
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def _set_status_from_import(self, result, duplicate_label):
        duplicate = "  •  exact duplicate; existing snapshot retained" if result.duplicate else ""
        warning_count = len(result.warnings)
        suffix = f"  •  {warning_count} warning(s)" if warning_count else ""
        record_id = getattr(result, "snapshot_id", getattr(result, "benchmark_id", "unknown"))
        self.status_var.set(f"{duplicate_label} {record_id}{duplicate}{suffix}")

    def import_snapshot(self):
        path = self.personal_file_var.get().strip()
        deck_id = self.deck_var.get().strip()
        if not path:
            self.status_var.set(
                "Choose a validated CSV in the local folder, or use ‘Add CSV to folder…’ to add one."
            )
            return False
        if not deck_id:
            self.status_var.set("Enter a deck name so snapshots and duplicate checks are grouped correctly.")
            return False

        def action():
            return import_karabast(
                path,
                deck_id,
                database_path=self.analysis_database_path,
                card_database_path=self.card_database_path,
            )

        return self._start_background(
            "Validating and importing the selected personal snapshot offline…",
            action,
            self._on_snapshot_imported,
        )

    def _on_snapshot_imported(self, result):
        self._set_status_from_import(result, "Imported snapshot")
        if result.warnings:
            self.summary_warnings_var.set("\n".join(result.warnings))
        self.refresh_snapshots()
        self.select_snapshot(result.snapshot_id)

    def rename_selected_snapshot(self):
        if self._combined_snapshot_ids:
            self.status_var.set("Switch to one snapshot before renaming its deck identity.")
            return False
        if self._selected_snapshot_id is None:
            self.status_var.set("Select a saved snapshot before changing its deck name.")
            return False
        deck_id = self.deck_var.get().strip()
        if not deck_id:
            self.status_var.set("Enter a non-empty deck name before saving the selected snapshot.")
            return False
        try:
            renamed = rename_snapshot(
                self._selected_snapshot_id,
                deck_id,
                database_path=self.analysis_database_path,
            )
        except Exception as error:
            self.status_var.set(f"Unable to rename snapshot: {error}")
            return False
        self.refresh_snapshots()
        self.select_snapshot(renamed["snapshot_id"])
        self.status_var.set(
            f"Renamed snapshot {renamed['snapshot_id']} to deck ‘{renamed['deck_id']}’."
        )
        return True

    def refresh_snapshots(self):
        try:
            snapshots = list_snapshots(database_path=self.analysis_database_path)
        except Exception as error:
            self.status_var.set(f"Unable to read personal snapshots: {error}")
            return
        self._snapshots_by_id = {row["snapshot_id"]: row for row in snapshots}
        for item in self.snapshot_tree.get_children(""):
            self.snapshot_tree.delete(item)
        for snapshot in snapshots:
            values = (
                snapshot["snapshot_id"], snapshot["deck_id"], snapshot["source_filename"],
                _display_import_date(snapshot["imported_at"]), snapshot["row_count"],
            )
            self.snapshot_tree.insert("", "end", iid=str(snapshot["snapshot_id"]), values=values)
        if self._combined_snapshot_ids and all(
            snapshot_id in self._snapshots_by_id for snapshot_id in self._combined_snapshot_ids
        ):
            self._update_summary()
        elif self._selected_snapshot_id not in self._snapshots_by_id:
            self._combined_snapshot_ids = None
            self._update_combined_controls()
            self._selected_snapshot_id = None
            self.snapshot_label_var.set("Select a snapshot to see its results.")
            self.compare_snapshot_var.set("No snapshot selected")
            self._update_comparison_identity_controls()
            self._clear_hri_comparison()
            self._clear_analysis_display()
        else:
            self.select_snapshot(self._selected_snapshot_id)

    def select_snapshot(self, snapshot_id):
        snapshot_id = int(snapshot_id)
        snapshot = self._snapshots_by_id.get(snapshot_id)
        if snapshot is None:
            self.status_var.set(f"Snapshot {snapshot_id} is not available in the selected database.")
            return False
        if self._deck_window is not None and snapshot_id != self._selected_snapshot_id:
            self.close_deck_window()
        self._combined_snapshot_ids = None
        self._selected_snapshot_id = snapshot_id
        self._update_combined_controls()
        item_id = str(snapshot_id)
        if self.snapshot_tree.selection() != (item_id,):
            self.snapshot_tree.selection_set(item_id)
        if self.snapshot_tree.focus() != item_id:
            self.snapshot_tree.focus(item_id)
        self.compare_snapshot_var.set(f"{snapshot_id}  •  {snapshot['deck_id']}")
        self._update_comparison_identity_controls()
        self._clear_hri_comparison()
        self.snapshot_label_var.set(
            f"Snapshot {snapshot_id} • {snapshot['deck_id']} • {snapshot['source_filename']} • "
            f"{snapshot['outcome_unit']} results"
        )
        self.deck_var.set(snapshot["deck_id"])
        saved_filters = self._analysis_filter_preferences.get(str(snapshot_id), {})
        self._analysis_filter_selections = {
            field: tuple(values)
            for field, values in saved_filters.items()
            if field in {"leader", "base", "aspect", "opponent"}
            and isinstance(values, list)
            and values
        } if isinstance(saved_filters, dict) else {}
        for field in ("leader", "base", "aspect", "opponent"):
            selected_values = self._analysis_filter_selections.get(field)
            self.filter_vars[field].set(
                f"{len(selected_values)} selected" if selected_values else ALL_FILTERS
            )
        self._update_summary()
        return True

    def open_deck_window(self):
        if self._selected_snapshot_id is None or self._combined_snapshot_ids:
            self.status_var.set("Select one saved snapshot before opening its deck list.")
            return False
        if self._deck_window is not None:
            self._deck_window.lift()
            return True
        snapshot_id = self._selected_snapshot_id
        self._deck_cards = ()
        self._deck_column_filters = {}
        self._deck_item_indexes = {}
        self._selected_deck_index = None
        window = tk.Toplevel(self.root)
        self._deck_window = window
        window.title(f"Deck list • Snapshot {snapshot_id}")
        window.geometry("1100x700")
        window.minsize(700, 450)
        window.protocol("WM_DELETE_WINDOW", self.close_deck_window)
        panel = ttk.Frame(window, padding=12)
        panel.pack(fill="both", expand=True)
        ttk.Label(panel, text="CURRENT DECK LIST", style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            panel, text="Current online or imported list, not a historical record of this snapshot. "
            "Links may be unlisted: sending one shares access with SWU API.", wraplength=950,
        ).pack(anchor="w", pady=(2, 8))
        line = ttk.Frame(panel)
        line.pack(fill="x")
        ttk.Label(line, text="Public deck link").pack(side="left", padx=(0, 5))
        links = self._gui_preferences.get("deck_links", {})
        saved = links.get(str(snapshot_id), "") if isinstance(links, dict) else ""
        self.deck_link_var = tk.StringVar(value=saved if isinstance(saved, str) else "")
        ttk.Entry(line, textvariable=self.deck_link_var).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Save link", command=self.save_deck_link).pack(side="left", padx=4)
        ttk.Button(line, text="Open source", command=self.open_deck_source).pack(side="left")
        controls = ttk.Frame(panel)
        controls.pack(fill="x", pady=7)
        ttk.Button(controls, text="GET CURRENT DECK…", style="Accent.TButton",
                   command=self.refresh_deck_online).pack(side="left")
        ttk.Button(controls, text="Open JSON or text…", command=self.choose_deck_file).pack(side="left", padx=6)
        ttk.Button(controls, text="Show link QR", command=self.show_deck_qr).pack(side="left")
        ttk.Button(controls, text="Clear filters", command=self.clear_deck_filters).pack(side="right")
        self.deck_qr_label = ttk.Label(panel)
        self._deck_qr_photo = None
        self.deck_status_var = tk.StringVar(
            value="Enter a link or open a deck export. No request is automatic. "
            "Right-click a column heading to filter; use Clear filters to reset."
        )
        ttk.Label(panel, textvariable=self.deck_status_var, wraplength=950,
                  foreground=COLORS["gold"]).pack(anchor="w", pady=(0, 5))
        self.deck_info_var = tk.StringVar(value="")
        ttk.Label(panel, textvariable=self.deck_info_var, wraplength=950).pack(anchor="w")
        columns = ("section", "count", "name", "subtitle", "id", "type", "cost", "aspects", "resolution", "text")
        headings = ("Section", "Count", "Card name", "Subtitle", "Source ID", "Type", "Cost", "Aspects", "Match", "Text preview")
        container, self.deck_tree = self._tree(panel, columns, headings, height=10, horizontal=True)
        self._bind_sorting(self.deck_tree, columns)
        self.deck_tree.bind("<Button-3>", self._on_deck_right_click)
        self.deck_tree.bind("<<TreeviewSelect>>", self._on_deck_selection_changed)
        self.deck_tree.configure(selectmode="browse")
        for column, width in (("section", 100), ("count", 55), ("name", 170), ("subtitle", 160),
                              ("id", 95), ("type", 100), ("cost", 55), ("aspects", 130),
                              ("resolution", 170), ("text", 300)):
            self.deck_tree.column(column, width=width, minwidth=45, stretch=False)
        container.pack(fill="both", expand=True, pady=(5, 0))
        self.deck_text_title_var = tk.StringVar(value="Select a row to read complete card text.")
        ttk.Label(panel, textvariable=self.deck_text_title_var, style="Section.TLabel").pack(
            anchor="w", pady=(8, 3)
        )
        text_frame = ttk.Frame(panel)
        text_frame.pack(fill="x")
        self.deck_text = tk.Text(
            text_frame, height=5, wrap="word", state="disabled",
            background=COLORS["tree"], foreground=COLORS["text"],
            insertbackground=COLORS["text"], relief="flat", padx=8, pady=6,
        )
        text_scrollbar = ttk.Scrollbar(text_frame, orient="vertical", command=self.deck_text.yview)
        self.deck_text.configure(yscrollcommand=text_scrollbar.set)
        self.deck_text.pack(side="left", fill="both", expand=True)
        text_scrollbar.pack(side="right", fill="y")
        self._register_scroll_widget(self.deck_text, self.deck_text)
        self._register_scroll_widget(text_scrollbar, self.deck_text)
        self.deck_link_var.trace_add("write", lambda *_: self._invalidate_deck_view())
        self._add_wheel_bindtag(window)
        return True

    def _invalidate_deck_view(self):
        self._deck_request_version += 1
        if self._selected_snapshot_id is not None:
            self._deck_identity_by_snapshot.pop(str(self._selected_snapshot_id), None)
            self._persist_gui_preferences()
            self._update_comparison_identity_controls()
            self._clear_hri_comparison()
        if self._deck_window is not None:
            self._clear_deck_selection()
            self._deck_cards = ()
            self._render_deck_rows()
            self._clear_deck_card_text()
            self.deck_info_var.set("")
            self.deck_qr_label.pack_forget()
            self._deck_qr_photo = None
            self.deck_status_var.set("Link changed; refresh to display its current deck.")

    def close_deck_window(self):
        self._deck_request_version += 1
        window, self._deck_window = self._deck_window, None
        self._deck_cards = ()
        self._deck_column_filters = {}
        self._deck_item_indexes = {}
        self._selected_deck_index = None
        if window is not None:
            try:
                window.destroy()
            except tk.TclError:
                pass

    def save_deck_link(self):
        if self._deck_window is None:
            return False
        url = self.deck_link_var.get().strip()
        try:
            if url:
                url = validate_deck_url(url)
            links = self._gui_preferences.get("deck_links", {})
            links = dict(links) if isinstance(links, dict) else {}
            key = str(self._selected_snapshot_id)
            if url:
                links[key] = url
            else:
                links.pop(key, None)
            self._gui_preferences["deck_links"] = links
            self._write_catalog_preferences()
        except (DecklistError, OSError) as error:
            self.deck_status_var.set(f"Cannot save link: {error}")
            return False
        self.deck_status_var.set("Link saved locally for this snapshot." if url else "Saved link removed.")
        return True

    def open_deck_source(self):
        try:
            url = validate_deck_url(self.deck_link_var.get())
            if not webbrowser.open(url):
                raise OSError("No browser accepted the link")
        except (DecklistError, OSError) as error:
            self.deck_status_var.set(f"Cannot open source: {error}")
            return False
        return True

    def show_deck_qr(self):
        try:
            png = make_deck_qr(self.deck_link_var.get())
            self._deck_qr_photo = tk.PhotoImage(data=base64.b64encode(png))
            self.deck_qr_label.configure(image=self._deck_qr_photo)
            self.deck_qr_label.pack(anchor="w", before=self.deck_tree.master)
        except (DecklistError, tk.TclError, OSError) as error:
            self.deck_status_var.set(f"Cannot display QR: {error}")
            return False
        return True

    def refresh_deck_online(self):
        try:
            url = validate_deck_url(self.deck_link_var.get())
        except DecklistError as error:
            self.deck_status_var.set(str(error))
            return False
        return self._start_deck_load(lambda: fetch_decklist(url), f"Retrieving {url}…")

    def choose_deck_file(self):
        path = filedialog.askopenfilename(
            parent=self._deck_window, title="Open deck export",
            filetypes=(("Deck JSON or text", "*.json *.txt"), ("All files", "*.*")),
        )
        if not path:
            return False
        return self._start_deck_load(lambda: load_deck_file(path), f"Opening {Path(path).name}…")

    def _start_deck_load(self, load, label):
        if "deck-list" in self._active_operations:
            self.deck_status_var.set("A deck request is already in progress; wait for it to finish.")
            return False
        self._invalidate_deck_view()
        version = self._deck_request_version
        window = self._deck_window
        snapshot_id = self._selected_snapshot_id
        self.deck_status_var.set(label)

        def action():
            try:
                return resolve_decklist(load(), database_path=self.card_database_path), None
            except Exception as error:
                return None, str(error)

        def completed(result):
            if (self._deck_window is not window or self._deck_request_version != version
                    or self._selected_snapshot_id != snapshot_id or self._combined_snapshot_ids):
                return
            deck, error = result
            if error:
                self.deck_status_var.set(f"Unable to load deck: {error}")
                self.status_var.set(f"Unable to load deck: {error}")
                return
            self._show_decklist(deck)

        return self._start_background(label, action, completed, operation="deck-list")

    def _show_decklist(self, deck):
        self._clear_deck_selection()
        self._deck_cards = tuple(deck.cards)
        totals = {section: 0 for section in SECTIONS}
        unresolved = 0
        for card in deck.cards:
            totals[card.section] += card.count
            if card.resolution in {"Ambiguous", "Not in local catalog"}:
                unresolved += 1
        self._render_deck_rows()
        author = f" • {deck.author}" if deck.author else ""
        counts = "  •  ".join(f"{section}: {count}" for section, count in totals.items() if count)
        self.deck_info_var.set(f"{deck.name}{author}  |  {counts}")
        self.deck_status_var.set(
            f"Loaded {len(deck.cards)} rows at {_display_import_date(deck.retrieved_at)}; "
            f"{unresolved} unresolved or ambiguous. Source: {deck.source or 'local import'}. "
            "This is not a historical snapshot of the deck."
        )
        identity = self._decklist_hri_identity(deck)
        if self._selected_snapshot_id is not None and identity:
            self._deck_identity_by_snapshot[str(self._selected_snapshot_id)] = {
                **identity,
                "source": "deck-list",
                "retrieved_at": deck.retrieved_at or "",
                "deck_name": deck.name or "",
                "deck_source": deck.source or "",
            }
        elif self._selected_snapshot_id is not None:
            self._deck_identity_by_snapshot.pop(str(self._selected_snapshot_id), None)
        self._persist_gui_preferences()
        self._update_comparison_identity_controls()
        self._clear_hri_comparison()
        self.status_var.set("Deck list loaded; source cards and personal results remain separate.")

    @staticmethod
    def _decklist_hri_identity(deck):
        leaders = [card for card in deck.cards if card.section in {"Leader", "Second leader"}]
        bases = [card for card in deck.cards if card.section == "Base"]
        if len(leaders) != 1 or len(bases) != 1:
            return None
        leader, base = leaders[0], bases[0]
        if not leader.name or not base.name:
            return None
        if leader.resolution == "Ambiguous" or base.resolution == "Ambiguous":
            return None
        leader_name = str(leader.name).strip()
        subtitle = str(leader.subtitle or "").strip()
        if subtitle and subtitle != "—":
            leader_name = f"{leader_name} | {subtitle}"
        return {"leader": leader_name, "base": str(base.name).strip()}

    @staticmethod
    def _deck_row_values(card):
        return (
            card.section,
            card.count,
            card.name or "Unknown",
            card.subtitle or "—",
            card.card_id or "—",
            card.card_type or "—",
            card.cost if card.cost is not None else "—",
            card.aspects or "—",
            card.resolution or "—",
            SWUAnalysisApp._deck_text_preview(card.text),
        )

    @staticmethod
    def _deck_text_preview(text, limit=120):
        preview = " ".join(str(text or "").split())
        if not preview:
            return "No card text available"
        return preview if len(preview) <= limit else f"{preview[:limit - 1].rstrip()}…"

    def _render_deck_rows(self):
        if self._deck_window is None:
            return
        columns = tuple(self.deck_tree.cget("columns"))
        selected_items = self.deck_tree.selection()
        if selected_items:
            selected_index = self._deck_item_indexes.get(selected_items[0])
            if selected_index is not None:
                self._selected_deck_index = selected_index
        selected_index = self._selected_deck_index
        self._updating_deck_rows = True
        try:
            self.deck_tree.delete(*self.deck_tree.get_children())
            self._deck_item_indexes.clear()
            for index, card in enumerate(self._deck_cards):
                values = self._deck_row_values(card)
                if any(
                    column in self._deck_column_filters
                    and str(values[column_index]) not in self._deck_column_filters[column]
                    for column_index, column in enumerate(columns)
                ):
                    continue
                item = f"deck-card-{index}"
                self.deck_tree.insert("", "end", iid=item, values=values)
                self._deck_item_indexes[item] = index
        finally:
            self._updating_deck_rows = False
        if selected_index in self._deck_item_indexes.values():
            item = f"deck-card-{selected_index}"
            self.deck_tree.selection_set(item)
            self.deck_tree.focus(item)
            self._show_deck_card_text(selected_index)
        else:
            self._selected_deck_index = None
            self._clear_deck_card_text()

    def _on_deck_selection_changed(self, _event=None):
        if self._updating_deck_rows or self._deck_window is None:
            return
        selected = self.deck_tree.selection()
        index = self._deck_item_indexes.get(selected[0]) if selected else None
        self._selected_deck_index = index
        if index is None:
            self._clear_deck_card_text()
        else:
            self._show_deck_card_text(index)

    def _clear_deck_selection(self):
        self._selected_deck_index = None
        if self._deck_window is None:
            return
        try:
            selected = self.deck_tree.selection()
            if selected:
                self.deck_tree.selection_remove(*selected)
        except tk.TclError:
            pass

    def _show_deck_card_text(self, index):
        if not 0 <= index < len(self._deck_cards):
            self._clear_deck_card_text()
            return
        card = self._deck_cards[index]
        identity = card.name or "Unknown card"
        if card.subtitle:
            identity = f"{identity} | {card.subtitle}"
        self.deck_text_title_var.set(f"{card.section}: {identity}")
        text = str(card.text or "")
        if not text.strip():
            text = "No card text is available in the local catalog for this card."
        self.deck_text.configure(state="normal")
        self.deck_text.delete("1.0", "end")
        self.deck_text.insert("1.0", text)
        self.deck_text.configure(state="disabled")
        self.deck_text.yview_moveto(0)

    def _clear_deck_card_text(self):
        if self._deck_window is None:
            return
        self.deck_text_title_var.set("Select a row to read complete card text.")
        self.deck_text.configure(state="normal")
        self.deck_text.delete("1.0", "end")
        self.deck_text.configure(state="disabled")

    def _open_deck_column_filter(self, column):
        columns = tuple(self.deck_tree.cget("columns"))
        if column not in columns:
            return None
        column_index = columns.index(column)
        options = sorted(
            {str(self._deck_row_values(card)[column_index]) for card in self._deck_cards},
            key=str.casefold,
        )
        selected = self._deck_column_filters.get(column, tuple(options))
        return self._open_selection_dialog(
            f"Filter {self.deck_tree.heading(column, 'text')}",
            options,
            selected,
            lambda values: self._apply_deck_column_filter(column, values),
            allow_empty=True,
        )

    def _apply_deck_column_filter(self, column, values):
        options = {
            str(self._deck_row_values(card)[tuple(self.deck_tree.cget("columns")).index(column)])
            for card in self._deck_cards
        }
        selected = tuple(sorted(set(values), key=str.casefold))
        if set(selected) == options:
            self._deck_column_filters.pop(column, None)
        else:
            self._deck_column_filters[column] = selected
        self._render_deck_rows()

    def _on_deck_right_click(self, event):
        tree = event.widget
        if tree.identify_region(event.x, event.y) != "heading":
            return None
        column_number = int(tree.identify_column(event.x).lstrip("#") or 0) - 1
        columns = tuple(tree.cget("columns"))
        if 0 <= column_number < len(columns):
            self._open_deck_column_filter(columns[column_number])
            return "break"
        return None

    def clear_deck_filters(self):
        self._deck_column_filters.clear()
        self._render_deck_rows()
        if self._deck_cards:
            self.deck_status_var.set("Cleared deck-list filters; showing all loaded cards.")
        return True

    def open_snapshot_combination(self):
        snapshots = tuple(self._snapshots_by_id.values())
        if len(snapshots) < 2:
            self.status_var.set("Import at least two snapshots before combining their results.")
            return False
        labels = {}
        for snapshot in snapshots:
            label = (
                f"{snapshot['snapshot_id']} · {snapshot['deck_id']} · "
                f"{snapshot['source_filename']}"
            )
            labels[label] = snapshot["snapshot_id"]
        self._snapshot_selection_labels = labels
        selected_ids = set(self._combined_snapshot_ids or ())
        if not selected_ids and self._selected_snapshot_id is not None:
            selected_ids.add(self._selected_snapshot_id)
        selected_labels = tuple(
            label for label, snapshot_id in labels.items() if snapshot_id in selected_ids
        )
        return self._open_selection_dialog(
            "Combine independent snapshots",
            tuple(labels),
            selected_labels,
            self._apply_snapshot_combination,
        )

    def _apply_snapshot_combination(self, selected_labels):
        snapshot_ids = tuple(
            self._snapshot_selection_labels[label]
            for label in selected_labels
            if label in self._snapshot_selection_labels
        )
        if len(snapshot_ids) < 2:
            self.status_var.set("Select at least two snapshots to create a combined view.")
            return False
        snapshots = [self._snapshots_by_id[snapshot_id] for snapshot_id in snapshot_ids]
        if len({snapshot["file_sha256"] for snapshot in snapshots}) != len(snapshots):
            self.status_var.set("Cannot combine snapshots with identical file content.")
            return False
        known_units = {snapshot["outcome_unit"] for snapshot in snapshots} - {"unknown"}
        if len(known_units) > 1:
            self.status_var.set("Cannot combine match and game results; the result units conflict.")
            return False
        unknown_units = any(snapshot["outcome_unit"] == "unknown" for snapshot in snapshots)
        message = (
            "The selected snapshots may contain overlapping results. Confirm only if each file "
            "represents a distinct, non-overlapping set of outcomes. Different deck names or "
            "files do not prove that the results are disjoint. The app cannot detect partial overlap."
        )
        if unknown_units:
            message += (
                " At least one snapshot has an unspecified result unit, so combined counts will "
                "retain that uncertainty."
            )
        if not messagebox.askyesno("Confirm distinct outcomes", message, parent=self.root):
            self.status_var.set("Combination canceled; the current snapshot view is unchanged.")
            return False

        self.close_deck_window()
        self._combined_snapshot_ids = snapshot_ids
        key = self._combined_filter_key(snapshot_ids)
        saved_filters = self._combined_analysis_filter_preferences.get(key, {})
        self._analysis_filter_selections = {
            field: tuple(values)
            for field, values in saved_filters.items()
            if field in {"leader", "base", "aspect", "opponent"}
            and isinstance(values, list)
            and values
        } if isinstance(saved_filters, dict) else {}
        self._update_combined_controls()
        for field in ("leader", "base", "aspect"):
            selected = self._analysis_filter_selections.get(field)
            self.filter_vars[field].set(f"{len(selected)} selected" if selected else ALL_FILTERS)
        self._update_summary()
        self._persist_gui_preferences()
        self.status_var.set(f"Showing combined results from {len(snapshot_ids)} snapshots.")
        return True

    def show_single_snapshot(self):
        snapshot_id = self._selected_snapshot_id
        if snapshot_id is None and self._combined_snapshot_ids:
            snapshot_id = self._combined_snapshot_ids[0]
        if snapshot_id is None:
            self.status_var.set("Select a saved snapshot before switching to a single-snapshot view.")
            return False
        return self.select_snapshot(snapshot_id)

    def _update_combined_controls(self):
        combined = bool(self._combined_snapshot_ids)
        state = "disabled" if combined else "normal"
        for widget in (
            self.snapshot_rename_button,
            self.hri_request_button,
            self.hri_compare_button,
            self.hri_export_button,
        ):
            widget.configure(state=state)
        self.single_snapshot_button.configure(state="normal" if combined else "disabled")
        if combined:
            deck_labels = [
                f"{snapshot_id}: {self._snapshots_by_id[snapshot_id]['deck_id']}"
                for snapshot_id in self._combined_snapshot_ids
            ]
            self.snapshot_label_var.set(
                "Combined view • " + " + ".join(deck_labels)
            )
            self.hri_summary_var.set(
                "Choose one snapshot before comparing with HRI; combined personal results cannot be matched to a single tournament archetype."
            )
            self.compare_snapshot_var.set("Combined snapshots — select one snapshot to compare")
            self.compare_identity_var.set("Deck identity is unavailable for a combined snapshot view.")
            self.compare_leader_combo.grid_remove()
            self.compare_base_combo.grid_remove()
        elif self._selected_snapshot_id is not None:
            snapshot = self._snapshots_by_id[self._selected_snapshot_id]
            self.compare_snapshot_var.set(
                f"{self._selected_snapshot_id}  •  {snapshot['deck_id']}"
            )
            self._update_comparison_identity_controls()
            self.hri_summary_var.set(
                f"Snapshot {self._selected_snapshot_id} selected. Choose an HRI period to compare."
            )
        else:
            self.compare_snapshot_var.set("No snapshot selected")
            self.compare_identity_var.set("Select a snapshot to load its deck identity.")
            self.compare_leader_combo.grid_remove()
            self.compare_base_combo.grid_remove()

    def _on_snapshot_selected(self, _event=None):
        selected = self.snapshot_tree.selection()
        if selected:
            self.select_snapshot(int(selected[0]))

    def _active_filters(self):
        filters = {}
        for field, variable in self.filter_vars.items():
            selected = self._analysis_filter_selections.get(field)
            if selected:
                filters[field] = selected
            elif (value := variable.get()) and value != ALL_FILTERS:
                filters[field] = value
        return filters

    def _update_summary(self):
        if self._selected_snapshot_id is None:
            self._clear_analysis_display()
            return
        summarizer = summarize_snapshots if self._combined_snapshot_ids else summarize_snapshot
        selection = self._combined_snapshot_ids or self._selected_snapshot_id
        combination_options = {"confirm_disjoint": True} if self._combined_snapshot_ids else {}
        common_options = {
            "database_path": self.analysis_database_path,
            "card_database_path": self.card_database_path,
            **combination_options,
        }
        try:
            overall_result = summarizer(selection, **common_options)
            active_filters = self._active_filters()
            result = (
                summarizer(selection, filters=active_filters, **common_options)
                if active_filters else overall_result
            )
        except Exception as error:
            self._clear_analysis_display()
            self.status_var.set(f"Unable to analyze {self._analysis_view_label()}: {error}")
            return
        self._last_summary = result
        self._last_overall_summary = overall_result
        self._set_deck_stats(overall_result, result)
        self.summary_definition_var.set(
            f"{result.denominator_definition}  {result.frequency_definition}"
        )
        self.summary_warnings_var.set("\n".join(result.warnings))
        choices_result = overall_result
        self._set_filter_choices("leader", [group.label for group in choices_result.by_leader])
        self._set_filter_choices("base", [group.label for group in choices_result.by_base])
        aspects = sorted(
            {
                aspect.strip()
                for group in choices_result.by_aspect
                for aspect in group.label.split(",")
                if aspect.strip() and aspect != "Unknown"
            },
            key=str.casefold,
        )
        self._set_filter_choices("aspect", aspects)
        self._set_filter_choices(
            "opponent", [group.label for group in choices_result.opponent_frequency]
        )
        self._refresh_chart_filter_labels()
        self._render_breakdown()
        self._request_chart_preview()

    def _set_deck_stats(self, overall_result, filtered_result):
        for item in self.deck_stats_tree.get_children(""):
            self.deck_stats_tree.delete(item)
        for item_id, label, result in (
            ("overall", "Overall", overall_result),
            ("filtered", "Filtered", filtered_result),
        ):
            if result is None:
                values = (label, "—", "—", "—", "—", "—")
            else:
                values = (
                    label,
                    f"{result.wins:,}",
                    f"{result.losses:,}",
                    f"{result.outcomes:,}",
                    _percentage(result.win_rate),
                    _interval(result.wilson_95),
                )
            self.deck_stats_tree.insert("", "end", iid=item_id, values=values)

    def _clear_analysis_display(self):
        self._last_summary = None
        self._last_overall_summary = None
        self._set_deck_stats(None, None)
        self.summary_definition_var.set(
            "Opponent frequency is personal to the selected snapshot; it is not overall meta share."
        )
        self.summary_warnings_var.set("")
        for item in self.breakdown_tree.get_children(""):
            self.breakdown_tree.delete(item)
        self._request_chart_preview()

    def _set_filter_choices(self, field, choices):
        choices = sorted(set(choices), key=str.casefold)
        self._filter_choices[field] = choices
        selected = self._analysis_filter_selections.get(field)
        if selected:
            selected = tuple(value for value in selected if value in choices)
            if selected:
                self._analysis_filter_selections[field] = selected
                self.filter_vars[field].set(f"{len(selected)} selected")
            else:
                self._analysis_filter_selections.pop(field, None)
                self.filter_vars[field].set(ALL_FILTERS)
        else:
            current = self.filter_vars[field].get()
            self.filter_vars[field].set(current if current in choices else ALL_FILTERS)

    def _refresh_chart_filter_labels(self):
        labels = {
            "leader": "Leader",
            "base": "Base",
            "aspect": "Aspect",
            "opponent": "Opponent",
        }
        for field, variable in self._chart_filter_vars.items():
            selected = self._analysis_filter_selections.get(field)
            value = f"{len(selected)} selected" if selected else "All"
            variable.set(f"{labels[field]}: {value}")

    def _on_filter_changed(self, _event=None):
        self._update_summary()
        self._persist_gui_preferences()

    def _on_breakdown_right_click(self, event):
        tree = event.widget
        if tree.identify_region(event.x, event.y) != "heading":
            return None
        column_number = int(tree.identify_column(event.x).lstrip("#") or 0) - 1
        columns = tree.cget("columns")
        if not 0 <= column_number < len(columns):
            return None
        column = columns[column_number]
        dimension = {
            "Opponent matchups": "opponent",
            "Leader": "leader",
            "Base": "base",
            "Aspect": "aspect",
        }.get(self.breakdown_var.get())
        if column == "label" and dimension:
            options = list(self._filter_choices.get(dimension, ()))
        else:
            rows = [tree.item(item, "values") for item in tree.get_children("")]
            options = sorted(
                {str(row[column_number]) for row in rows if column_number < len(row)},
                key=str.casefold,
            )
        selected = self._breakdown_column_filters.get(
            self._breakdown_filter_key(column), tuple(options)
        )
        self._open_selection_dialog(
            f"Filter {tree.heading(column, 'text')}",
            options,
            selected,
            lambda values: self._apply_breakdown_column_filter(column, values),
        )
        return "break"

    @staticmethod
    def _combined_filter_key(snapshot_ids):
        return ",".join(str(snapshot_id) for snapshot_id in sorted(snapshot_ids))

    def _active_filter_preference_key(self):
        if self._combined_snapshot_ids:
            return self._combined_filter_key(self._combined_snapshot_ids)
        return str(self._selected_snapshot_id)

    def _breakdown_filter_key(self, column):
        return f"{self._active_filter_preference_key()}|{self.breakdown_var.get()}|{column}"

    def _apply_breakdown_column_filter(self, column, values):
        selected = tuple(sorted(set(values), key=str.casefold))
        dimension = {
            "Opponent matchups": "opponent",
            "Leader": "leader",
            "Base": "base",
            "Aspect": "aspect",
        }.get(self.breakdown_var.get())
        if column == "label" and dimension:
            self._breakdown_column_filters.pop(self._breakdown_filter_key(column), None)
            self._apply_analysis_filter(dimension, selected)
            return
        all_options = {
            str(row[column])
            for row in self._last_summary_to_table_rows()
            if row.get(column) is not None
        }
        key = self._breakdown_filter_key(column)
        if set(selected) == all_options:
            self._breakdown_column_filters.pop(key, None)
        else:
            self._breakdown_column_filters[key] = selected
        self._render_breakdown()
        self._persist_gui_preferences()

    def _last_summary_to_table_rows(self):
        if self._last_summary is None:
            return []
        groups = getattr(self._last_summary, {
            "Opponent matchups": "opponent_frequency",
            "Leader": "by_leader",
            "Base": "by_base",
            "Aspect": "by_aspect",
        }.get(self.breakdown_var.get(), "opponent_frequency"))
        return [
            dict(zip(
                ("label", "rows", "wins", "losses", "decided", "rate", "interval", "frequency", "resolution"),
                (
                    group.label, group.row_count, group.wins, group.losses, group.outcomes,
                    _percentage(group.win_rate), _interval(group.wilson_95),
                    _percentage(group.frequency_share), group.resolution_status or "—",
                ),
            ))
            for group in groups
        ]

    def _apply_analysis_filter(self, field, values):
        selected = tuple(sorted(set(values), key=str.casefold))
        if not selected or set(selected) == set(self._filter_choices.get(field, ())):
            self._analysis_filter_selections.pop(field, None)
        else:
            self._analysis_filter_selections[field] = selected
        if field in self.filter_vars:
            self.filter_vars[field].set(
                f"{len(self._analysis_filter_selections[field])} selected"
                if field in self._analysis_filter_selections else ALL_FILTERS
            )
        self._update_summary()
        self._persist_gui_preferences()

    def clear_analysis_filters(self):
        if self._selected_snapshot_id is None:
            self.status_var.set("Select a snapshot before clearing its analysis filters.")
            return False
        snapshot_prefix = f"{self._active_filter_preference_key()}|"
        self._analysis_filter_selections.clear()
        for variable in self.filter_vars.values():
            variable.set(ALL_FILTERS)
        self._breakdown_column_filters = {
            key: values
            for key, values in self._breakdown_column_filters.items()
            if not key.startswith(snapshot_prefix)
        }
        self._update_summary()
        self.status_var.set(
            "Cleared analysis and breakdown filters for "
            f"{self._analysis_view_label()} ."
        )
        self._persist_gui_preferences()
        return True

    def _analysis_filter_view_key(self):
        return self._selected_snapshot_id, tuple(self._combined_snapshot_ids or ())

    def _open_analysis_filter(self, field, parent=None):
        choices = self._filter_choices.get(field, ())
        selected = self._analysis_filter_selections.get(field)
        if not selected and field in self.filter_vars and self.filter_vars[field].get() != ALL_FILTERS:
            selected = (self.filter_vars[field].get(),)

        view_key = self._analysis_filter_view_key()

        def apply_filter(values):
            if view_key != self._analysis_filter_view_key():
                self.status_var.set(
                    "Snapshot selection changed while the filter was open; reopen the filter."
                )
                return False
            self._apply_analysis_filter(field, values)
            return True

        return self._open_selection_dialog(
            f"Filter by {field.title()}",
            choices,
            selected or choices,
            apply_filter,
            show_aspect_badges=field == "aspect",
            parent=parent,
        )

    def _open_catalog_column_filter(self, key):
        options = sorted(
            {
                value
                for card in self._display_cards
                for value in self._catalog_field_values(card, key)
            },
            key=str.casefold,
        )
        self._catalog_filter_options[key] = tuple(options)
        return self._open_selection_dialog(
            f"Filter {self._catalog_columns.get(key, self._catalog_heading(key))}",
            options,
            self._catalog_value_filters.get(key, tuple(options)),
            lambda values: self._apply_catalog_value_filter(key, values),
            show_aspect_badges=key == "Catalog.Aspects",
        )

    def _apply_catalog_value_filter(self, key, values):
        selected = tuple(sorted(set(values), key=str.casefold))
        if set(selected) == set(self._catalog_filter_options.get(key, ())):
            self._catalog_value_filters.pop(key, None)
        else:
            self._catalog_value_filters[key] = selected
        self._render_cards()
        self._persist_gui_preferences()

    def clear_catalog_filters(self):
        self.catalog_query_var.set("")
        self._catalog_value_filters.clear()
        self._catalog_legal_formats.clear()
        for variable in self._catalog_legality_vars.values():
            variable.set(False)
        self._render_cards()
        self.status_var.set("Cleared card catalog search, value, and format-legality filters.")
        self._persist_gui_preferences()
        return True

    def _on_catalog_right_click(self, event):
        if event.widget.identify_region(event.x, event.y) != "heading":
            return None
        column_number = int(event.widget.identify_column(event.x).lstrip("#") or 0) - 1
        columns = event.widget.cget("columns")
        if 0 <= column_number < len(columns):
            self._open_catalog_column_filter(columns[column_number])
            return "break"
        return None

    def _open_selection_dialog(
        self, title, values, selected, on_apply, show_aspect_badges=False, allow_empty=False,
        parent=None,
    ):
        values = tuple(values)
        if not values:
            self.status_var.set("No values are available for this filter.")
            return None
        owner = parent if parent is not None else self.root
        window = tk.Toplevel(owner)
        self._selection_dialog_window = window
        window.title(title)
        window.transient(owner)
        window.geometry("420x480")
        window.configure(bg=COLORS["background"])
        ttk.Label(
            window,
            text="Search and check values to keep. Select all or deselect all matches, then apply.",
            wraplength=390,
        ).pack(anchor="w", padx=12, pady=10)
        search_row = ttk.Frame(window)
        search_row.pack(fill="x", padx=12, pady=(0, 8))
        ttk.Label(search_row, text="Search values").pack(side="left", padx=(0, 6))
        search_var = tk.StringVar()
        search_entry = ttk.Entry(search_row, textvariable=search_var)
        search_entry.pack(side="left", fill="x", expand=True)
        match_status_var = tk.StringVar()
        ttk.Label(window, textvariable=match_status_var).pack(anchor="w", padx=12, pady=(0, 4))
        content = ttk.Frame(window)
        content.pack(fill="both", expand=True, padx=12)
        canvas = tk.Canvas(content, background=COLORS["background"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(content, orient="vertical", command=canvas.yview)
        options = ttk.Frame(canvas, style="Panel.TFrame")
        canvas_window = canvas.create_window((0, 0), window=options, anchor="nw")
        options.bind("<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind(
            "<Configure>", lambda event: canvas.itemconfigure(canvas_window, width=event.width)
        )
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        selected_values = set(selected)
        variables = {}
        badge_labels = {}
        matching_values = []

        def update_selection(value, variable):
            if variable.get():
                selected_values.add(value)
            else:
                selected_values.discard(value)

        def render_values(*_args):
            nonlocal matching_values
            for child in options.winfo_children():
                child.destroy()
            variables.clear()
            query = search_var.get().strip().casefold()
            matching_values = [value for value in values if not query or query in value.casefold()]
            shown_values = matching_values[:MAX_FILTER_VALUES_SHOWN]
            if len(matching_values) > MAX_FILTER_VALUES_SHOWN:
                match_status_var.set(
                    f"Showing first {MAX_FILTER_VALUES_SHOWN} of {len(matching_values):,} matches; refine search to narrow the list."
                )
            else:
                match_status_var.set(f"{len(matching_values):,} matching value(s)")
            for value in shown_values:
                variable = tk.BooleanVar(value=value in selected_values)
                variables[value] = variable
                variable.trace_add(
                    "write",
                    lambda *_trace, selected_value=value, selected_variable=variable:
                    update_selection(selected_value, selected_variable),
                )
                label = value if len(value) <= 200 else value[:197] + "…"
                option_row = ttk.Frame(options, style="Panel.TFrame")
                option_row.pack(fill="x", anchor="w", pady=1)
                style = aspect_style(value) if show_aspect_badges else None
                if style:
                    badge = ttk.Label(
                        option_row,
                        image=self._aspect_badges[style["name"]],
                        style="Panel.TLabel",
                    )
                    badge.pack(side="left", padx=(2, 6))
                    badge_labels[value] = badge
                ttk.Checkbutton(
                    option_row, text=label, variable=variable,
                ).pack(side="left", anchor="w")

        search_var.trace_add("write", render_values)
        render_values()

        actions = ttk.Frame(window)
        actions.pack(fill="x", padx=12, pady=10)

        def select_all():
            selected_values.update(matching_values)
            render_values()

        def deselect_all():
            selected_values.difference_update(matching_values)
            render_values()

        def apply():
            chosen = tuple(value for value in values if value in selected_values)
            if not chosen and not allow_empty:
                self.status_var.set("Select at least one value before applying the filter.")
                return
            try:
                applied = on_apply(chosen)
            except Exception as error:
                self.status_var.set(f"Unable to apply filter: {error}")
                return
            window.destroy()
            if applied is False:
                return

        self._selection_dialog_variables = variables
        self._selection_dialog_badge_labels = badge_labels
        self._selection_dialog_search_var = search_var
        self._selection_dialog_select_all = ttk.Button(actions, text="Select all", command=select_all)
        self._selection_dialog_select_all.pack(side="left")
        self._selection_dialog_deselect_all = ttk.Button(
            actions, text="Deselect all", command=deselect_all
        )
        self._selection_dialog_deselect_all.pack(side="left", padx=(5, 0))
        ttk.Button(actions, text="Cancel", command=window.destroy).pack(side="right")
        self._selection_dialog_apply = ttk.Button(
            actions, text="Apply", style="Accent.TButton", command=apply
        )
        self._selection_dialog_apply.pack(side="right", padx=(0, 6))
        self._register_scroll_widget(canvas, canvas)
        self._register_scroll_widget(scrollbar, canvas)
        self._add_wheel_bindtag(window)
        search_entry.focus_set()
        return window

    def _render_breakdown(self):
        result = self._last_summary
        if result is None:
            return
        table_name = {
            "Opponent matchups": "opponent_frequency",
            "Leader": "by_leader",
            "Base": "by_base",
            "Aspect": "by_aspect",
        }.get(self.breakdown_var.get(), "opponent_frequency")
        groups = getattr(result, table_name)
        for item in self.breakdown_tree.get_children(""):
            self.breakdown_tree.delete(item)
        for group in groups:
            values = (
                group.label, group.row_count, group.wins, group.losses, group.outcomes,
                _percentage(group.win_rate), _interval(group.wilson_95),
                _percentage(group.frequency_share), group.resolution_status or "—",
            )
            row = dict(zip(
                ("label", "rows", "wins", "losses", "decided", "rate", "interval", "frequency", "resolution"),
                values,
            ))
            if any(
                row.get(column) is not None and str(row[column]) not in selected
                for column, selected in (
                    (column, self._breakdown_column_filters[self._breakdown_filter_key(column)])
                    for column in self.breakdown_tree.cget("columns")
                    if self._breakdown_filter_key(column) in self._breakdown_column_filters
                )
            ):
                continue
            tags = []
            if self.breakdown_var.get() == "Aspect":
                tag = aspect_tag(group.label)
                if tag:
                    tags.append(tag)
            if group.low_sample:
                tags.append("low-sample")
            self.breakdown_tree.insert(
                "", "end", values=values,
                tags=tuple(tags),
            )

    def _export_analysis_to(self, output_path, table=None):
        if self._last_summary is None:
            raise ValueError("Select and analyze a snapshot before exporting.")
        table = table or {
            "Opponent matchups": "opponent-frequency",
            "Leader": "by-leader",
            "Base": "by-base",
            "Aspect": "by-aspect",
        }.get(self.breakdown_var.get(), "opponent-frequency")
        return export_analysis_csv(self._last_summary, output_path, table=table)

    def choose_analysis_export(self):
        if self._last_summary is None:
            self.status_var.set("Select a snapshot before exporting a CSV.")
            return
        default_name = f"snapshot-{self._last_summary.snapshot_id}-opponents.csv"
        selected = filedialog.asksaveasfilename(
            title="Export personal analysis CSV", defaultextension=".csv",
            initialfile=default_name, filetypes=(("CSV files", "*.csv"),),
        )
        if not selected:
            return
        try:
            path = self._export_analysis_to(selected)
            self.status_var.set(f"Exported personal opponent analysis to {path}")
        except Exception as error:
            self.status_var.set(f"Unable to export personal analysis: {error}")

    def open_chart_window(self):
        if self._chart_window is not None:
            try:
                if self._chart_window.winfo_exists():
                    self._chart_window.deiconify()
                    self._chart_window.lift()
                    self._request_chart_preview()
                    return self._chart_window
            except tk.TclError:
                pass

        window = tk.Toplevel(self.root)
        self._chart_window = window
        window.title("SWU Deck Lab | Live Snapshot Plots")
        window.geometry("1120x820")
        window.minsize(760, 560)
        window.configure(bg=COLORS["background"])
        window.protocol("WM_DELETE_WINDOW", self.close_chart_window)
        window.columnconfigure(0, weight=1)

        ttk.Label(
            window,
            text="Filtered snapshot charts",
            style="Header.TLabel",
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(12, 4))
        ttk.Label(
            window,
            text="This separate window stays open beside your analysis. Select several chart types to compare them together; previews fit the window and refresh with snapshot filters.",
            style="Subheader.TLabel",
            wraplength=1060,
        ).grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 10))

        controls = ttk.Frame(window, style="Panel.TFrame")
        controls.grid(row=2, column=0, sticky="new", padx=12, pady=(0, 8))
        controls.columnconfigure(1, weight=1)
        ttk.Label(controls, text="Chart", style="Panel.TLabel").grid(
            row=0, column=0, sticky="w", padx=(8, 6), pady=7
        )
        self._chart_name_var = tk.StringVar()
        self._chart_combo = ttk.Combobox(
            controls, textvariable=self._chart_name_var, state="readonly", width=38
        )
        self._chart_combo.grid(row=0, column=1, sticky="ew", pady=7)
        self._chart_combo.bind("<<ComboboxSelected>>", self._show_chart_preview)
        ttk.Button(
            controls, text="Export selected PNG…", command=self.export_selected_chart
        ).grid(row=0, column=2, padx=(8, 4), pady=5)
        ttk.Button(
            controls, text="Export all PNGs…", command=self.export_all_charts
        ).grid(row=0, column=3, padx=(4, 8), pady=5)
        filter_row = ttk.Frame(controls, style="Panel.TFrame")
        filter_row.grid(row=1, column=0, columnspan=4, sticky="ew", padx=8, pady=(0, 5))
        ttk.Label(filter_row, text="Filters:", style="Panel.TLabel").pack(
            side="left", padx=(0, 5)
        )
        self._chart_filter_buttons = {}
        self._chart_filter_vars = {}
        for field in ("leader", "base", "aspect", "opponent"):
            variable = tk.StringVar()
            self._chart_filter_vars[field] = variable
            button = ttk.Button(
                filter_row,
                textvariable=variable,
                command=lambda selected=field: self._open_analysis_filter(
                    selected, parent=window
                ),
            )
            button.pack(side="left", padx=(0, 5))
            self._chart_filter_buttons[field] = button
        self._chart_clear_filters_button = ttk.Button(
            filter_row, text="Clear filters", command=self.clear_analysis_filters
        )
        self._chart_clear_filters_button.pack(side="right")
        self._refresh_chart_filter_labels()
        display_row = ttk.Frame(controls, style="Panel.TFrame")
        display_row.grid(row=2, column=0, columnspan=4, sticky="ew", padx=8, pady=(0, 7))
        ttk.Label(display_row, text="Display:", style="Panel.TLabel").pack(side="left", padx=(0, 5))
        self._chart_options_frame = ttk.Frame(display_row, style="Panel.TFrame")
        self._chart_options_frame.pack(side="left", fill="x", expand=True)
        ttk.Button(
            display_row, text="All", command=self._select_all_chart_types
        ).pack(side="left", padx=(6, 3))
        ttk.Button(
            display_row, text="None", command=self._clear_chart_type_selection
        ).pack(side="left", padx=(3, 10))
        ttk.Label(display_row, text="Columns", style="Panel.TLabel").pack(side="left", padx=(0, 5))
        self._chart_columns_var = tk.StringVar(value="2")
        self._chart_columns_combo = ttk.Combobox(
            display_row, textvariable=self._chart_columns_var, values=("1", "2"),
            state="readonly", width=3,
        )
        self._chart_columns_combo.pack(side="left")
        self._chart_columns_combo.bind("<<ComboboxSelected>>", self._show_chart_preview)

        content = ttk.Frame(window, style="Panel.TFrame")
        content.grid(row=3, column=0, sticky="nsew", padx=12, pady=(0, 8))
        window.rowconfigure(3, weight=1)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)
        self._chart_canvas = tk.Canvas(
            content, background=COLORS["background"], highlightthickness=0
        )
        vertical = ttk.Scrollbar(content, orient="vertical", command=self._chart_canvas.yview)
        horizontal = ttk.Scrollbar(content, orient="horizontal", command=self._chart_canvas.xview)
        self._chart_canvas.configure(
            yscrollcommand=vertical.set, xscrollcommand=horizontal.set
        )
        self._chart_gallery_frame = ttk.Frame(self._chart_canvas, style="Panel.TFrame", padding=8)
        self._chart_gallery_window_id = self._chart_canvas.create_window(
            (0, 0), window=self._chart_gallery_frame, anchor="nw"
        )
        self._chart_gallery_frame.bind(
            "<Configure>", self._on_chart_gallery_configure
        )
        self._chart_canvas.bind("<Configure>", self._on_chart_canvas_configure)
        self._chart_canvas.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        self._register_scroll_widget(self._chart_canvas, self._chart_canvas)
        self._register_scroll_widget(vertical, self._chart_canvas)
        self._register_scroll_widget(horizontal, self._chart_canvas)
        self._register_scroll_widget(window, self._chart_canvas)

        self._chart_status_var = tk.StringVar(value="Preparing chart preview…")
        ttk.Label(
            window, textvariable=self._chart_status_var, style="Panel.TLabel", wraplength=1080
        ).grid(row=4, column=0, sticky="ew", padx=14, pady=(0, 10))
        self._add_wheel_bindtag(window)
        self._request_chart_preview()
        return window

    def close_chart_window(self):
        window = self._chart_window
        self._chart_window = None
        self._chart_render_version += 1
        self._chart_pending_request = None
        self._chart_images = {}
        self._chart_photo = None
        self._chart_photo_refs = {}
        self._chart_display_vars = {}
        self._chart_visible_names = None
        self._chart_canvas = None
        self._chart_gallery_frame = None
        self._chart_gallery_window_id = None
        self._chart_options_frame = None
        self._chart_combo = None
        self._chart_columns_combo = None
        self._chart_columns_var = None
        self._chart_filter_buttons = {}
        self._chart_filter_vars = {}
        self._chart_clear_filters_button = None
        self._chart_name_var = None
        self._chart_status_var = None
        if window is not None:
            try:
                if window.winfo_exists():
                    window.destroy()
            except tk.TclError:
                pass

    def _request_chart_preview(self):
        if self._chart_window is None:
            return False
        try:
            if not self._chart_window.winfo_exists():
                return False
        except tk.TclError:
            return False
        self._chart_render_version += 1
        if self._selected_snapshot_id is None:
            self._chart_pending_request = None
            self._clear_chart_preview("Select a saved snapshot to view its charts.")
            return False
        request = (
            self._chart_render_version,
            self._combined_snapshot_ids,
            self._selected_snapshot_id,
            dict(self._active_filters()),
        )
        self._chart_pending_request = request
        self._start_chart_preview()
        return True

    def _start_chart_preview(self):
        if self._chart_rendering or self._chart_pending_request is None:
            return
        request = self._chart_pending_request
        self._chart_pending_request = None
        self._chart_rendering = True
        _version, combined_snapshot_ids, snapshot_id, filters = request

        def action():
            try:
                plotter = plot_snapshots if combined_snapshot_ids else plot_snapshot
                selection = combined_snapshot_ids or snapshot_id
                options = {"confirm_disjoint": True} if combined_snapshot_ids else {}
                result = plotter(
                    selection,
                    output_dir=None,
                    filters=filters,
                    database_path=self.analysis_database_path,
                    card_database_path=(
                        self.card_database_path if self.card_database_path.is_file() else None
                    ),
                    **options,
                )
            except Exception as error:
                return {"error": str(error), "result": None}
            return {"error": None, "result": result}

        started = self._start_background(
            "Rendering the current snapshot and filters for live chart preview…",
            action,
            lambda outcome: self._on_chart_preview_rendered(request, outcome),
            operation="chart-preview",
        )
        if not started:
            self._chart_rendering = False
            self._clear_chart_preview("Chart rendering is busy; wait for the current plot operation.")

    def _on_chart_preview_rendered(self, request, outcome):
        self._chart_rendering = False
        if self._chart_window is None:
            return
        if request[0] != self._chart_render_version:
            self._start_chart_preview()
            return
        if outcome["error"]:
            self._clear_chart_preview(f"Unable to render charts: {outcome['error']}")
        else:
            result = outcome["result"]
            self._chart_images = dict(result.get("images", {}))
            chart_names = tuple(result.get("charts", ()))
            current = self._chart_name_var.get() if self._chart_name_var else ""
            self._chart_combo.configure(values=chart_names)
            self._update_chart_display_choices(chart_names)
            visible = self._selected_chart_names()
            if current not in chart_names or (visible and current not in visible):
                current = next(iter(visible), chart_names[0] if chart_names else "")
            self._chart_name_var.set(current)
            if result.get("warnings"):
                status = " ".join(result["warnings"])
            else:
                status = (
                    f"Showing {len(chart_names)} chart(s) from {result['rows_plotted']} "
                    "matching opponent group(s)."
                )
            self._chart_status_var.set(status)
            self._show_chart_preview()
        self._start_chart_preview()

    def _clear_chart_preview(self, message):
        self._chart_images = {}
        self._chart_photo = None
        self._chart_photo_refs = {}
        self._chart_display_vars = {}
        self._chart_visible_names = None
        if self._chart_combo is not None:
            self._chart_combo.configure(values=())
        if self._chart_name_var is not None:
            self._chart_name_var.set("")
        if self._chart_options_frame is not None:
            for child in self._chart_options_frame.winfo_children():
                child.destroy()
        if self._chart_gallery_frame is not None:
            for child in self._chart_gallery_frame.winfo_children():
                child.destroy()
        if self._chart_canvas is not None:
            self._chart_canvas.configure(scrollregion=(0, 0, 0, 0))
        if self._chart_status_var is not None:
            self._chart_status_var.set(message)

    def _show_chart_preview(self, _event=None):
        if self._chart_canvas is None or self._chart_name_var is None:
            return
        self._render_chart_gallery()

    def _update_chart_display_choices(self, chart_names):
        selected = set(chart_names) if self._chart_visible_names is None else (
            self._chart_visible_names.intersection(chart_names)
        )
        for child in self._chart_options_frame.winfo_children():
            child.destroy()
        self._chart_display_vars = {}
        for index, name in enumerate(chart_names):
            variable = tk.BooleanVar(value=name in selected)
            self._chart_display_vars[name] = variable
            label = name.removesuffix(".png").replace("_", " ").title()
            ttk.Checkbutton(
                self._chart_options_frame,
                text=label,
                variable=variable,
                command=self._on_chart_display_selection_changed,
            ).grid(row=index // 3, column=index % 3, sticky="w", padx=(0, 8))
        self._chart_visible_names = {
            name for name, variable in self._chart_display_vars.items() if variable.get()
        }

    def _selected_chart_names(self):
        return tuple(
            name for name, variable in self._chart_display_vars.items() if variable.get()
        )

    def _on_chart_display_selection_changed(self):
        self._chart_visible_names = set(self._selected_chart_names())
        focus = self._chart_name_var.get() if self._chart_name_var else ""
        if self._chart_visible_names and focus not in self._chart_visible_names:
            focus = next(iter(self._chart_visible_names))
            self._chart_name_var.set(focus)
        self._render_chart_gallery()

    def _select_all_chart_types(self):
        for variable in self._chart_display_vars.values():
            variable.set(True)
        self._on_chart_display_selection_changed()

    def _clear_chart_type_selection(self):
        for variable in self._chart_display_vars.values():
            variable.set(False)
        self._on_chart_display_selection_changed()

    def _on_chart_gallery_configure(self, _event=None):
        if self._chart_canvas is not None:
            self._chart_canvas.configure(scrollregion=self._chart_canvas.bbox("all"))

    def _on_chart_canvas_configure(self, event):
        if self._chart_canvas is None:
            return
        if self._chart_gallery_window_id is not None:
            self._chart_canvas.itemconfigure(self._chart_gallery_window_id, width=event.width)
        if not self._chart_gallery_resize_pending:
            self._chart_gallery_resize_pending = True

            def resize_gallery():
                self._chart_gallery_resize_pending = False
                if self._chart_canvas is not None:
                    self._render_chart_gallery()

            self.root.after_idle(resize_gallery)

    def _scaled_chart_photo(self, image_data, max_width, max_height):
        try:
            from PIL import Image, ImageTk

            with Image.open(io.BytesIO(image_data)) as source:
                preview = source.convert("RGBA")
            preview.thumbnail(
                (max_width, max_height),
                getattr(Image, "Resampling", Image).LANCZOS,
            )
            return ImageTk.PhotoImage(preview, master=self._chart_window)
        except ImportError:
            photo = tk.PhotoImage(
                master=self._chart_window,
                data=base64.b64encode(image_data).decode("ascii"),
            )
            scale = max(
                1,
                (photo.width() + max_width - 1) // max_width,
                (photo.height() + max_height - 1) // max_height,
            )
            return photo.subsample(scale, scale)

    def _render_chart_gallery(self):
        if self._chart_canvas is None or self._chart_gallery_frame is None:
            return
        for child in self._chart_gallery_frame.winfo_children():
            child.destroy()
        self._chart_photo_refs = {}
        visible = self._selected_chart_names()
        if not visible:
            self._chart_photo = None
            self._chart_canvas.configure(scrollregion=(0, 0, 0, 0))
            if self._chart_status_var is not None and self._chart_images:
                self._chart_status_var.set("No chart types selected; choose one or more above.")
            return

        columns = max(1, int(self._chart_columns_var.get()))
        canvas_width = max(
            self._chart_canvas.winfo_width(),
            self._chart_window.winfo_width() - 48,
        )
        cell_width = max(320, (canvas_width - 28) // columns)
        cell_height = max(240, min(650, int(cell_width * 0.68)))
        for index, name in enumerate(visible):
            card = ttk.Frame(self._chart_gallery_frame, style="Panel.TFrame", padding=7)
            card.grid(
                row=index // columns, column=index % columns, sticky="nsew", padx=5, pady=5
            )
            title = ttk.Label(card, text=_chart_description(name), style="Section.TLabel")
            title.pack(anchor="w", pady=(0, 4))
            image_data = self._chart_images.get(name)
            if not image_data:
                ttk.Label(card, text="Preview image is unavailable.").pack(anchor="w")
                continue
            try:
                photo = self._scaled_chart_photo(image_data, cell_width - 20, cell_height)
            except (tk.TclError, OSError, ValueError) as error:
                ttk.Label(card, text=f"Unable to display this chart: {error}").pack(anchor="w")
                continue
            self._chart_photo_refs[name] = photo
            image_label = ttk.Label(card, image=photo, background=COLORS["background"])
            image_label.pack(anchor="center")
            title.bind("<Button-1>", lambda _event, selected=name: self._focus_chart(selected))
            image_label.bind("<Button-1>", lambda _event, selected=name: self._focus_chart(selected))
            self._chart_gallery_frame.columnconfigure(index % columns, weight=1)

        focus = self._chart_name_var.get() if self._chart_name_var else ""
        self._chart_photo = self._chart_photo_refs.get(focus)
        self._chart_canvas.configure(scrollregion=self._chart_canvas.bbox("all"))
        self._chart_canvas.xview_moveto(0)
        self._chart_canvas.yview_moveto(0)

    def _focus_chart(self, chart_name):
        if self._chart_name_var is not None:
            self._chart_name_var.set(chart_name)
            self._chart_photo = self._chart_photo_refs.get(chart_name)

    def export_selected_chart(self):
        chart_name = self._chart_name_var.get() if self._chart_name_var else ""
        image_data = self._chart_images.get(chart_name)
        if not image_data:
            self.status_var.set("No chart is available to export; wait for a preview or change the filters.")
            return False
        selected = filedialog.asksaveasfilename(
            title="Export selected snapshot chart",
            defaultextension=".png",
            initialfile=chart_name,
            filetypes=(("PNG image", "*.png"),),
        )
        if not selected:
            return False
        try:
            Path(selected).write_bytes(image_data)
        except OSError as error:
            self.status_var.set(f"Unable to export chart: {error}")
            return False
        self.status_var.set(f"Exported {chart_name} to {selected}")
        return True

    def export_all_charts(self):
        if not self._chart_images:
            self.status_var.set("No charts are available to export; wait for a preview or change the filters.")
            return False
        selected = filedialog.askdirectory(
            title="Choose a folder for the current snapshot charts",
            initialdir=str(self.analysis_database_path.parent),
            mustexist=True,
        )
        if not selected:
            return False
        output = Path(selected)
        try:
            output.mkdir(parents=True, exist_ok=True)
            chart_paths = [output / name for name in self._chart_images]
            if any(path.exists() for path in chart_paths):
                self.status_var.set(
                    "Export would overwrite existing chart files; choose an empty folder."
                )
                return False
            for path in chart_paths:
                path.write_bytes(self._chart_images[path.name])
        except OSError as error:
            self.status_var.set(f"Unable to export all charts: {error}")
            return False
        self.status_var.set(f"Exported {len(chart_paths)} chart(s) to {output}")
        return True

    def plot_selected_snapshot(self):
        if self._selected_snapshot_id is None:
            self.status_var.set("Select a saved snapshot before creating charts.")
            return False
        combined = bool(self._combined_snapshot_ids)
        output_dir = filedialog.askdirectory(
            title=(
                "Choose a folder for the combined snapshot charts"
                if combined else "Choose a folder for the selected snapshot charts"
            ),
            initialdir=str(self.analysis_database_path.parent),
            mustexist=False,
        )
        if not output_dir:
            return False
        selection = self._combined_snapshot_ids or self._selected_snapshot_id
        filters = self._active_filters()

        def action():
            plotter = plot_snapshots if combined else plot_snapshot
            options = {"confirm_disjoint": True} if combined else {}
            return plotter(
                selection,
                output_dir,
                filters=filters,
                database_path=self.analysis_database_path,
                card_database_path=(
                    self.card_database_path if self.card_database_path.is_file() else None
                ),
                **options,
            )

        return self._start_background(
            "Generating filtered performance charts from the selected snapshot view…",
            action,
            self._on_snapshot_plotted,
            operation="plot",
        )

    def _on_snapshot_plotted(self, result):
        message = (
            f"Generated {len(result['charts'])} of 5 charts from {result['rows_plotted']} matching row(s) "
            f"in {result['directory']}."
        )
        if result["warnings"]:
            message += " Warning: " + " ".join(result["warnings"])
        self.status_var.set(message)

    def import_hri(self):
        path = self.hri_matchup_path_var.get().strip()
        if not path:
            self.status_var.set("Select archetype_matchup_pair_stats.csv first.")
            return False
        cards_path = self.hri_cards_path_var.get().strip() or None
        metas_path = self.hri_metas_path_var.get().strip() or None
        manifest_path = self.hri_manifest_path_var.get().strip() or None
        population = self.hri_population_var.get().strip() or None

        def action():
            return import_hri_csv(
                path,
                cards_path=cards_path,
                metas_path=metas_path,
                manifest_path=manifest_path,
                database_path=self.analysis_database_path,
                population=population,
            )

        return self._start_background(
            "Validating and importing the selected HRI files offline…",
            action,
            self._on_hri_imported,
        )

    def refresh_hri_library(self):
        def action():
            return download_latest_hri_benchmark(database_path=self.analysis_database_path)

        return self._start_background(
            "Contacting hri.gg for its latest weekly files and importing a separate benchmark…",
            action,
            self._on_hri_library_refreshed,
            operation="analysis",
        )

    def _on_hri_library_refreshed(self, result):
        self._on_hri_imported(result)
        snapshot = self._snapshots_by_id.get(self._selected_snapshot_id)
        if snapshot is None:
            guidance = "Select a snapshot and HRI period to compare."
        else:
            guidance = "Select an HRI period in Deck Snapshot; the comparison will use matching game or match counts."
        self.status_var.set(
            f"{self.status_var.get()}  •  HRI library refreshed; no comparison was run. "
            f"{guidance}"
        )

    def poll_hri_for_selected_snapshot(self):
        if self._combined_snapshot_ids:
            self.status_var.set("Switch to one snapshot before requesting an HRI comparison.")
            return False
        snapshot_id = self._selected_snapshot_id
        snapshot = self._snapshots_by_id.get(snapshot_id)
        if snapshot is None:
            self.status_var.set("Select a personal snapshot before requesting an HRI comparison.")
            return False
        confirmed = messagebox.askyesno(
            "Download latest HRI benchmark?",
            "This will contact hri.gg now to retrieve its published weekly manifest and versioned CSV files. "
            "The files will be saved locally and imported as a separate tournament benchmark; "
            "they will not be merged with your personal results. Continue?",
            parent=self.root,
        )
        if not confirmed:
            self.status_var.set("HRI download canceled; no network request was made.")
            return False
        self._hri_request_snapshot_id = snapshot["snapshot_id"]

        def action():
            return download_latest_hri_benchmark(database_path=self.analysis_database_path)

        self.summary_pages.select(self.snapshot_benchmark_page)
        return self._start_background(
            "Retrieving the latest published HRI data and validating the versioned files…",
            action,
            self._on_hri_downloaded,
            operation="analysis",
        )

    def _on_hri_downloaded(self, result):
        self._on_hri_imported(result)
        snapshot_id = getattr(self, "_hri_request_snapshot_id", None)
        if snapshot_id != self._selected_snapshot_id:
            self.status_var.set(
                f"Imported HRI generation {result.generation}; the selected snapshot changed during download, "
                "so no comparison was run. Select the intended snapshot and compare the saved benchmark."
            )
            return
        item_id = str(result.benchmark_id)
        if item_id in self.benchmark_tree.get_children(""):
            self.benchmark_tree.selection_set(item_id)
            self.benchmark_tree.focus(item_id)
            self._on_benchmark_selected()
        meta_options = self.compare_meta_combo.cget("values")
        selected_meta = meta_options[-1] if meta_options else ""
        self.compare_meta_var.set(selected_meta)
        self.summary_pages.select(self.snapshot_benchmark_page)
        if selected_meta:
            identity = self._deck_identity_by_snapshot.get(str(self._selected_snapshot_id), {})
            if identity.get("source") == "deck-list" and all(self._comparison_identity_ids):
                self.compare_hri()
            elif identity.get("source") == "hri-selection":
                self.compare_hri()
            else:
                self.hri_summary_var.set(
                    "Latest HRI data is ready. Choose the exact leader and base for this snapshot, then compare."
                )
                self.status_var.set(
                    f"HRI data generation {result.generation} is ready; select the deck's HRI leader and base to compare."
                )
        else:
            self.status_var.set(
                f"Imported HRI generation {result.generation}; it contains no selectable meta periods."
            )

    def _on_hri_imported(self, result):
        self._set_status_from_import(result, "Imported HRI benchmark")
        self.hri_details_var.set("\n".join(result.warnings))
        self.refresh_benchmarks()
        item_id = str(result.benchmark_id)
        if item_id in self.benchmark_tree.get_children(""):
            self.benchmark_tree.selection_set(item_id)
            self.benchmark_tree.focus(item_id)
            self._on_benchmark_selected()

    def refresh_benchmarks(self):
        try:
            benchmarks = list_hri_benchmarks(database_path=self.analysis_database_path)
        except Exception as error:
            self.status_var.set(f"Unable to read HRI benchmarks: {error}")
            return
        self._selected_benchmark_id = None
        self._benchmarks_by_id = {row["benchmark_id"]: row for row in benchmarks}
        for item in self.benchmark_tree.get_children(""):
            self.benchmark_tree.delete(item)
        for benchmark in benchmarks:
            period = " – ".join(part for part in (benchmark["period_start"], benchmark["period_end"]) if part) or "Unknown"
            values = (
                benchmark["benchmark_id"], benchmark["generation"] or "Unknown",
                period, benchmark["format"] or "Unknown", benchmark["row_count"],
                benchmark["source_filename"], benchmark["license"], benchmark["attribution"],
            )
            self.benchmark_tree.insert("", "end", iid=str(benchmark["benchmark_id"]), values=values)
        if not benchmarks:
            self.hri_summary_var.set(
                "No saved HRI benchmark is available. Personal analysis works without one; optional local-file setup is below."
            )

    def _clear_hri_comparison(self, message=None):
        self._last_comparison = None
        if hasattr(self, "hri_summary_var"):
            self.hri_summary_var.set(
                message or "Select an HRI period to compare the currently selected snapshot."
            )
        if hasattr(self, "hri_details_var"):
            self.hri_details_var.set("")
        for tree_name in ("hri_overall_tree", "comparison_tree"):
            tree = getattr(self, tree_name, None)
            if tree is not None:
                tree.delete(*tree.get_children(""))

    @staticmethod
    def _matching_hri_option(options, identity):
        key = identity_key(identity)
        if not key:
            return None
        matches = [
            (label, card_id)
            for label, card_id in options.items()
            if identity_key(label.rsplit(" [HRI ", 1)[0]) == key
        ]
        return matches[0] if len(matches) == 1 else None

    def _update_comparison_identity_controls(self):
        if not hasattr(self, "compare_identity_var"):
            return
        if self._combined_snapshot_ids:
            self.compare_identity_var.set("Deck identity is unavailable for a combined snapshot view.")
            self.compare_leader_combo.grid_remove()
            self.compare_base_combo.grid_remove()
            self._comparison_identity_ids = (None, None)
            return
        if self._selected_snapshot_id is None:
            self.compare_identity_var.set("Select a snapshot to load its deck identity.")
            self.compare_leader_combo.grid_remove()
            self.compare_base_combo.grid_remove()
            self._comparison_identity_ids = (None, None)
            return

        identity = self._deck_identity_by_snapshot.get(str(self._selected_snapshot_id), {})
        leader_choice = None
        base_choice = None
        source = identity.get("source")
        deck_identity = identity.get("deck_list_identity")
        if source == "deck-list" and not deck_identity:
            deck_identity = identity
        if deck_identity:
            leader_choice = self._matching_hri_option(
                self._hri_leader_options, deck_identity.get("leader")
            )
            base_choice = self._matching_hri_option(
                self._hri_base_options, deck_identity.get("base")
            )
            if leader_choice and base_choice:
                retrieved = _display_import_date(deck_identity.get("retrieved_at"))
                self.personal_leader_var.set(leader_choice[0])
                self.personal_base_var.set(base_choice[0])
                self.compare_identity_var.set(
                    f"Current deck list loaded {retrieved}; leader and base matched to this HRI period. "
                    "This identity is not a historical snapshot of the deck."
                )
                self._comparison_identity_ids = (leader_choice[1], base_choice[1])
                self.compare_leader_combo.grid_remove()
                self.compare_base_combo.grid_remove()
                return
            if source == "hri-selection":
                leader_choice = next(
                    (choice for choice in self._hri_leader_options.items() if choice[1] == identity.get("leader_id")),
                    None,
                )
                base_choice = next(
                    (choice for choice in self._hri_base_options.items() if choice[1] == identity.get("base_id")),
                    None,
                )
            self.personal_leader_var.set(leader_choice[0] if leader_choice else "")
            self.personal_base_var.set(base_choice[0] if base_choice else "")
            self.compare_identity_var.set(
                "The loaded deck identity is not an exact match in this HRI period; choose the corresponding HRI leader and base."
            )
        elif source == "hri-selection":
            leader_choice = next(
                (choice for choice in self._hri_leader_options.items() if choice[1] == identity.get("leader_id")),
                None,
            )
            base_choice = next(
                (choice for choice in self._hri_base_options.items() if choice[1] == identity.get("base_id")),
                None,
            )
            self.personal_leader_var.set(leader_choice[0] if leader_choice else "")
            self.personal_base_var.set(base_choice[0] if base_choice else "")
            self.compare_identity_var.set(
                "Using the saved HRI leader/base selection for this snapshot; update either choice if needed."
                if leader_choice and base_choice
                else "Saved HRI identity is not present in this benchmark; choose the exact leader and base below."
            )
        else:
            self.personal_leader_var.set("")
            self.personal_base_var.set("")
            self.compare_identity_var.set(
                "No current deck list is associated with this snapshot. Choose its exact HRI leader and base below."
            )

        self._comparison_identity_ids = (
            leader_choice[1] if leader_choice else None,
            base_choice[1] if base_choice else None,
        )
        self.compare_leader_combo.grid()
        self.compare_base_combo.grid()

    def _on_benchmark_selected(self, _event=None):
        selected = self.benchmark_tree.selection()
        if not selected:
            return
        benchmark_id = int(selected[0])
        same_benchmark = getattr(self, "_selected_benchmark_id", None) == benchmark_id
        previous_meta = self.compare_meta_var.get()
        try:
            metas = list_hri_metas(benchmark_id, database_path=self.analysis_database_path)
            leaders = list_hri_card_options(benchmark_id, "leader", self.analysis_database_path)
            bases = list_hri_card_options(benchmark_id, "base", self.analysis_database_path)
        except Exception as error:
            self.status_var.set(f"Unable to read HRI periods or identities: {error}")
            return
        self._metas_by_display = {}
        displays = []
        for meta in metas:
            period = " – ".join(part for part in (meta["started_at"], meta["ended_at"]) if part) or "Unknown period"
            title = meta["display_name"] or meta["name"] or meta["slug"] or meta["meta_id"]
            display = f"{meta['meta_id']} — {title} [{meta['format']}] · {period}"
            self._metas_by_display[display] = meta
            displays.append(display)
        self.compare_meta_combo.configure(values=tuple(displays))
        self.compare_meta_var.set(previous_meta if same_benchmark and previous_meta in displays else "")
        self._selected_benchmark_id = benchmark_id
        self._hri_leader_options = dict(leaders)
        self._hri_base_options = dict(bases)
        self.compare_leader_combo.configure(values=tuple(self._hri_leader_options))
        self.compare_base_combo.configure(values=tuple(self._hri_base_options))
        self._update_comparison_identity_controls()
        if not same_benchmark or not self.compare_meta_var.get():
            self._clear_hri_comparison()

    def _on_meta_period_selected(self):
        self._clear_hri_comparison()
        if self.compare_meta_var.get():
            meta = self._metas_by_display.get(self.compare_meta_var.get())
            if meta:
                self.hri_summary_var.set(
                    f"Selected HRI {meta['format']} period {meta['started_at'] or 'unknown'} to "
                    f"{meta['ended_at'] or 'unknown'}; compare the selected snapshot when ready."
                )

    def _on_hri_identity_selected(self):
        self._comparison_identity_ids = (
            self._hri_leader_options.get(self.personal_leader_var.get()),
            self._hri_base_options.get(self.personal_base_var.get()),
        )
        self._clear_hri_comparison("Deck identity changed; compare again to update the results.")

    def compare_hri(self):
        if self._combined_snapshot_ids:
            self.status_var.set("Switch to one snapshot before comparing with HRI.")
            return False
        snapshot_id = self._selected_snapshot_id
        if snapshot_id is None:
            self.status_var.set("Select a personal snapshot before comparing.")
            return None
        if snapshot_id not in self._snapshots_by_id:
            self.status_var.set("The selected personal snapshot is unavailable; refresh the snapshot list.")
            return None
        benchmark_selection = self.benchmark_tree.selection()
        if not benchmark_selection:
            self.status_var.set("Select an imported HRI benchmark before comparing.")
            return None
        meta = self._metas_by_display.get(self.compare_meta_var.get())
        if meta is None:
            self.status_var.set("Select an HRI meta and period before comparing.")
            return None

        saved_identity = self._deck_identity_by_snapshot.get(str(snapshot_id), {})
        identity_source = saved_identity.get("source")
        if self._comparison_identity_ids[0] and self._comparison_identity_ids[1]:
            leader_id, base_id = self._comparison_identity_ids
            leader_name = self.personal_leader_var.get().strip()
            base_name = self.personal_base_var.get().strip()
        else:
            leader_name = self.personal_leader_var.get().strip()
            base_name = self.personal_base_var.get().strip()
            leader_id = self._hri_leader_options.get(leader_name)
            base_id = self._hri_base_options.get(base_name)
            if not leader_id or not base_id:
                self.status_var.set("Choose the deck's exact HRI leader and base identities before comparing.")
                return None
            previous_deck_identity = saved_identity.get("deck_list_identity")
            if identity_source == "deck-list":
                previous_deck_identity = {
                    key: value for key, value in saved_identity.items()
                    if key not in {"source", "leader_id", "base_id"}
                }
            saved_identity = {
                "leader": leader_name,
                "base": base_name,
                "leader_id": leader_id,
                "base_id": base_id,
                "source": "hri-selection",
            }
            if previous_deck_identity:
                saved_identity["deck_list_identity"] = previous_deck_identity
            self._deck_identity_by_snapshot[str(snapshot_id)] = saved_identity
            self._persist_gui_preferences()

        meta_id = meta["meta_id"]
        try:
            result = compare_snapshot_to_hri(
                snapshot_id,
                int(benchmark_selection[0]),
                meta_id,
                personal_leader=leader_name,
                personal_base=base_name,
                database_path=self.analysis_database_path,
                personal_leader_id=leader_id,
                personal_base_id=base_id,
            )
        except Exception as error:
            self._clear_hri_comparison("Comparison failed; update the HRI selection and try again.")
            self.status_var.set(f"Unable to compare selected datasets: {error}")
            return None
        self._last_comparison = result
        state = "COMPARISON AVAILABLE" if result.available else "COMPARISON UNAVAILABLE"
        self.hri_summary_var.set(
            f"{state}  •  {result.outcome_unit.title()} outcomes  •  HRI {result.format or 'unknown format'}  •  "
            f"period {result.period_start or 'unknown'} to {result.period_end or 'unknown'}  •  "
            f"data generation {result.generation or 'unknown'}"
        )
        self.hri_details_var.set(
            f"HRI population: {result.population}\n"
            f"Personal population: {result.personal_population}\n"
            f"Source: {result.source_url}\n"
            f"License: {result.license}  •  Required Attribution: {result.attribution}\n"
            f"Outcome definitions: {result.outcome_definition}\n"
            + "\n".join(result.unavailable_reasons + result.warnings)
        )
        self._render_hri_comparison(result)
        if result.available:
            self.status_var.set(
                f"Compared snapshot {result.snapshot_id} with HRI benchmark {result.benchmark_id}; "
                f"{len(result.comparisons)} exact opponent matchup(s)."
            )
        else:
            self.status_var.set(
                f"Comparison unavailable for snapshot {result.snapshot_id} and HRI benchmark {result.benchmark_id}; "
                "see the compatibility and coverage notes above."
            )
        return result

    def _render_hri_comparison(self, result):
        for item in self.hri_overall_tree.get_children(""):
            self.hri_overall_tree.delete(item)
        for item in self.comparison_tree.get_children(""):
            self.comparison_tree.delete(item)
        unit = result.outcome_unit.title() if result.outcome_unit in {"game", "match"} else "Outcome"
        for column, heading in (
            ("personal_wins", f"Personal {unit.lower()} wins"),
            ("personal_losses", f"Personal {unit.lower()} losses"),
            ("personal_n", f"Personal decided {unit.lower()}s"),
            ("hri_wins", f"HRI {unit.lower()} wins"),
            ("hri_losses", f"HRI {unit.lower()} losses"),
            ("hri_n", f"HRI decided {unit.lower()}s"),
            ("hri_draws", f"HRI {unit.lower()} draws"),
            ("hri_total", f"HRI total {unit.lower()}s"),
        ):
            self.hri_overall_tree.heading(column, text=heading)
        for column, heading in (
            ("personal_n", f"Personal decided {unit.lower()}s"),
            ("hri_n", f"HRI decided {unit.lower()}s"),
            ("draws", f"HRI {unit.lower()} draws"),
            ("hri_n_total", f"HRI total {unit.lower()}s"),
        ):
            self.comparison_tree.heading(column, text=heading)
        if result.overall:
            row = result.overall
            self.hri_overall_tree.insert(
                "", "end", values=(
                    "Deck vs field", row.personal_wins, row.personal_losses, row.personal_decided,
                    _percentage(row.personal_win_rate), _interval(row.personal_wilson_95),
                    row.hri_wins, row.hri_losses, row.hri_decided, _percentage(row.hri_win_rate),
                    _interval(row.hri_wilson_95), "—" if row.hri_draws is None else row.hri_draws,
                    row.hri_total, row.matchup_rows,
                ),
            )
        for row in result.comparisons:
            self.comparison_tree.insert(
                "", "end", values=(
                    f"{row.opponent_leader} @ {row.opponent_base}",
                    _percentage(row.personal_win_rate), _interval(row.personal_wilson_95),
                    row.personal_decided, _percentage(row.hri_win_rate),
                    _interval(row.hri_wilson_95), row.hri_decided,
                    "—" if row.hri_draws is None else row.hri_draws,
                    row.hri_total, row.hri_confidence_tier,
                ),
            )

    def _export_hri_to(self, output_path):
        if self._last_comparison is None:
            raise ValueError("Run a comparison before exporting.")
        return export_hri_comparison_csv(self._last_comparison, output_path)

    def choose_hri_export(self):
        if self._last_comparison is None:
            self.status_var.set("Run a comparison before exporting a CSV.")
            return
        selected = filedialog.asksaveasfilename(
            title="Export HRI comparison CSV", defaultextension=".csv",
            initialfile=f"snapshot-{self._last_comparison.snapshot_id}-hri-comparison.csv",
            filetypes=(("CSV files", "*.csv"),),
        )
        if not selected:
            return
        try:
            path = self._export_hri_to(selected)
            self.status_var.set(f"Exported side-by-side HRI comparison to {path}")
        except Exception as error:
            self.status_var.set(f"Unable to export HRI comparison: {error}")

    def load_catalog(self):
        if not self.card_database_path.is_file():
            self.catalog_status_var.set(
                f"No local card catalog found at {self.card_database_path}. "
                "Import a validated SWU API export first."
            )
            self.status_var.set("Card catalog is not present; personal analysis remains available.")
            return False
        return self._start_background(
            "Loading the local card catalog; no network request will be made…",
            lambda: load_card_records(self.card_database_path),
            self._on_catalog_loaded,
            operation="catalog",
        )

    def _annotated_catalog_records(self, cards):
        records = annotate_legality(cards, self._legality_rules)
        for card in records:
            card["Database.printing_count"] = 1
            printing_id = (
                card.get("Database.printing_id")
                or card.get("Source.uuid")
                or card.get("Source.id")
                or card.get("Catalog.id")
            )
            card["Database.printing_ids"] = (str(printing_id),) if printing_id else ()
            card["Database.set_card_pairs"] = self._catalog_pair_label(card)
        return records

    def _refresh_legality_annotations(self):
        self._cards = self._annotated_catalog_records(self._catalog_source_cards)
        self._display_cards = (
            self._group_catalog_printings(self._cards)
            if self.catalog_group_variants_var.get()
            else list(self._cards)
        )
        for key, selected in tuple(self._catalog_value_filters.items()):
            current_values = {
                value for card in self._display_cards for value in self._catalog_field_values(card, key)
            }
            valid = tuple(value for value in selected if value in current_values)
            if valid:
                self._catalog_value_filters[key] = valid
            else:
                self._catalog_value_filters.pop(key, None)
        self._update_catalog_filters()
        self._render_cards()

    def _on_catalog_loaded(self, cards):
        self._catalog_source_cards = list(cards)
        self._cards = self._annotated_catalog_records(self._catalog_source_cards)
        self._display_cards = (
            self._group_catalog_printings(self._cards)
            if self.catalog_group_variants_var.get()
            else list(self._cards)
        )
        if not self._cards:
            self._catalog_columns = {}
            self._visible_catalog_columns = []
            self.card_tree.configure(columns=())
            self._update_catalog_filters()
            self.catalog_status_var.set(
                f"The local card catalog at {self.card_database_path} contains no card printings. "
                "Import a validated SWU API export to populate it."
            )
            return
        available = set().union(*(card.keys() for card in self._cards)) if self._cards else set()
        available.update({
            "Database.printing_count", "Database.printing_ids", "Database.set_card_pairs",
            "Catalog.Printings", "Legality.Premier", "Legality.Twin Suns", "Legality.Eternal",
        })
        ordered = [key for key in DEFAULT_CATALOG_COLUMNS if key in available]
        ordered.extend(sorted(available - set(ordered), key=str.casefold))
        self._catalog_columns = {key: self._catalog_heading(key) for key in ordered}
        if self._catalog_preferences is None:
            visible = [key for key in DEFAULT_CATALOG_COLUMNS if key in available]
        else:
            visible = [key for key in self._catalog_preferences if key in available]
        if not visible:
            visible = [key for key in DEFAULT_CATALOG_COLUMNS if key in available] or ordered[:1]
        self._apply_catalog_visible_columns(visible)
        self._update_catalog_filters()
        for key, selected in tuple(self._catalog_value_filters.items()):
            current_values = {
                value for card in self._display_cards for value in self._catalog_field_values(card, key)
            }
            valid = tuple(value for value in selected if value in current_values)
            if valid:
                self._catalog_value_filters[key] = valid
            else:
                self._catalog_value_filters.pop(key, None)
        if self._catalog_preferences is None or set(self._catalog_preferences) - available:
            self._catalog_preferences = list(self._visible_catalog_columns)
            try:
                self._write_catalog_preferences()
            except OSError as error:
                self.status_var.set(f"Unable to save default catalog columns: {error}")
        self.catalog_status_var.set(
            f"Loaded {len(self._cards):,} local card printing(s) from {self.card_database_path}. "
            "Catalog and original source fields are retained; rights and completeness are not established."
        )
        self._render_cards()

    def _render_cards(self):
        query = self.catalog_query_var.get().casefold().strip()
        self._update_catalog_filters()
        selected_legal_formats = {
            format_key for format_key, variable in self._catalog_legality_vars.items()
            if variable.get()
        }
        for item in self.card_tree.get_children(""):
            self.card_tree.delete(item)
        shown = 0
        for card in self._display_cards:
            if any(
                not set(self._catalog_value_filters[key]).intersection(
                    self._catalog_field_values(card, key)
                )
                for key in self._catalog_value_filters
                if key in self._catalog_columns
            ):
                continue
            if any(
                card.get(f"Legality.{FORMAT_LABELS[format_key]}") != "Legal"
                for format_key in selected_legal_formats
            ):
                continue
            searchable = " ".join(self._catalog_value(value) for value in card.values()).casefold()
            if query and not matches_card_query(query, searchable):
                continue
            values = [self._catalog_value(card.get(key)) for key in self._visible_catalog_columns]
            self.card_tree.insert("", "end", values=values)
            shown += 1
        if self._display_cards:
            self.catalog_status_var.set(
                f"Showing {shown:,} of {len(self._display_cards):,} catalog row(s) "
                f"covering {len(self._cards):,} printing(s). "
                "Search covers catalog and original source fields; rights and completeness are not established."
            )


def main():
    root = tk.Tk()
    SWUAnalysisApp(root)
    maximize_window(root)
    root.mainloop()


if __name__ == "__main__":
    main()