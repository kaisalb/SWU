"""Offline visual theme and original SWULab artwork for the desktop interface."""

import math


PALETTE = {
    "background": "#101923",
    "panel": "#1B2835",
    "grid": "#314354",
    "text": "#F1F4F7",
    "gold": "#D8B45A",
    "muted": "#AAB8C6",
    "blue": "#4B91C7",
    "green": "#62A35D",
    "red": "#D45C56",
    "selection": "#594A2B",
    "input": "#17232F",
    "tree": "#14212D",
    "border": "#3B5062",
}

ASPECT_STYLES = {
    "Vigilance": {
        "color": "#3988BD", "text": "#79BDEA", "ink": "#07131D", "glyph": "shield",
    },
    "Command": {
        "color": "#578F50", "text": "#8AC982", "ink": "#08170A", "glyph": "square",
    },
    "Aggression": {
        "color": "#C64949", "text": "#F27D78", "ink": "#1B0808", "glyph": "arrow",
    },
    "Cunning": {
        "color": "#D4A92F", "text": "#F0CB66", "ink": "#211805", "glyph": "diamond",
    },
    "Heroism": {
        "color": "#E7E7DF", "text": "#F4F3EA", "ink": "#252B32", "glyph": "star",
    },
    "Villainy": {
        "color": "#697386", "text": "#AAB6CE", "ink": "#111725", "glyph": "crescent",
    },
}


def aspect_name(value):
    """Return a canonical aspect name only when the whole value is one known aspect."""
    value = str(value or "").strip().casefold()
    return next((name for name in ASPECT_STYLES if name.casefold() == value), None)


def aspect_style(value):
    """Return the style for an exact, known aspect label; combined labels stay neutral."""
    name = aspect_name(value)
    if name is None:
        return None
    return {"name": name, **ASPECT_STYLES[name]}


def aspect_tag(value):
    name = aspect_name(value)
    return f"aspect-{name.casefold()}" if name else None


def configure_ttk_styles(style):
    """Apply the shared SWU-inspired palette to ttk widgets."""
    try:
        style.theme_use("clam")
    except Exception:
        pass
    style.configure("TFrame", background=PALETTE["background"])
    style.configure("Panel.TFrame", background=PALETTE["panel"])
    style.configure("TLabel", background=PALETTE["background"], foreground=PALETTE["text"])
    style.configure("Panel.TLabel", background=PALETTE["panel"], foreground=PALETTE["text"])
    style.configure(
        "Header.TLabel", background=PALETTE["background"], foreground=PALETTE["gold"],
        font=("Segoe UI", 19, "bold"),
    )
    style.configure(
        "Subheader.TLabel", background=PALETTE["background"], foreground=PALETTE["muted"],
        font=("Segoe UI", 9),
    )
    style.configure(
        "Section.TLabel", background=PALETTE["panel"], foreground=PALETTE["gold"],
        font=("Segoe UI", 10, "bold"),
    )
    style.configure(
        "AspectLegend.TFrame", background=PALETTE["background"],
    )
    style.configure(
        "AspectLegend.TLabel", background=PALETTE["background"], foreground=PALETTE["text"],
        font=("Segoe UI", 9, "bold"),
    )
    style.configure(
        "TButton", padding=(10, 6), background=PALETTE["grid"], foreground=PALETTE["text"],
        bordercolor=PALETTE["border"], focusthickness=1, focuscolor=PALETTE["gold"],
    )
    style.map(
        "TButton",
        background=[("disabled", PALETTE["panel"]), ("pressed", PALETTE["selection"]),
                    ("active", PALETTE["border"])],
        foreground=[("disabled", PALETTE["muted"])],
    )
    style.configure(
        "Accent.TButton", padding=(11, 7), background=PALETTE["gold"],
        foreground=PALETTE["background"], font=("Segoe UI", 9, "bold"),
    )
    style.map(
        "Accent.TButton",
        background=[("disabled", PALETTE["grid"]), ("pressed", "#B8953F"), ("active", "#E8C66F")],
        foreground=[("disabled", PALETTE["muted"])],
    )
    style.configure("TCheckbutton", background=PALETTE["panel"], foreground=PALETTE["text"])
    style.map(
        "TCheckbutton", background=[("active", PALETTE["panel"])],
        foreground=[("disabled", PALETTE["muted"])],
    )
    style.configure(
        "TEntry", fieldbackground=PALETTE["input"], foreground=PALETTE["text"],
        insertcolor=PALETTE["gold"], bordercolor=PALETTE["border"], padding=4,
    )
    style.configure(
        "TCombobox", fieldbackground=PALETTE["input"], background=PALETTE["grid"],
        foreground=PALETTE["text"], arrowcolor=PALETTE["gold"], padding=4,
    )
    style.map(
        "TCombobox", fieldbackground=[("readonly", PALETTE["input"])],
        foreground=[("readonly", PALETTE["text"])],
    )
    style.configure(
        "Treeview", background=PALETTE["tree"], fieldbackground=PALETTE["tree"],
        foreground=PALETTE["text"], rowheight=25, bordercolor=PALETTE["border"],
        font=("Segoe UI", 9),
    )
    style.map(
        "Treeview", background=[("selected", PALETTE["selection"])],
        foreground=[("selected", PALETTE["text"])],
    )
    style.configure(
        "Treeview.Heading", background=PALETTE["grid"], foreground=PALETTE["gold"],
        font=("Segoe UI", 9, "bold"), padding=(7, 7), relief="flat",
    )
    style.map(
        "Treeview.Heading", background=[("active", PALETTE["border"])],
        foreground=[("active", PALETTE["text"])],
    )
    style.configure("TNotebook", background=PALETTE["background"], borderwidth=0)
    style.configure(
        "TNotebook.Tab", background=PALETTE["grid"], foreground=PALETTE["muted"],
        padding=(14, 8), font=("Segoe UI", 9, "bold"),
    )
    style.map(
        "TNotebook.Tab", background=[("selected", PALETTE["gold"]), ("active", PALETTE["border"])],
        foreground=[("selected", PALETTE["background"]), ("active", PALETTE["text"])],
    )


def _point_in_polygon(x, y, points):
    inside = False
    previous_x, previous_y = points[-1]
    for current_x, current_y in points:
        if (current_y > y) != (previous_y > y):
            crossing_x = (previous_x - current_x) * (y - current_y) / (previous_y - current_y) + current_x
            if x < crossing_x:
                inside = not inside
        previous_x, previous_y = current_x, current_y
    return inside


def _star_points():
    return tuple(
        (math.cos(-math.pi / 2 + index * math.pi / 5) * (0.72 if index % 2 == 0 else 0.32),
         math.sin(-math.pi / 2 + index * math.pi / 5) * (0.72 if index % 2 == 0 else 0.32))
        for index in range(10)
    )


def _glyph_contains(glyph, x, y):
    if glyph == "shield":
        return _point_in_polygon(x, y, ((-0.65, -0.62), (0.65, -0.62), (0.57, 0.12), (0, 0.72), (-0.57, 0.12)))
    if glyph == "square":
        return -0.55 <= x <= 0.55 and -0.55 <= y <= 0.55
    if glyph == "arrow":
        return _point_in_polygon(x, y, ((-0.72, -0.08), (0.12, -0.08), (0.12, -0.48), (0.76, 0), (0.12, 0.48), (0.12, 0.08), (-0.72, 0.08)))
    if glyph == "diamond":
        return abs(x) + abs(y) <= 0.82
    if glyph == "star":
        return _point_in_polygon(x, y, _star_points())
    if glyph == "crescent":
        return x * x + y * y <= 0.62 ** 2 and (x - 0.24) ** 2 + y * y >= 0.53 ** 2
    return False


def _hex_rgb(value):
    return bytes.fromhex(value.lstrip("#"))


def _badge_rows(name, size):
    metadata = ASPECT_STYLES[name]
    color = _hex_rgb(metadata["color"])
    ink = _hex_rgb(metadata["ink"])
    ring = _hex_rgb(PALETTE["gold"])
    background = _hex_rgb(PALETTE["background"])
    center = (size - 1) / 2
    radius = size * 0.46
    rows = []
    for row in range(size):
        pixels = []
        for column in range(size):
            dx = (column - center) / radius
            dy = (row - center) / radius
            distance = dx * dx + dy * dy
            if distance > 1:
                pixel = background
            elif distance > 0.76:
                pixel = ring
            elif _glyph_contains(metadata["glyph"], dx, dy):
                pixel = ink
            else:
                pixel = color
            pixels.append("#" + pixel.hex())
        rows.append(pixels)
    return rows


def create_aspect_badges(master, size=26):
    """Create small, original geometric aspect icons using Tk's built-in PPM support."""
    import tkinter as tk

    badges = {}
    for name in ASPECT_STYLES:
        badge = tk.PhotoImage(master=master, width=size, height=size)
        for row_number, row in enumerate(_badge_rows(name, size)):
            badge.put("{" + " ".join(row) + "}", to=(0, row_number))
        badges[name] = badge
    return badges


def _swulab_logo_rows(size):
    background = _hex_rgb(PALETTE["background"])
    panel = _hex_rgb(PALETTE["panel"])
    gold = _hex_rgb(PALETTE["gold"])
    aspects = tuple(_hex_rgb(ASPECT_STYLES[name]["color"]) for name in ASPECT_STYLES)
    center = (size - 1) / 2
    radius = size * 0.48
    shield = ((-0.76, -0.78), (0.76, -0.78), (0.68, 0.20), (0, 0.90), (-0.68, 0.20))
    inner_shield = tuple((x * 0.82, y * 0.84) for x, y in shield)
    orbit_radius = 0.48
    orbit_width = max(0.035, 2.2 / size)
    aspect_centers = tuple(
        (math.cos(-math.pi / 2 + index * math.tau / len(aspects)) * 0.49,
         math.sin(-math.pi / 2 + index * math.tau / len(aspects)) * 0.49)
        for index in range(len(aspects))
    )
    aspect_radius = max(0.045, 2.8 / size)
    rows = []
    for row in range(size):
        pixels = []
        for column in range(size):
            x = (column - center) / radius
            y = (row - center) / radius
            if not _point_in_polygon(x, y, shield):
                pixel = background
            elif not _point_in_polygon(x, y, inner_shield):
                pixel = gold
            else:
                pixel = panel
                orbit_distance = math.sqrt((x * 0.95) ** 2 + (y * 1.05) ** 2)
                if abs(orbit_distance - orbit_radius) <= orbit_width:
                    pixel = gold
                for aspect_center, aspect_color in zip(aspect_centers, aspects):
                    if ((x - aspect_center[0]) ** 2 + (y - aspect_center[1]) ** 2
                            <= aspect_radius ** 2):
                        pixel = aspect_color
                if _glyph_contains("star", x / 0.31, y / 0.31):
                    pixel = gold
            pixels.append("#" + pixel.hex())
        rows.append(pixels)
    return rows


def create_swulab_logo(master, size=56):
    """Create the original SWULab shield mark without external artwork or dependencies."""
    import tkinter as tk

    logo = tk.PhotoImage(master=master, width=size, height=size)
    for row_number, row in enumerate(_swulab_logo_rows(size)):
        logo.put("{" + " ".join(row) + "}", to=(0, row_number))
    return logo


def create_swulab_icons(master, sizes=(16, 32, 64)):
    """Create retained multi-resolution SWULab window icons."""
    return tuple(create_swulab_logo(master, size) for size in sizes)