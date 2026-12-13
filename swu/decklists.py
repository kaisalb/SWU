"""User-initiated deck-list retrieval and conservative local catalog resolution."""

from dataclasses import dataclass
from datetime import datetime, timezone
import io
import json
from pathlib import Path
import re
from urllib.error import HTTPError, URLError
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener
from uuid import uuid4

from .cards import load_card_records


DECODER_URL = "https://api.swuapi.com/qr/decode"
MAX_DECK_BYTES = 2 * 1024 * 1024
SUPPORTED_HOSTS = {"swudb.com", "www.swudb.com", "swubase.com", "www.swubase.com",
                   "swuforge.com", "www.swuforge.com"}
SECTIONS = ("Leader", "Second leader", "Base", "Main deck", "Sideboard")


class DecklistError(ValueError):
    """An unsupported or malformed deck list or a failed retrieval."""


@dataclass(frozen=True)
class DeckCard:
    section: str
    card_id: str
    count: int
    name: str = ""
    subtitle: str = ""
    card_type: str = ""
    cost: str = ""
    aspects: str = ""
    text: str = ""
    resolution: str = "Unresolved"


@dataclass(frozen=True)
class Decklist:
    name: str
    author: str
    cards: tuple
    source: str = ""
    retrieved_at: str = ""


def validate_deck_url(url):
    url = str(url or "").strip()
    if len(url) > 512:
        raise DecklistError("Deck link is too long")
    try:
        parts = urlsplit(url)
        port = parts.port
    except ValueError as error:
        raise DecklistError("Invalid deck link") from error
    if (parts.scheme != "https" or parts.hostname not in SUPPORTED_HOSTS
            or parts.username is not None or parts.password is not None or port is not None
            or parts.query or parts.fragment):
        raise DecklistError("Use a public HTTPS deck link from SWUDB, SWUBase, or SWU Forge without a query or credentials")
    if not re.fullmatch(r"/[A-Za-z0-9_-]+(?:/[A-Za-z0-9_-]+)+/?", parts.path):
        raise DecklistError("Deck link must contain a supported public deck path")
    if parts.hostname.endswith("swudb.com") and not re.fullmatch(r"/deck/(?:view/)?[A-Za-z0-9_-]+/?", parts.path, re.I):
        raise DecklistError("SWUDB links must have the form https://swudb.com/deck/ID")
    return url


def make_deck_qr(url):
    """Encode a public link locally; the resulting PNG contains the link itself."""
    url = validate_deck_url(url)
    try:
        import qrcode
    except ImportError as error:
        raise DecklistError("Install the qrcode[pil] package to retrieve online decks") from error
    output = io.BytesIO()
    qrcode.make(url).save(output, format="PNG")
    return output.getvalue()


class _NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def fetch_decklist(url, timeout=30):
    """Send the link's locally generated QR to the documented SWU API decoder."""
    url = validate_deck_url(url)
    image = make_deck_qr(url)
    boundary = "swudeck" + uuid4().hex
    body = (f"--{boundary}\r\nContent-Disposition: form-data; name=\"image\"; filename=\"deck.png\"\r\n"
            "Content-Type: image/png\r\n\r\n").encode("ascii") + image + f"\r\n--{boundary}--\r\n".encode("ascii")
    request = Request(DECODER_URL, data=body, headers={
        "Content-Type": f"multipart/form-data; boundary={boundary}",
        "Accept": "application/json", "User-Agent": "SWU-Deck-Lab/1.0",
    }, method="POST")
    try:
        with build_opener(_NoRedirect()).open(request, timeout=timeout) as response:
            data = response.read(MAX_DECK_BYTES + 1)
    except (HTTPError, URLError, OSError, TimeoutError) as error:
        raise DecklistError(f"SWU API could not retrieve this public deck: {error}") from error
    if len(data) > MAX_DECK_BYTES:
        raise DecklistError("SWU API response exceeds the deck-list size limit")
    try:
        payload = json.loads(data.decode("utf-8-sig"))
    except (UnicodeError, ValueError) as error:
        raise DecklistError("SWU API returned invalid UTF-8 JSON") from error
    if not isinstance(payload, dict) or not isinstance(payload.get("deck"), dict):
        raise DecklistError("SWU API returned an invalid deck response")
    return parse_json_deck(payload["deck"], source=url)


def _quantity(value, context):
    if isinstance(value, bool) or not isinstance(value, int) or value < 1 or value > 1000:
        raise DecklistError(f"{context}: count must be an integer between 1 and 1000")
    return value


def _json_card(value, section):
    if not isinstance(value, dict):
        raise DecklistError(f"{section}: each card must be an object with an ID and count")
    card_id = value.get("id")
    if not isinstance(card_id, str) or not re.fullmatch(r"[A-Za-z0-9-]+_[A-Za-z0-9-]+", card_id):
        raise DecklistError(f"{section}: invalid or missing set/card ID")
    return DeckCard(section, card_id.upper(), _quantity(value.get("count"), section))


def parse_json_deck(payload, source=""):
    if not isinstance(payload, dict):
        raise DecklistError("Deck JSON must be an object")
    metadata = payload.get("metadata", {})
    if not isinstance(metadata, dict):
        raise DecklistError("Deck metadata must be an object")
    cards = []
    if payload.get("secondLeader") is not None and payload.get("secondleader") is not None:
        raise DecklistError("Deck JSON contains conflicting second-leader fields")
    for key, section in (("leader", "Leader"), ("secondLeader", "Second leader"),
                         ("secondleader", "Second leader"), ("base", "Base")):
        if payload.get(key) is not None:
            cards.append(_json_card(payload[key], section))
    for key, section in (("deck", "Main deck"), ("sideboard", "Sideboard")):
        values = payload.get(key, [])
        if not isinstance(values, list) or len(values) > 1000:
            raise DecklistError(f"{key} must be a list of at most 1000 cards")
        cards.extend(_json_card(value, section) for value in values)
    if not cards or not isinstance(payload.get("deck"), list):
        raise DecklistError("Deck JSON must contain a deck list and at least one card")
    return Decklist(str(metadata.get("name") or "Untitled deck"), str(metadata.get("author") or ""),
                    tuple(cards), source, datetime.now(timezone.utc).isoformat())


def parse_text_deck(text, source=""):
    headings = {"leader": "Leader", "secondleader": "Second leader", "base": "Base",
                "maindeck": "Main deck", "deck": "Main deck", "sideboard": "Sideboard"}
    section = None
    cards = []
    for line_number, raw in enumerate(text.splitlines(), 1):
        line = raw.strip().lstrip("\ufeff")
        if not line:
            continue
        heading = re.sub(r"[\s_-]+", "", line).casefold()
        if heading in headings:
            section = headings[heading]
            continue
        parts = [part.strip() for part in line.split("|")]
        if not section or len(parts) not in (2, 3) or not parts[0].isdigit() or not parts[1] or (len(parts) == 3 and not parts[2]):
            raise DecklistError(f"Line {line_number}: expected a section heading or count | name | optional subtitle")
        count = _quantity(int(parts[0]), f"Line {line_number}")
        cards.append(DeckCard(section, "", count, parts[1], parts[2] if len(parts) == 3 else ""))
        if len(cards) > 1000:
            raise DecklistError("Deck text contains too many rows")
    if not cards or not any(card.section == "Main deck" for card in cards):
        raise DecklistError("Deck text must contain at least one MainDeck card")
    return Decklist(Path(source).stem if source else "Imported deck", "", tuple(cards), source,
                    datetime.now(timezone.utc).isoformat())


def load_deck_file(path):
    path = Path(path)
    try:
        with path.open("rb") as file:
            raw = file.read(MAX_DECK_BYTES + 1)
        if len(raw) > MAX_DECK_BYTES:
            raise DecklistError("Deck file exceeds the size limit")
        text = raw.decode("utf-8-sig")
    except (OSError, UnicodeError) as error:
        raise DecklistError(f"Cannot read UTF-8 deck file: {error}") from error
    if path.suffix.casefold() == ".json" or text.lstrip().startswith("{"):
        try:
            payload = json.loads(text)
        except ValueError as error:
            raise DecklistError(f"Invalid deck JSON: {error}") from error
        return parse_json_deck(payload, source=str(path))
    return parse_text_deck(text, source=str(path))


def resolve_decklist(deck, database_path=None, records=None):
    """Resolve exact printing IDs, or text identities without inventing a printing."""
    from dataclasses import replace

    if records is None:
        from .database import default_database_path
        path = Path(database_path) if database_path is not None else default_database_path()
        records = load_card_records(path) if path.is_file() else []
    ids, names = {}, {}

    def id_key(value):
        match = re.fullmatch(r"([A-Z0-9-]+)_([A-Z-]*)([0-9]+)", str(value).upper())
        if match:
            return f"{match.group(1)}_{match.group(2)}{int(match.group(3))}"
        return str(value).upper()

    for record in records:
        set_code = str(record.get("Database.set_code") or "").upper()
        number = str(record.get("Database.collector_number") or "").upper()
        source_id = record.get("Source.id")
        if source_id:
            ids.setdefault(id_key(source_id), []).append(record)
        elif set_code and number:
            ids.setdefault(id_key(f"{set_code}_{number}"), []).append(record)
        name = str(record.get("Database.name") or "").strip().casefold()
        subtitle = str(record.get("Database.subtitle") or "").strip().casefold()
        if name:
            names.setdefault((name, subtitle), []).append(record)

    result = []
    for card in deck.cards:
        candidates = ids.get(id_key(card.card_id), []) if card.card_id else names.get(
            (card.name.casefold(), card.subtitle.casefold()), [])
        # Multiple printings may share an ID; only use attributes if they agree.
        fields = ("Database.name", "Database.subtitle", "Database.card_type", "Catalog.Cost",
                  "Catalog.Aspects", "Catalog.FrontText")
        signatures = {json.dumps([r.get(k) for k in fields], sort_keys=True, ensure_ascii=False) for r in candidates}
        if len(signatures) != 1:
            result.append(replace(card, resolution="Ambiguous" if candidates else "Not in local catalog"))
            continue
        record = candidates[0]
        aspects = record.get("Catalog.Aspects") or []
        result.append(replace(card, name=str(record.get("Database.name") or card.name),
                              subtitle=str(record.get("Database.subtitle") or card.subtitle),
                              card_type=str(record.get("Database.card_type") or ""),
                              cost=str(record.get("Catalog.Cost") if record.get("Catalog.Cost") is not None else ""),
                              aspects=", ".join(aspects) if isinstance(aspects, list) else str(aspects),
                              text=str(record.get("Catalog.FrontText") or ""),
                              resolution="Exact ID" if card.card_id else "Name only; printing unspecified"))
    return replace(deck, cards=tuple(result))