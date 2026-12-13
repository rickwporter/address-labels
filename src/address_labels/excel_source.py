"""Read an Excel address list into labels and skipped rows."""

import re
from pathlib import Path
from typing import Any
from typing import Iterable

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .types import Label
from .types import Skipped
from .utils import cell_text
from .utils import fail

# Header text -> role. Normalization lowercases and strips punctuation.
ALIASES: dict[str, tuple[str, ...]] = {
    "name": (
        "name",
        "full name",
        "recipient",
        "addressee",
        "mailing name",
        "label name",
        "card name",
        "to",
        "who",
        "household",
        "family",
        "family name",
        "names",
    ),
    "first": ("first", "first name", "firstname", "given name"),
    "last": ("last", "last name", "lastname", "surname"),
    "spouse": ("spouse", "partner", "spouse name"),
    "address1": (
        "address",
        "address 1",
        "address1",
        "address line 1",
        "street",
        "street address",
        "street 1",
        "addr",
        "addr 1",
        "line 1",
        "mailing address",
        "home street",
        "home address",
        "home address 1",
    ),
    "address2": (
        "address 2",
        "address2",
        "address line 2",
        "street 2",
        "addr 2",
        "line 2",
        "apartment",
        "apt",
        "unit",
        "suite",
        "home street 2",
        "home address 2",
    ),
    "city": ("city", "town", "home city"),
    "state": ("state", "province", "home state", "state province"),
    "zip": (
        "zip",
        "zip code",
        "zipcode",
        "postal",
        "postal code",
        "postcode",
        "post code",
        "home zip",
        "home postal code",
        "home zip code",
    ),
    "csz": ("city state zip", "city state postal", "csz"),
    "country": ("country", "home country"),
    "delivery": (
        "delivery",
        "delivery method",
        "method",
        "shipping",
        "ship",
        "mail",
        "how",
        "how to deliver",
        "how to send",
        "send via",
        "disposition",
    ),
    "hand": ("hand deliver", "hand delivery", "hand delivered"),
    "notes": ("notes", "note", "comments", "comment"),
}
ROLE_BY_HEADER = {alias: role for role, names in ALIASES.items() for alias in names}

HAND_DELIVER = re.compile(r"hand[\s-]*deliver(?:y|ed)?", re.IGNORECASE)
NEGATED = re.compile(r"\b(not|no|don'?t|do not)\b", re.IGNORECASE)
AFFIRMATIVE = {"y", "yes", "true", "x", "1", "checked"}
US_COUNTRIES = {
    "us",
    "usa",
    "u.s.",
    "u.s.a.",
    "united states",
    "united states of america",
}
ADDRESS_ROLES = {"address1", "address2", "city", "state", "zip", "csz", "country"}
HEADER_SCAN_ROWS = 20
BLANK_ROW_LIMIT = 50
MAX_CONTENT_ROWS = 5000
STATE_CODE_LENGTH = 2
STATE_CODE_TEXT_MAX = 5
ZIP_LENGTH = 5
ZIP_PLUS_4_LENGTH = 9


def open_workbook(excel: Path) -> Workbook:
    """Open the Excel workbook."""
    try:
        return load_workbook(excel, data_only=False)
    except OSError as exc:
        fail(f"Could not read {excel}: {exc}")
    except Exception as exc:
        fail(f"Could not open {excel} as an Excel workbook: {exc}")


def choose_sheet(
    workbook: Workbook,
    sheet_name: str | None,
) -> tuple[Worksheet, list[Any], list[str | None], list[tuple[int, list[Any]]]]:
    """Read one worksheet, or the first visible sheet when no name is given.

    The return includes the worksheet, headers, roles, and data_rows.
    """
    worksheet = _select_worksheet(workbook, sheet_name)
    found = _locate_table(worksheet)
    if found is None:
        _fail_no_columns(workbook, worksheet.title)
    _score, headers, roles, data_rows = found
    return worksheet, headers, roles, data_rows


def _select_worksheet(workbook: Workbook, sheet_name: str | None) -> Worksheet:
    """Return the named worksheet, or the first visible sheet."""
    if sheet_name is None:
        visible = [worksheet for worksheet in workbook.worksheets if worksheet.sheet_state == "visible"]
        sheets = visible or list(workbook.worksheets)
        if not sheets:
            fail("Workbook has no worksheets.")
        return sheets[0]

    wanted = _normalize_sheet_name(sheet_name)
    for worksheet in workbook.worksheets:
        if _normalize_sheet_name(worksheet.title) == wanted:
            return worksheet
    names = ", ".join(worksheet.title for worksheet in workbook.worksheets)
    fail(f"No worksheet named {sheet_name!r}. Sheets: {names}")


def _normalize_sheet_name(name: str) -> str:
    return re.sub(r"\s+", " ", name).strip().casefold()


def _locate_table(sheet: Worksheet):
    rows = _content_rows(sheet)
    best = None
    best_score = 0
    for index, (_number, values) in enumerate(rows[:HEADER_SCAN_ROWS]):
        headers = [normalize_header(value) for value in values]
        roles = assign_roles(headers)
        score = score_roles(roles)
        if score > best_score:
            best_score = score
            best = (score, values, roles, rows[index + 1 :])
    return best


def _content_rows(sheet: Worksheet) -> list[tuple[int, list[Any]]]:
    rows: list[tuple[int, list[Any]]] = []
    blanks = 0
    for number, row in enumerate(sheet.iter_rows(values_only=True), start=1):
        values = list(row)
        while values and _blank(values[-1]):
            values.pop()
        if not values or all(_blank(value) for value in values):
            blanks += 1
            if blanks >= BLANK_ROW_LIMIT:
                break
            continue
        blanks = 0
        rows.append((number, values))
        if len(rows) >= MAX_CONTENT_ROWS:
            break
    return rows


def labels_from_rows(
    roles: list[str | None],
    data_rows: list[tuple[int, list[Any]]],
) -> tuple[list[Label], list[Skipped]]:
    """Create lists of Labels and Skipped from the data and roles."""
    labels: list[Label] = []
    skipped: list[Skipped] = []
    width = len(roles)
    for number, values in data_rows:
        padded = list(values) + [None] * (width - len(values))
        fields = {role: padded[index] for index, role in enumerate(roles) if role}
        texts = [cell_text(value) for value in padded[:width]]
        name = _compose_name(fields)
        if _is_empty_person(name, fields):
            continue
        if _marked_hand_deliver(texts, roles, fields):
            skipped.append(Skipped(row=number, name=name, reason="hand deliver"))
            continue
        if not _has_street(fields):
            skipped.append(Skipped(row=number, name=name, reason="no address"))
            continue
        lines, bold_first = _label_lines(name, fields)
        labels.append(Label(lines=lines, bold_first=bold_first))
    return labels, skipped


def _is_empty_person(name: str, fields: dict[str, Any]) -> bool:
    if name:
        return False
    return not any(cell_text(fields.get(role)) for role in ADDRESS_ROLES)


def _marked_hand_deliver(texts: Iterable[str], roles: list[str | None], fields: dict[str, Any]) -> bool:
    for text, role in zip(texts, roles, strict=False):
        if not text:
            continue
        if role == "hand" and _hand_column_marked(text):
            return True
        if role == "delivery" and _delivery_marked(text):
            return True
        if _is_hand_deliver_phrase(text):
            return True
    hand_value = fields.get("hand")
    if hand_value is True:
        return True
    return False


def _is_hand_deliver_phrase(text: str) -> bool:
    cleaned = text.strip().strip(".").strip("()[]").strip()
    return bool(HAND_DELIVER.fullmatch(cleaned))


def _hand_column_marked(text: str) -> bool:
    if _delivery_marked(text):
        return True
    return text.strip().casefold() in AFFIRMATIVE


def _delivery_marked(text: str) -> bool:
    if NEGATED.search(text):
        return False
    return bool(HAND_DELIVER.search(text))


def _has_street(fields: dict[str, Any]) -> bool:
    if _clean(cell_text(fields.get("address1"))) or _clean(cell_text(fields.get("address2"))):
        return True
    return bool(_clean(cell_text(fields.get("csz"))) and not _clean(cell_text(fields.get("city"))))


def _compose_name(fields: dict[str, Any]) -> str:
    explicit = _clean(cell_text(fields.get("name")))
    if explicit:
        return explicit
    first = _clean(cell_text(fields.get("first")))
    last = _clean(cell_text(fields.get("last")))
    spouse = _clean(cell_text(fields.get("spouse")))
    if first and last and spouse and " " not in spouse:
        return f"{first} and {spouse} {last}"
    primary = " ".join(part for part in (first, last) if part)
    if spouse and primary:
        return f"{primary} and {spouse}"
    return primary or spouse


def _label_lines(name: str, fields: dict[str, Any]) -> tuple[list[str], bool]:
    lines: list[str] = []
    if name:
        lines.append(name)
    for role in ("address1", "address2"):
        for raw_piece in cell_text(fields.get(role)).splitlines():
            piece = _clean(raw_piece)
            if piece and piece not in lines:
                lines.append(piece)
    city = _city_line(fields)
    if city and city not in lines:
        lines.append(city)
    country = _clean(cell_text(fields.get("country")))
    if country and country.casefold() not in US_COUNTRIES and country not in lines:
        lines.append(country)
    return lines, bool(name)


def _city_line(fields: dict[str, Any]) -> str:
    city = _clean(cell_text(fields.get("city")))
    state = _format_state(cell_text(fields.get("state")))
    zip_code = _format_zip(fields.get("zip"))
    if not (city or state or zip_code):
        return _clean(cell_text(fields.get("csz")))
    if city and state:
        place = f"{city}, {state}"
    else:
        place = city or state
    if place and zip_code:
        return f"{place} {zip_code}"
    return place or zip_code


def _format_state(text: str) -> str:
    text = _clean(text)
    letters = re.sub(r"[^A-Za-z]", "", text)
    if len(letters) == STATE_CODE_LENGTH and len(text) <= STATE_CODE_TEXT_MAX:
        return letters.upper()
    return text


def _format_zip(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, int):
        digits = str(abs(value))
        if len(digits) <= ZIP_LENGTH:
            return digits.zfill(ZIP_LENGTH)
        if len(digits) == ZIP_PLUS_4_LENGTH:
            return f"{digits[:ZIP_LENGTH]}-{digits[ZIP_LENGTH:]}"
        return digits
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0", text):
        return _format_zip(int(float(text)))
    if re.fullmatch(rf"\d{{1,{ZIP_LENGTH}}}", text):
        return text.zfill(ZIP_LENGTH)
    return text


def _fail_no_columns(workbook: Workbook, sheet_name: str) -> None:
    lines = [f"Could not find name and address columns on {sheet_name!r}."]
    for sheet in workbook.worksheets:
        preview = _first_row_preview(sheet)
        lines.append(f"  {sheet.title}: {preview}")
    lines.append("Expected headers such as Name, Address, City, State, and Zip.")
    lines.append('A person is skipped when a cell is "Hand deliver", or a Hand deliver column is Yes.')
    fail("\n".join(lines))


def _first_row_preview(sheet: Worksheet) -> str:
    for _number, values in _content_rows(sheet)[:1]:
        cells = [cell_text(value) for value in values if cell_text(value)]
        if cells:
            return ", ".join(cells[:12])
    return "(empty)"


def assign_roles(headers: list[str]) -> list[str | None]:
    """Map normalized headers to column roles, keeping the first match of each."""
    roles: list[str | None] = []
    used: set[str] = set()
    for header in headers:
        role = ROLE_BY_HEADER.get(header)
        if role == "address1" and "address1" in used and "address2" not in used:
            role = "address2"
        if role in used:
            role = None
        if role:
            used.add(role)
        roles.append(role)
    return roles


def score_roles(roles: list[str | None]) -> int:
    """How many useful address fields this header row identifies."""
    present = {role for role in roles if role}
    if not ({"name", "first", "last"} & present):
        return 0
    if not ({"address1", "city", "csz"} & present):
        return 0
    return len(present)


def normalize_header(value: Any) -> str:
    """Lowercase a header and collapse punctuation to spaces."""
    text = cell_text(value).lower().replace("_", " ").replace("-", " ").replace("/", " ")
    text = re.sub(r"[^a-z0-9\s]", "", text)
    return re.sub(r"\s+", " ", text).strip()


def _clean(text: str) -> str:
    return re.sub(r"[ \t]+", " ", text).strip()


def _blank(value: Any) -> bool:
    return cell_text(value) == ""
