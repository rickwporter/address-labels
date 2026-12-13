from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pytest
import typer
from openpyxl import Workbook

from address_labels import excel_source
from address_labels.excel_source import _blank
from address_labels.excel_source import _city_line
from address_labels.excel_source import _clean
from address_labels.excel_source import _compose_name
from address_labels.excel_source import _content_rows
from address_labels.excel_source import _delivery_marked
from address_labels.excel_source import _format_state
from address_labels.excel_source import _format_zip
from address_labels.excel_source import _hand_column_marked
from address_labels.excel_source import _has_street
from address_labels.excel_source import _is_empty_person
from address_labels.excel_source import _is_hand_deliver_phrase
from address_labels.excel_source import _label_lines
from address_labels.excel_source import _marked_hand_deliver
from address_labels.excel_source import _select_worksheet
from address_labels.excel_source import assign_roles
from address_labels.excel_source import choose_sheet
from address_labels.excel_source import labels_from_rows
from address_labels.excel_source import normalize_header
from address_labels.excel_source import open_workbook
from address_labels.excel_source import score_roles
from address_labels.types import Label
from address_labels.types import Skipped

ROLES = [
    "name",
    "first",
    "last",
    "spouse",
    "address1",
    "address2",
    "city",
    "state",
    "zip",
    "csz",
    "country",
    "delivery",
    "hand",
    "notes",
]


def person(number: int, **fields: object) -> tuple[int, list[object]]:
    return number, [fields.get(role) for role in ROLES]


def test_open_workbook_reads_xlsx_and_rejects_bad_files(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    path = tmp_path / "book.xlsx"
    workbook = Workbook()
    workbook.active.append(["Name"])
    workbook.save(path)

    opened = open_workbook(path)
    assert opened.active["A1"].value == "Name"
    opened.close()

    bogus = tmp_path / "bogus.xlsx"
    bogus.write_text("not a workbook")
    with pytest.raises(typer.Exit) as caught:
        open_workbook(bogus)
    assert caught.value.exit_code == 1
    assert "Excel workbook" in capsys.readouterr().err

    with (
        patch.object(excel_source, "load_workbook", side_effect=OSError("denied")),
        pytest.raises(typer.Exit),
    ):
        open_workbook(path)
    message = capsys.readouterr().err
    assert "Could not read" in message
    assert "denied" in message


def test_select_worksheet_prefers_visible_sheets_and_normalized_names(
    capsys: pytest.CaptureFixture[str],
) -> None:
    workbook = Workbook()
    hidden = workbook.active
    hidden.title = "Hidden"
    hidden.sheet_state = "hidden"
    visible = workbook.create_sheet("My  Sheet")

    assert _select_worksheet(workbook, None).title == "My  Sheet"
    assert _select_worksheet(workbook, " my   sheet ").title == "My  Sheet"

    visible.sheet_state = "hidden"
    assert _select_worksheet(workbook, None).title == "Hidden"

    with pytest.raises(typer.Exit):
        _select_worksheet(workbook, "Nope")
    message = capsys.readouterr().err
    assert "Nope" in message
    assert "Hidden" in message

    with pytest.raises(typer.Exit):
        _select_worksheet(SimpleNamespace(worksheets=[]), None)
    assert "no worksheets" in capsys.readouterr().err


def test_choose_sheet_uses_the_best_header_row() -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Holiday card list"])
    sheet.append(["Name", "Street", "City"])
    sheet.append(["Ada", "1 Main", "Durham"])

    _worksheet, headers, roles, data_rows = choose_sheet(workbook, None)

    assert headers == ["Name", "Street", "City"]
    assert roles == ["name", "address1", "city"]
    assert data_rows == [(3, ["Ada", "1 Main", "Durham"])]


def test_choose_sheet_keeps_the_first_equally_good_header() -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Name", "Address"])
    sheet.append(["Recipient", "Street"])
    sheet.append(["Ada", "1 Main"])

    _worksheet, headers, _roles, data_rows = choose_sheet(workbook, None)

    assert headers[0] == "Name"
    assert data_rows[0] == (2, ["Recipient", "Street"])


def test_choose_sheet_reports_when_headers_are_missing(capsys: pytest.CaptureFixture[str]) -> None:
    workbook = Workbook()
    empty = workbook.active
    empty.title = "Empty"
    junk = workbook.create_sheet("Junk")
    junk.append([f"H{index}" for index in range(1, 14)])

    with pytest.raises(typer.Exit) as caught:
        choose_sheet(workbook, "Junk")

    assert caught.value.exit_code == 1
    message = capsys.readouterr().err
    assert "Could not find name and address columns on 'Junk'." in message
    assert "Empty: (empty)" in message
    assert "H12" in message
    assert "H13" not in message
    assert "Expected headers" in message


def test_content_rows_trim_blanks_and_stop_at_the_limits() -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Name", None, "  "])
    sheet.append([None, None])
    sheet.append([1.0, "Ada"])

    assert _content_rows(sheet) == [(1, ["Name"]), (3, [1.0, "Ada"])]

    sheet.append([None])
    sheet.append([None])
    sheet.append(["Later"])
    with patch.object(excel_source, "BLANK_ROW_LIMIT", 2):
        assert _content_rows(sheet) == [(1, ["Name"]), (3, [1.0, "Ada"])]

    with (
        patch.object(excel_source, "BLANK_ROW_LIMIT", 50),
        patch.object(excel_source, "MAX_CONTENT_ROWS", 1),
    ):
        assert _content_rows(sheet) == [(1, ["Name"])]


def test_labels_from_rows_sorts_people_into_labels_and_skips() -> None:
    alley = person(12, name="Alley", address2="Unit 9")
    rows = [
        person(
            2,
            name="Ada Lovelace",
            address1="1 Main",
            address2="Apt 2",
            city="Durham",
            state="NC",
            zip=27701,
            country="Canada",
            notes="friend",
        ),
        person(
            3,
            first="Grace",
            last="Hopper",
            spouse="Bob",
            address1="2 Navy",
            city="Arlington",
            state="VA",
            zip="22201",
            country="USA",
        ),
        person(4, name="Skip Me", address1="3 Road", city="Town", state="NC", zip="11111", delivery="Hand deliver"),
        person(5, name="No Street", city="Town", state="NC", zip="11111"),
        person(6, notes="note only"),
        person(7, name="Yes Hand", address1="4 Road", city="Town", state="NC", zip="22222", hand=True),
        person(8, name="Phrase", address1="5 Road", city="Town", state="NC", zip="33333", notes="Hand deliver"),
        person(9, csz="Durham, NC 27705"),
        person(
            10,
            name="Not Hand",
            address1="6 Road",
            city="Town",
            state="NC",
            zip="44444",
            delivery="do not hand deliver",
        ),
        (11, ["Shorty", None, None, None, "7 Road"]),
        (alley[0], alley[1] + ["extra"]),
        person(13, name="Both", city="Durham", csz="Durham, NC"),
    ]

    labels, skipped = labels_from_rows(ROLES, rows)

    assert labels == [
        Label(lines=["Ada Lovelace", "1 Main", "Apt 2", "Durham, NC 27701", "Canada"], bold_first=True),
        Label(lines=["Grace and Bob Hopper", "2 Navy", "Arlington, VA 22201"], bold_first=True),
        Label(lines=["Durham, NC 27705"], bold_first=False),
        Label(lines=["Not Hand", "6 Road", "Town, NC 44444"], bold_first=True),
        Label(lines=["Shorty", "7 Road"], bold_first=True),
        Label(lines=["Alley", "Unit 9"], bold_first=True),
    ]
    assert skipped == [
        Skipped(row=4, name="Skip Me", reason="hand deliver"),
        Skipped(row=5, name="No Street", reason="no address"),
        Skipped(row=7, name="Yes Hand", reason="hand deliver"),
        Skipped(row=8, name="Phrase", reason="hand deliver"),
        Skipped(row=13, name="Both", reason="no address"),
    ]


def test_hand_deliver_markers() -> None:
    assert _is_hand_deliver_phrase("Hand deliver")
    assert _is_hand_deliver_phrase(" (Hand-Delivered). ")
    assert _is_hand_deliver_phrase("Hand-delivery")
    assert not _is_hand_deliver_phrase("please hand deliver")

    assert _hand_column_marked("yes")
    assert _hand_column_marked("Hand delivery")
    assert not _hand_column_marked("no")

    assert _delivery_marked("ship by hand deliver")
    assert not _delivery_marked("do not hand deliver")
    assert not _delivery_marked("don't hand-deliver")
    assert not _delivery_marked("mail")

    assert _marked_hand_deliver(["", "Hand deliver"], [None, "notes"], {})
    assert _marked_hand_deliver(["yes"], ["hand"], {})
    assert _marked_hand_deliver(["hand deliver"], ["delivery"], {})
    assert _marked_hand_deliver([""], [None], {"hand": True})
    assert not _marked_hand_deliver(["mail"], ["delivery"], {})
    assert not _marked_hand_deliver([""], [None], {"hand": False})
    assert not _marked_hand_deliver([""], [None], {"hand": "yes"})


def test_has_street_accepts_a_street_or_a_city_state_zip_cell() -> None:
    assert _has_street({"address1": "1 Main"})
    assert _has_street({"address2": "Apt 2"})
    assert _has_street({"csz": "Durham NC"})
    assert not _has_street({"csz": "Durham NC", "city": "Durham"})
    assert not _has_street({"city": "Durham", "state": "NC", "zip": "27701"})
    assert not _has_street({"address1": "   "})
    assert not _has_street({})


def test_empty_person_needs_neither_a_name_nor_an_address() -> None:
    assert _is_empty_person("", {})
    assert _is_empty_person("", {"notes": "hello"})
    assert not _is_empty_person("Ada", {})
    assert not _is_empty_person("", {"city": "Durham"})


@pytest.mark.parametrize(
    ("fields", "expected"),
    [
        ({"name": "The Lovelaces", "first": "Ada"}, "The Lovelaces"),
        ({"name": "  Ada   Lovelace  "}, "Ada Lovelace"),
        ({"first": "Ada", "last": "Lovelace", "spouse": "Bob"}, "Ada and Bob Lovelace"),
        ({"first": "Ada", "last": "Lovelace", "spouse": "Bob Smith"}, "Ada Lovelace and Bob Smith"),
        ({"first": "Ada", "last": "Lovelace"}, "Ada Lovelace"),
        ({"first": "Ada", "spouse": "Bob"}, "Ada and Bob"),
        ({"last": "Lovelace"}, "Lovelace"),
        ({"spouse": "Bob"}, "Bob"),
        ({}, ""),
    ],
)
def test_compose_name(fields: dict[str, str], expected: str) -> None:
    assert _compose_name(fields) == expected


def test_label_lines_drop_blanks_duplicates_and_domestic_countries() -> None:
    lines, bold = _label_lines(
        "Ada",
        {"address1": "1 Main\n\n1 Main", "address2": "Apt 2", "country": "U.S.A."},
    )
    assert bold is True
    assert lines == ["Ada", "1 Main", "Apt 2"]

    repeated, bold_first = _label_lines(
        "",
        {
            "address1": "Durham, NC 27701",
            "city": "Durham",
            "state": "NC",
            "zip": "27701",
            "country": "Canada",
        },
    )
    assert bold_first is False
    assert repeated == ["Durham, NC 27701", "Canada"]
    assert _label_lines("Ada", {"address1": "Canada", "country": "Canada"})[0] == ["Ada", "Canada"]


@pytest.mark.parametrize("country", ["US", "USA", "U.S.", "U.S.A.", "United States", "united states of america"])
def test_label_lines_omit_united_states(country: str) -> None:
    lines, bold = _label_lines("Ada", {"address1": "1 Main", "country": country})

    assert bold is True
    assert lines == ["Ada", "1 Main"]


def test_city_line_formats_place_and_postal_code() -> None:
    assert _city_line({"csz": "Durham, NC 27701"}) == "Durham, NC 27701"
    assert _city_line({"city": "Durham", "state": "nc", "zip": 27701}) == "Durham, NC 27701"
    assert _city_line({"city": "Durham", "state": "NC"}) == "Durham, NC"
    assert _city_line({"city": "Durham", "zip": "27701"}) == "Durham 27701"
    assert _city_line({"state": "NC", "zip": "27701"}) == "NC 27701"
    assert _city_line({"zip": 27701}) == "27701"
    assert _city_line({"city": "Durham"}) == "Durham"
    assert _city_line({"state": "NC"}) == "NC"
    assert _city_line({"city": "Durham", "csz": "Ignored"}) == "Durham"
    assert _city_line({}) == ""


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("nc", "NC"),
        ("n.c.", "NC"),
        ("A.B", "AB"),
        ("  ny ", "NY"),
        ("North Carolina", "North Carolina"),
        ("NYC", "NYC"),
        ("N.C.X", "N.C.X"),
        ("", ""),
    ],
)
def test_format_state(text: str, expected: str) -> None:
    assert _format_state(text) == expected


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (None, ""),
        (True, ""),
        (False, ""),
        (27701.0, "27701"),
        (2170.0, "02170"),
        (123456789.0, "12345-6789"),
        (123456789, "12345-6789"),
        (123456, "123456"),
        (1234567890, "1234567890"),
        (-501, "00501"),
        (0, "00000"),
        (27701.5, "27701.5"),
        ("27701.0", "27701"),
        ("501", "00501"),
        ("02170", "02170"),
        ("27701-1234", "27701-1234"),
        ("ABC", "ABC"),
    ],
)
def test_format_zip(value: object, expected: str) -> None:
    assert _format_zip(value) == expected


def test_assign_roles_keeps_the_first_match_and_a_second_street() -> None:
    assert assign_roles(["address", "address 2"]) == ["address1", "address2"]
    assert assign_roles(["address", "street", "home address"]) == ["address1", "address2", None]
    headers = [
        normalize_header(value)
        for value in ["Name", "Street", "Home Address", "City", "City", "Notes", "Favorite Color"]
    ]
    assert assign_roles(headers) == ["name", "address1", "address2", "city", None, "notes", None]


def test_score_roles_requires_a_name_and_a_place() -> None:
    assert score_roles(["city", "state"]) == 0
    assert score_roles(["name", "notes"]) == 0
    assert score_roles(["address"]) == 0
    assert score_roles(["first", "csz"]) == 2
    assert score_roles(["name", "address1", "notes"]) == 3


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("First_Name", "first name"),
        ("Home-City", "home city"),
        ("Zip/Code", "zip code"),
        ("Name!", "name"),
        ("  State   Province ", "state province"),
        (None, ""),
        (True, "yes"),
    ],
)
def test_normalize_header(value: object, expected: str) -> None:
    assert normalize_header(value) == expected


def test_clean_collapses_spaces_and_blank_detects_empty_cells() -> None:
    assert _clean("  a \t  b ") == "a b"
    assert _blank(None)
    assert _blank("")
    assert _blank("  ")
    assert _blank(0.0) is False
    assert _blank(0) is False
    assert _blank(False) is False
    assert _blank("x") is False
