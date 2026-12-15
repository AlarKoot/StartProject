import json
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pytest
from openpyxl import Workbook

from start_project import get_pdf_for_eskaro, get_pdf_from_msg
from start_project.quantity import load_quantity_settings, parse_integer_quantity


def test_message_quantities_with_grouping_and_unit_variants() -> None:
    patterns = get_pdf_from_msg.load_quantity_patterns(
        get_pdf_from_msg.QUANTITY_SETTINGS_FILE
    )
    body = "\n".join(
        [
            "1,000 PCS Artwork",
            "Other artwork: 20 000 kMPL",
            "2 x 250 tki Labels",
            "25 шт Cyrillic",
            "40 pc Singular",
            "1,000,000 kpl Million",
            "Invalid decimal: 1,5 tk",
            "Invalid decimal: 1.5 tk",
            "Invalid grouping: 1,23 tk",
        ]
    )

    orders = get_pdf_from_msg.parse_order_lines(body, patterns)
    assert [(order.quantity, order.names[0]) for order in orders] == [
        (1000, "Artwork"),
        (20000, "Other artwork"),
        (250, "Labels"),
        (25, "Cyrillic"),
        (40, "Singular"),
        (1000000, "Million"),
    ]
    assert get_pdf_from_msg.base_pdf_stem(Path("artwork-1,000 PCS.pdf"), patterns) == "artwork"
    assert get_pdf_from_msg.base_pdf_stem(Path("artwork_2x500tk.pdf"), patterns) == "artwork"
    assert get_pdf_from_msg.base_pdf_stem(Path("artwork-1,5tk.pdf"), patterns) == "artwork-1,5tk"


def test_custom_quantity_regex_is_used(tmp_path: Path) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "quantity_destination": "tk",
                "quantity_source": r"(?P<quantity>\d+)\s*(?:boxes|tk)\b",
            }
        ),
        encoding="utf-8",
    )
    patterns = get_pdf_from_msg.load_quantity_patterns(settings_path)
    orders = get_pdf_from_msg.parse_order_lines("50 BOXES Artwork", patterns)
    assert [(order.quantity, order.names[0]) for order in orders] == [(50, "Artwork")]
    assert get_pdf_from_msg.parse_order_lines("50 pcs Artwork", patterns) == []
    _, source = load_quantity_settings(settings_path)
    with patch.object(get_pdf_for_eskaro, "QUANTITY_SOURCE", source):
        assert get_pdf_for_eskaro.normalize_quantity("50 BOXES", "12345") == "50tk"
        with pytest.raises(ValueError, match="quantity"):
            get_pdf_for_eskaro.normalize_quantity("50 pcs", "12345")


@pytest.mark.parametrize("source", ["(", r"\d+\s*pcs", r"(?i)(?P<quantity>\d+)tk", []])
def test_invalid_quantity_regex_is_reported(tmp_path: Path, source: object) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps({"quantity_destination": "tk", "quantity_source": source}),
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="quantity_source"):
        get_pdf_from_msg.load_quantity_patterns(settings_path)


def test_missing_numeric_capture_is_reported(tmp_path: Path) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "quantity_destination": "tk",
                "quantity_source": r"(?P<quantity>\d+)?\s*tk\b",
            }
        ),
        encoding="utf-8",
    )
    patterns = get_pdf_from_msg.load_quantity_patterns(settings_path)
    with pytest.raises(ValueError, match="quantity"):
        get_pdf_from_msg.parse_order_lines("tk artwork", patterns)


@pytest.mark.parametrize("value", ["0", "00", "0,000", "0 000", "-10", "1.5"])
def test_non_positive_and_fractional_quantities_are_rejected(value: str) -> None:
    with pytest.raises(ValueError, match="quantity"):
        parse_integer_quantity(value)
    with pytest.raises(ValueError, match="quantity"):
        get_pdf_for_eskaro.normalize_quantity(value, "12345")


def test_zero_quantity_in_message_is_rejected() -> None:
    patterns = get_pdf_from_msg.load_quantity_patterns(
        get_pdf_from_msg.QUANTITY_SETTINGS_FILE
    )
    with pytest.raises(ValueError, match="quantity"):
        get_pdf_from_msg.parse_order_lines("0 tk artwork", patterns)


def test_positive_quantity_with_leading_zeros() -> None:
    assert parse_integer_quantity("0001") == 1
    assert parse_integer_quantity("٠٠٠١") == 1


def test_hyphen_before_quantity_remains_a_separator() -> None:
    patterns = get_pdf_from_msg.load_quantity_patterns(
        get_pdf_from_msg.QUANTITY_SETTINGS_FILE
    )
    orders = get_pdf_from_msg.parse_order_lines("artwork -100 tk", patterns)
    assert [(order.quantity, order.names[0]) for order in orders] == [(100, "artwork")]


def test_eskaro_reads_grouped_quantities_and_rejects_fractions(tmp_path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.append(["Product ID", "Quantity"])
    sheet.append(["12345", "1,000 pcs"])
    sheet.append(["23456", "20 000"])
    workbook_path = tmp_path / "order.xlsx"
    workbook.save(workbook_path)
    workbook.close()
    assert get_pdf_for_eskaro.read_quantities(str(workbook_path)) == {
        "12345": "1000tk",
        "23456": "20000tk",
    }

    message = SimpleNamespace(
        body="12345 Artwork\n1 000 ШТ\n23456 Other\n500 PC\n34567 Third\n1,5 tk",
        close=lambda: None,
    )
    with patch("extract_msg.Message", return_value=message):
        _, quantities = get_pdf_for_eskaro.read_msg_order_data("order.msg")
    assert quantities == {"12345": "1000tk", "23456": "500tk"}

    for value in ("1,5", "1.5", "1,23tk"):
        with pytest.raises(ValueError, match="quantity"):
            get_pdf_for_eskaro.normalize_quantity(value, "12345")

    for invalid in (0, -1, 1.5):
        workbook = Workbook()
        sheet = workbook.active
        assert sheet is not None
        sheet.append(["Product ID", "Quantity"])
        sheet.append(["12345", invalid])
        workbook.save(workbook_path)
        workbook.close()
        with pytest.raises(ValueError, match="quantity"):
            get_pdf_for_eskaro.read_quantities(str(workbook_path))

    message.body = "12345 Artwork\n0 tk"
    with patch("extract_msg.Message", return_value=message):
        with pytest.raises(ValueError, match="quantity"):
            get_pdf_for_eskaro.read_msg_order_data("order.msg")


@pytest.mark.parametrize("quantity", [0, -1, 1.5])
def test_message_workbook_rejects_non_positive_or_fractional_quantities(
    tmp_path: Path, quantity: float
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.append(["Item", "Product Description", "Quantity"])
    sheet.append(["12345", "Artwork", quantity])
    workbook_path = tmp_path / "order.xlsx"
    workbook.save(workbook_path)
    workbook.close()
    with pytest.raises(ValueError, match="quantity"):
        get_pdf_from_msg.parse_workbook_order_lines(workbook_path)


def test_grouped_message_quantity_is_used_in_filename(tmp_path: Path) -> None:
    output = tmp_path / "output"
    message = SimpleNamespace(
        subject="Order", body="1,000 pcs artwork", close=lambda: None
    )

    def save_attachments(
        message: object, directory: Path, dry_run: bool
    ) -> tuple[list[Path], dict[Path, bytes]]:
        path = directory / "artwork.pdf"
        path.write_bytes(b"pdf content")
        return [path], {}

    with (
        patch.object(
            get_pdf_from_msg,
            "load_settings",
            return_value={
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            },
        ),
        patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
        patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
        patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=tmp_path),
        patch.object(get_pdf_from_msg, "check_saved_files"),
    ):
        assert get_pdf_from_msg.process(tmp_path / "order.msg", False, output) == 0
    assert (output / "artwork-1000tk.pdf").is_file()


@pytest.mark.parametrize(
    ("edited", "expected_filename"),
    [("300 pcs artwork", "artwork-300tk.pdf"), ("", "artwork.pdf")],
)
def test_edited_message_is_only_quantity_source(
    tmp_path: Path, edited: str, expected_filename: str,
) -> None:
    output = tmp_path / "output"
    edited_path = tmp_path / "order_edited.txt"
    edited_path.write_text(edited, encoding="utf-8")
    original_body = "100 pcs artwork\nhttps://example.test/old.pdf"
    message = SimpleNamespace(subject="Order", body=original_body, close=lambda: None)

    def save_attachments(
        message: object, directory: Path, dry_run: bool
    ) -> tuple[list[Path], dict[Path, bytes]]:
        pdf = directory / "artwork.pdf"
        workbook = directory / "order.xlsx"
        pdf.write_bytes(b"pdf")
        workbook.write_bytes(b"workbook")
        return [pdf, workbook], {}

    with (
        patch.object(get_pdf_from_msg, "load_settings", return_value={
            "save_attachment_types": [".pdf"],
            "extract_saved_archives": False,
        }),
        patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
        patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
        patch.object(get_pdf_from_msg, "download_links", return_value=(0, [])) as download,
        patch.object(get_pdf_from_msg, "parse_workbook_order_lines") as workbook_parse,
        patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=tmp_path),
        patch.object(get_pdf_from_msg, "check_saved_files"),
    ):
        assert get_pdf_from_msg.process(
            tmp_path / "order.msg", False, output, quantity_text_path=edited_path,
        ) == 0

    assert (output / expected_filename).exists()
    workbook_parse.assert_not_called()
    assert "https://example.test/old.pdf" in download.call_args.args[0]


def test_missing_edited_message_stops_processing(tmp_path: Path) -> None:
    with (
        patch.object(get_pdf_from_msg, "load_settings", return_value={}),
        patch.object(get_pdf_from_msg, "message_data_output_directory", return_value=tmp_path),
        patch.object(get_pdf_from_msg, "_process_message") as process,
        pytest.raises(ValueError, match="Could not read edited message"),
    ):
        get_pdf_from_msg.process(
            tmp_path / "order.msg", False, tmp_path,
            quantity_text_path=tmp_path / "missing.txt",
        )
    process.assert_not_called()


def test_eskaro_uses_edited_quantities_with_original_product_codes(tmp_path: Path) -> None:
    order = tmp_path / "order.msg"
    order.touch()
    edited = tmp_path / "order_edited.txt"
    edited.write_text("12345 Artwork\n300 tk\n", encoding="utf-8")
    original = "12345 Artwork\n100 tk\n12345 Artwork\n200 tk\n23456 Other\n500 tk"
    calls: list[tuple[str, dict[str, str]]] = []

    def download(
        code: str, *, order_file: str, output_dir: str,
        quantities: dict[str, str], order_line: str,
    ) -> tuple[bool, None]:
        calls.append((code, quantities.copy()))
        return True, None

    with (
        patch.object(get_pdf_for_eskaro, "read_msg_body", return_value=original),
        patch.object(get_pdf_for_eskaro, "download_file_by_code", side_effect=download),
        patch.object(get_pdf_for_eskaro, "update_order_dimensions"),
    ):
        assert get_pdf_for_eskaro.download_files_from_list(
            str(order), str(tmp_path / "output"), quantity_text_path=str(edited),
        )
    assert calls == [
        ("12345", {"12345": "300tk"}),
        ("12345", {"12345": "300tk"}),
        ("23456", {"12345": "300tk"}),
    ]


@pytest.mark.parametrize("filename", ["artwork.pdf", "Kokku.pdf"])
@pytest.mark.parametrize("skip", [False, True])
def test_total_only_quantity_requires_selection(
    tmp_path: Path, filename: str, skip: bool
) -> None:
    output = tmp_path / "output"
    archive = tmp_path / "archive"
    archive.mkdir()
    message = SimpleNamespace(
        subject="Order", body="248x110mm\n\nKokku - 2000tki", close=lambda: None
    )
    selections: list[tuple[str, list[tuple[int, str]]]] = []

    def save_attachments(
        message: object, directory: Path, dry_run: bool
    ) -> tuple[list[Path], dict[Path, bytes]]:
        path = directory / filename
        path.write_bytes(b"pdf content")
        return [path], {}

    def select(
        pdf: Path,
        unmatched: dict[int, tuple[get_pdf_from_msg.OrderLine, str]],
        patterns: get_pdf_from_msg.QuantityPatterns,
    ) -> get_pdf_from_msg.OrderSelection:
        selections.append(
            (pdf.name, [(order.quantity, name) for order, name in unmatched.values()])
        )
        return "skip" if skip else next(iter(unmatched))

    with (
        patch.object(
            get_pdf_from_msg,
            "load_settings",
            return_value={
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            },
        ),
        patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
        patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
        patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive),
    ):
        assert get_pdf_from_msg.process(
            tmp_path / "order.msg", False, output, order_selector=select
        ) == 0

    assert selections == [(filename, [(2000, "Kokku")])]
    files = list(output.glob("*.pdf"))
    assert len(files) == 1
    quantity_suffix = "" if skip else "-2000tk"
    assert files[0].name.startswith(f"{Path(filename).stem}{quantity_suffix} ")
    assert files[0].read_bytes() == b"pdf content"


def test_total_is_not_counted_with_product_quantity() -> None:
    patterns = get_pdf_from_msg.load_quantity_patterns(
        get_pdf_from_msg.QUANTITY_SETTINGS_FILE
    )
    orders = get_pdf_from_msg.parse_order_lines(
        "2000 tki Artwork\nKokku - 2000tki", patterns
    )
    assert [(order.quantity, order.names[0]) for order in orders] == [(2000, "Artwork")]


def test_standalone_quantities_and_total_are_offered_for_manual_selection(
    tmp_path: Path,
) -> None:
    output = tmp_path / "output"
    message = SimpleNamespace(
        subject="Order",
        body=(
            "Pachki po 200 tk\n\n"
            "1) 45070500582\n\n230x150mm\n\n800 tk\n\n"
            "2) 45070500877\n\n269x116mm\n\n1100 tk\n\n"
            "Kokku - 1900tk"
        ),
        close=lambda: None,
    )
    prompts: list[tuple[str, list[tuple[int, str]]]] = []

    def save_attachments(
        message: object, directory: Path, dry_run: bool
    ) -> tuple[list[Path], dict[Path, bytes]]:
        paths = [directory / "45070500582.pdf", directory / "45070500877.pdf"]
        for path in paths:
            path.write_bytes(b"pdf content")
        return paths, {}

    def select(
        pdf: Path,
        unmatched: dict[int, tuple[get_pdf_from_msg.OrderLine, str]],
        patterns: get_pdf_from_msg.QuantityPatterns,
    ) -> get_pdf_from_msg.OrderSelection:
        prompts.append(
            (pdf.name, [(order.quantity, name) for order, name in unmatched.values()])
        )
        wanted = 800 if pdf.name == "45070500582.pdf" else 1100
        return next(key for key, (order, _) in unmatched.items() if order.quantity == wanted)

    with (
        patch.object(
            get_pdf_from_msg,
            "load_settings",
            return_value={
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            },
        ),
        patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
        patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
        patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=tmp_path),
        patch.object(get_pdf_from_msg, "check_saved_files"),
    ):
        assert get_pdf_from_msg.process(
            tmp_path / "order.msg", False, output, order_selector=select
        ) == 0

    assert [name for name, _ in prompts] == ["45070500582.pdf", "45070500877.pdf"]
    assert [quantity for quantity, _ in prompts[0][1]] == [200, 800, 1100, 1900]
    assert [quantity for quantity, _ in prompts[1][1]] == [200, 1100, 1900]
    assert (output / "45070500582-800tk.pdf").is_file()
    assert (output / "45070500877-1100tk.pdf").is_file()


def test_standalone_quantity_is_never_automatically_assigned(tmp_path: Path) -> None:
    output = tmp_path / "output"
    message = SimpleNamespace(subject="Order", body="800 tk", close=lambda: None)
    selections: list[int] = []

    def save_attachments(
        message: object, directory: Path, dry_run: bool
    ) -> tuple[list[Path], dict[Path, bytes]]:
        path = directory / "message line 1.pdf"
        path.write_bytes(b"pdf content")
        return [path], {}

    def select(
        pdf: Path,
        unmatched: dict[int, tuple[get_pdf_from_msg.OrderLine, str]],
        patterns: get_pdf_from_msg.QuantityPatterns,
    ) -> get_pdf_from_msg.OrderSelection:
        row_id = next(iter(unmatched))
        selections.append(unmatched[row_id][0].quantity)
        return "skip"

    with (
        patch.object(
            get_pdf_from_msg,
            "load_settings",
            return_value={
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            },
        ),
        patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
        patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
        patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=tmp_path),
        patch.object(get_pdf_from_msg, "check_saved_files"),
    ):
        assert get_pdf_from_msg.process(
            tmp_path / "order.msg", False, output, order_selector=select
        ) == 0

    assert selections == [800]
    assert (output / "message line 1.pdf").is_file()


def test_workbook_quantities_take_precedence_over_message_total(tmp_path: Path) -> None:
    output = tmp_path / "output"
    message = SimpleNamespace(
        subject="Order", body="Kokku - 2000tki", close=lambda: None
    )

    def save_attachments(
        message: object, directory: Path, dry_run: bool
    ) -> tuple[list[Path], dict[Path, bytes]]:
        pdf = directory / "12345 artwork.pdf"
        pdf.write_bytes(b"pdf content")
        workbook = directory / "order.xlsx"
        book = Workbook()
        sheet = book.active
        assert sheet is not None
        sheet.append(["Item", "Product Description", "Quantity"])
        sheet.append(["12345", "artwork", 500])
        book.save(workbook)
        book.close()
        return [pdf, workbook], {}

    with (
        patch.object(
            get_pdf_from_msg,
            "load_settings",
            return_value={
                "save_attachment_types": [".pdf", ".xlsx"],
                "extract_saved_archives": False,
            },
        ),
        patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
        patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
        patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=tmp_path),
        patch.object(get_pdf_from_msg, "check_saved_files"),
    ):
        assert get_pdf_from_msg.process(tmp_path / "order.msg", False, output) == 0

    assert (output / "12345 artwork-500tk.pdf").is_file()
