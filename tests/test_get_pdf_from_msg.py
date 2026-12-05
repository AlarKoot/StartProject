import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from start_project import get_pdf_from_msg


class FuzzyMatchTests(unittest.TestCase):
    def setUp(self) -> None:
        self.patterns = get_pdf_from_msg.load_quantity_patterns(
            get_pdf_from_msg.QUANTITY_SETTINGS_FILE
        )

    def test_find_pdf_uses_unique_high_confidence_fuzzy_match(self) -> None:
        expected = Path("All Glue G0l 20ml 32x40mm.pdf")

        match = get_pdf_from_msg.find_pdf(
            "All Glue G01 20ml 32x40mm",
            [
                expected,
                Path("Blue Grease L90 400g.pdf"),
            ],
            self.patterns,
        )

        self.assertEqual(match, expected)

    def test_find_pdf_leaves_near_tied_matches_unresolved(self) -> None:
        match = get_pdf_from_msg.find_pdf(
            "All Glue G0 20ml 32x40mm",
            [
                Path("All Glue G01 20ml 32x40mm.pdf"),
                Path("All Glue G02 20ml 32x40mm.pdf"),
            ],
            self.patterns,
        )

        self.assertIsNone(match)

    def test_possible_order_matches_marks_fuzzy_suggestion(self) -> None:
        order = get_pdf_from_msg.OrderLine(
            quantity=100,
            names=("Food Multi Oil L94 400ml",),
            line_number=1,
        )

        matches = get_pdf_from_msg.possible_order_matches(
            Path("Food Multi Oi L94 400ml.pdf"),
            {0: (order, order.names[0])},
            self.patterns,
        )

        self.assertEqual(matches, {0})


class NetworkPathTests(unittest.TestCase):
    def test_extracts_path_with_spaces_around_outlook_file_link(self) -> None:
        body = (
            r"\\10.0.0.10\too\Kliendid\NB "
            r"<file://10.0.0.10/too/Kliendid/NB>  Quality\1263373"
        )

        self.assertEqual(
            get_pdf_from_msg.network_paths_from_body(body),
            [Path(r"\\10.0.0.10\too\Kliendid\NB Quality\1263373")],
        )

    def test_retrieves_network_pdfs_even_with_pdf_attachment(self) -> None:
        body = (
            r"\\10.0.0.10\too\Kliendid\NB "
            r"<file://10.0.0.10/too/Kliendid/NB>  Quality\1263373"
        )
        with tempfile.TemporaryDirectory() as temporary_directory:
            message_directory = Path(temporary_directory)
            message_path = message_directory / "order.msg"
            network_path = Path(r"\\10.0.0.10\too\Kliendid\NB Quality\1263373")
            message = SimpleNamespace(
                subject="Order",
                body=body,
                close=lambda: None,
            )
            with (
                patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
                patch.object(
                    get_pdf_from_msg,
                    "save_attachments",
                    return_value=([message_directory / "order.pdf"], {}),
                ),
                patch.object(get_pdf_from_msg, "create_network_shortcut"),
            ):
                with patch.object(
                    get_pdf_from_msg,
                    "save_network_pdfs",
                    return_value=[],
                ) as save_network_pdfs:
                    get_pdf_from_msg.process(message_path, dry_run=True)

            save_network_pdfs.assert_called_once_with(
                network_path,
                message_directory,
                True,
            )


if __name__ == "__main__":
    unittest.main()
