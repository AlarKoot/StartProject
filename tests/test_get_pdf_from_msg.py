from email.message import EmailMessage
from io import BytesIO
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from zipfile import ZipFile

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
                patch.object(
                    get_pdf_from_msg,
                    "load_settings",
                    return_value={
                        "save_message_path": "__",
                        "save_attachments_path": r"__\__ original files",
                        "download_file_types": [".pdf"],
                        "extract_archives": False,
                    },
                ),
            ):
                with patch.object(
                    get_pdf_from_msg,
                    "save_network_files",
                    return_value=[],
                ) as save_network_files:
                    get_pdf_from_msg.process(message_path, dry_run=True)

            save_network_files.assert_called_once_with(
                network_path,
                message_directory / "__" / "__ original files",
                True,
                [".pdf"],
            )

    def test_process_eml_saves_attachments_downloads_and_archive_contents(
        self,
    ) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            project_directory = Path(temporary_directory) / "project"
            message_directory = project_directory / "__"
            message_directory.mkdir(parents=True)
            message_path = message_directory / "order.eml"

            archive_contents = BytesIO()
            with ZipFile(archive_contents, "w") as archive:
                archive.writestr("source/order.pdf", b"pdf in archive")
                archive.writestr("ignored.txt", b"not allowed")

            email = EmailMessage()
            email.set_content("Please download https://example.test/remote.pdf")
            email.add_attachment(
                archive_contents.getvalue(),
                maintype="application",
                subtype="zip",
                filename="design.zip",
            )
            message_path.write_bytes(email.as_bytes())

            def download_links(
                links: list[str],
                output_directory: Path,
                file_types: list[str],
                dry_run: bool,
            ) -> tuple[int, list[Path]]:
                self.assertEqual(links, ["https://example.test/remote.pdf"])
                self.assertEqual(file_types, [".pdf", ".zip"])
                self.assertFalse(dry_run)
                output_directory.mkdir(parents=True, exist_ok=True)
                downloaded = output_directory / "remote.pdf"
                downloaded.write_bytes(b"downloaded pdf")
                return 0, [downloaded]

            with (
                patch.object(
                    get_pdf_from_msg,
                    "load_settings",
                    return_value={
                        "save_message_path": "__",
                        "save_attachments_path": "downloads",
                        "download_file_types": [".pdf", ".zip"],
                        "extract_archives": True,
                    },
                ),
                patch.object(
                    get_pdf_from_msg,
                    "download_links",
                    side_effect=download_links,
                ),
            ):
                result = get_pdf_from_msg.process(message_path, dry_run=False)

            output_directory = project_directory / "downloads"
            self.assertEqual(result, 0)
            self.assertEqual(
                (output_directory / "design.zip").read_bytes(),
                archive_contents.getvalue(),
            )
            self.assertEqual(
                (output_directory / "remote.pdf").read_bytes(),
                b"downloaded pdf",
            )
            self.assertEqual(
                (output_directory / "order.pdf").read_bytes(),
                b"pdf in archive",
            )
            self.assertFalse((output_directory / "ignored.txt").exists())


if __name__ == "__main__":
    unittest.main()
