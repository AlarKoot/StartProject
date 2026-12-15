from email.message import EmailMessage
from io import BytesIO, StringIO
import json
import subprocess
import sys
import tempfile
import unittest
import zlib
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from zipfile import ZipFile

from start_project import get_pdf_for_eskaro, get_pdf_from_msg
from start_project.files.get_pdf_hash import CRC32Computer, check_saved_files
from start_project.start_project import load_settings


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

    def test_quantity_prompt_can_skip_even_without_order_rows(self) -> None:
        for answer in ("", "s", "skip"):
            with self.subTest(answer=answer):
                result = get_pdf_from_msg.choose_order_for_pdf(
                    Path("information.pdf"), {},
                    prompt=lambda _: answer, patterns=self.patterns,
                )
                self.assertEqual(result, "skip")

    def test_quantity_prompt_eof_is_not_an_explicit_skip(self) -> None:
        def disconnected(_: str) -> str:
            raise EOFError

        unmatched = {0: (get_pdf_from_msg.OrderLine(100, ("artwork",), 1), "artwork")}
        self.assertIsNone(
            get_pdf_from_msg.choose_order_for_pdf(
                Path("information.pdf"), unmatched, prompt=disconnected, patterns=self.patterns
            )
        )


class NetworkPathTests(unittest.TestCase):
    @unittest.skipUnless(sys.platform == "win32", "Windows shortcut support is required")
    def test_create_network_shortcut_preserves_unicode_target(self) -> None:
        target = Path(r"\\server\share\Töösse")
        with tempfile.TemporaryDirectory() as temporary_directory:
            shortcut = get_pdf_from_msg.create_network_shortcut(
                target, Path(temporary_directory), "order", 1, False
            )

            self.assertIn(str(target).encode("utf-16le"), shortcut.read_bytes())

    def test_download_provider_legacy_entry_points(self) -> None:
        package_root = Path(get_pdf_from_msg.__file__).resolve().parent
        for provider in ("dropbox", "google_drive", "one_drive", "we_transfer"):
            module = f"get_pdf_from_{provider}"
            for command in (
                [sys.executable, "-m", f"start_project.{module}", "--help"],
                [sys.executable, str(package_root / f"{module}.py"), "--help"],
            ):
                with self.subTest(command=command):
                    result = subprocess.run(
                        command, capture_output=True, text=True, check=False
                    )
                    self.assertEqual(result.returncode, 0, result.stderr)
                    self.assertIn("--output-dir", result.stdout)

    def test_download_providers_run_from_reorganized_package(self) -> None:
        links = [
            "https://wetransfer.com/downloads/abc/def/ghi",
            "https://drive.google.com/file/d/example/view",
            "https://www.dropbox.com/s/example/artwork.pdf",
            "https://1drv.ms/u/s!example",
        ]
        with tempfile.TemporaryDirectory() as temporary_directory:
            result, files = get_pdf_from_msg.download_links(
                links, Path(temporary_directory), [".pdf"], dry_run=True
            )
            self.assertEqual(result, 0)
            self.assertEqual(files, [])

    def test_renamed_settings_control_link_types_and_archive_extraction(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            settings_path = root / "settings.json"
            settings_path.write_text(
                json.dumps(
                    {
                        "template_folder": str(root),
                        "working_folder": str(root),
                        "save_message_path": "messages",
                        "save_attachments_path": "downloads",
                        "save_attachment_types": [".png", ".zip"],
                        "extract_saved_archives": False,
                    }
                ),
                encoding="utf-8",
            )
            message_path = root / "order.eml"
            email = EmailMessage()
            email.set_content("https://example.test/a.png https://example.test/b.pdf")
            email.add_attachment(
                b"zip data", maintype="application", subtype="zip", filename="design.zip"
            )
            message_path.write_bytes(email.as_bytes())

            with (
                patch.object(
                    get_pdf_from_msg, "load_settings", return_value=load_settings(settings_path)
                ),
                patch.object(
                    get_pdf_from_msg, "download_links", return_value=(0, [])
                ) as download_links,
                patch.object(get_pdf_from_msg, "extract_archives") as extract_archives,
                patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=root),
                patch.object(get_pdf_from_msg, "check_saved_files"),
            ):
                result = get_pdf_from_msg.process(message_path, dry_run=False)

            self.assertEqual(result, 0)
            self.assertEqual(download_links.call_args.args[0], ["https://example.test/a.png"])
            self.assertEqual(download_links.call_args.args[2], [".png", ".zip"])
            extract_archives.assert_not_called()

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
                        "save_attachment_types": [".pdf"],
                        "extract_saved_archives": False,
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
                        "save_attachment_types": [".pdf", ".zip"],
                        "extract_saved_archives": True,
                    },
                ),
                patch.object(
                    get_pdf_from_msg,
                    "download_links",
                    side_effect=download_links,
                ),
                patch.object(
                    get_pdf_from_msg,
                    "read_existing_files_path",
                    return_value=project_directory,
                ),
                patch.object(get_pdf_from_msg, "check_saved_files"),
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


class ArchiveMatchingTests(unittest.TestCase):
    def test_unmatched_files_are_renamed_with_crc_without_overwriting(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            archive = root / "archive"
            output.mkdir()
            archive.mkdir()
            saved = output / "artwork.pdf"
            saved.write_bytes(b"artwork")
            crc = f"{zlib.crc32(b'artwork'):08X}"
            collision = output / f"artwork {crc}.pdf"
            collision.write_bytes(b"pre-existing")
            already_named = output / f"already {crc}.pdf"
            already_named.write_bytes(b"artwork")

            check_saved_files([saved, already_named], output, archive)

            self.assertFalse(saved.exists())
            self.assertEqual((output / f"artwork {crc} (2).pdf").read_bytes(), b"artwork")
            self.assertEqual(collision.read_bytes(), b"pre-existing")
            self.assertEqual(already_named.read_bytes(), b"artwork")

    def test_non_eskaro_attachment_without_archive_match_receives_crc(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            archive = root / "archive"
            archive.mkdir()
            message = SimpleNamespace(subject="Order", body="", close=lambda: None)
            settings: dict[str, object] = {
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            }

            def save_attachments(
                message: object, directory: Path, dry_run: bool
            ) -> tuple[list[Path], dict[Path, bytes]]:
                path = directory / "artwork.pdf"
                path.write_bytes(b"artwork")
                return [path], {}

            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive),
                patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
                patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
            ):
                self.assertEqual(get_pdf_from_msg.process(root / "order.msg", False, output), 0)

            crc = f"{zlib.crc32(b'artwork'):08X}"
            self.assertEqual((output / f"artwork {crc}.pdf").read_bytes(), b"artwork")

    def test_no_saved_files_reports_that_crc_was_not_checked(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            message_path = root / "order.eml"
            message = EmailMessage()
            message.set_content("No attachments")
            message_path.write_bytes(message.as_bytes())
            settings: dict[str, object] = {
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            }
            output = StringIO()
            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "read_existing_files_path") as archive,
                patch("sys.stdout", output),
            ):
                self.assertEqual(get_pdf_from_msg.process(message_path, False, root / "output"), 0)
            archive.assert_not_called()
            self.assertIn("CRC32: no saved files to check.", output.getvalue())

    def test_skipped_file_has_no_quantity_and_is_not_prompted_again(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            archive = root / "archive"
            archive.mkdir()
            message = SimpleNamespace(
                subject="Order", body="100tk first\n200tk second", close=lambda: None
            )
            settings: dict[str, object] = {
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            }

            def save_attachments(
                message: object, directory: Path, dry_run: bool
            ) -> tuple[list[Path], dict[Path, bytes]]:
                files = [directory / "a-info.pdf", directory / "z-design.pdf"]
                for path in files:
                    path.write_bytes(path.name.encode())
                return files, {}

            prompted: list[str] = []

            def select(
                pdf: Path,
                unmatched: dict[int, tuple[get_pdf_from_msg.OrderLine, str]],
                patterns: get_pdf_from_msg.QuantityPatterns,
            ) -> get_pdf_from_msg.OrderSelection:
                prompted.append(pdf.name)
                return "skip" if pdf.name == "a-info.pdf" else next(iter(unmatched))

            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive),
                patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
                patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
                patch.object(get_pdf_from_msg, "check_saved_files", wraps=check_saved_files) as crc,
            ):
                result = get_pdf_from_msg.process(
                    root / "order.msg", False, output, order_selector=select
                )

            self.assertEqual(result, 0)
            self.assertEqual(prompted, ["a-info.pdf", "z-design.pdf"])
            info_crc = f"{zlib.crc32(b'a-info.pdf'):08X}"
            design_crc = f"{zlib.crc32(b'z-design.pdf'):08X}"
            self.assertTrue((output / f"a-info {info_crc}.pdf").is_file())
            self.assertTrue((output / f"z-design-100tk {design_crc}.pdf").is_file())
            self.assertFalse((root / "order_error.txt").exists())
            self.assertEqual(len(crc.call_args.args[0]), 2)

    def test_eml_checks_only_new_attachments_downloads_and_extracted_files(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            output.mkdir()
            archive = root / "archive" / "nested"
            archive.mkdir(parents=True)
            existing = output / "existing.png"
            existing.write_bytes(b"attachment")

            for content, name in (
                (b"attachment", "attachment"),
                (b"download", "download"),
                (b"extracted", "extracted"),
            ):
                crc = f"{zlib.crc32(content):08X}"
                (archive / f"{name} {crc}.ai").write_bytes(content)

            archive_contents = BytesIO()
            with ZipFile(archive_contents, "w") as archive_file:
                archive_file.writestr("nested/image.png", b"extracted")
            email = EmailMessage()
            email.set_content("https://example.test/remote.png")
            email.add_attachment(
                b"attachment", maintype="image", subtype="png", filename="attachment.png"
            )
            email.add_attachment(
                archive_contents.getvalue(),
                maintype="application",
                subtype="zip",
                filename="design.zip",
            )
            message_path = root / "order.eml"
            message_path.write_bytes(email.as_bytes())

            def download_links(
                links: list[str], directory: Path, file_types: list[str], dry_run: bool
            ) -> tuple[int, list[Path]]:
                downloaded = directory / "remote.png"
                downloaded.write_bytes(b"download")
                return 0, [downloaded]

            settings: dict[str, object] = {
                "save_attachment_types": [".png", ".zip"],
                "extract_saved_archives": True,
            }
            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive.parent),
                patch.object(get_pdf_from_msg, "download_links", side_effect=download_links),
            ):
                self.assertEqual(get_pdf_from_msg.process(message_path, False, output), 0)

            self.assertEqual(existing.read_bytes(), b"attachment")
            archive_crc = f"{zlib.crc32(archive_contents.getvalue()):08X}"
            self.assertTrue((output / f"design {archive_crc}.zip").exists())
            for name in ("attachment.png", "remote.png", "image.png"):
                self.assertFalse((output / name).exists())
            copied = list((output / "ExistingFiles").iterdir())
            self.assertEqual({path.read_bytes() for path in copied}, {b"attachment", b"download", b"extracted"})

    def test_msg_checks_pdf_after_quantity_rename(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            archive = root / "archive"
            archive.mkdir()
            crc = f"{zlib.crc32(b'pdf content'):08X}"
            (archive / f"source {crc}.ai").write_bytes(b"archived")
            message = SimpleNamespace(
                subject="Order", body="100tk artwork\n200tk other", close=lambda: None
            )
            settings: dict[str, object] = {
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            }

            def save_attachments(
                message: object, directory: Path, dry_run: bool
            ) -> tuple[list[Path], dict[Path, bytes]]:
                path = directory / "artwork.pdf"
                path.write_bytes(b"pdf content")
                return [path], {}

            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive),
                patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
                patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
            ):
                self.assertEqual(get_pdf_from_msg.process(root / "order.msg", False, output), 0)

            self.assertFalse((output / "artwork-100tk.pdf").exists())
            self.assertFalse((root / "order_error.txt").exists())
            self.assertEqual(
                (output / "ExistingFiles" / f"source {crc} 100tk.ai").read_bytes(),
                b"archived",
            )

    def test_msg_ignores_leftover_order_after_manual_selection(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            archive = root / "archive"
            archive.mkdir()
            crc = f"{zlib.crc32(b'pdf content'):08X}"
            (archive / f"source {crc}.ai").write_bytes(b"archived")
            message = SimpleNamespace(
                subject="Order", body="100tk first\n200tk second", close=lambda: None
            )
            settings: dict[str, object] = {
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            }

            def save_attachments(
                message: object, directory: Path, dry_run: bool
            ) -> tuple[list[Path], dict[Path, bytes]]:
                path = directory / "unmatched.pdf"
                path.write_bytes(b"pdf content")
                return [path], {}

            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive),
                patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
                patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
            ):
                result = get_pdf_from_msg.process(
                    root / "order.msg", False, output,
                    order_selector=lambda pdf, unmatched, patterns: next(iter(unmatched)),
                )

            self.assertEqual(result, 0)
            self.assertFalse((root / "order_error.txt").exists())
            self.assertFalse((output / "unmatched-100tk.pdf").exists())
            self.assertEqual(
                (output / "ExistingFiles" / f"source {crc} 100tk.ai").read_bytes(),
                b"archived",
            )

    def test_unmatched_order_remains_an_error_when_a_pdf_is_unprocessed(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            archive = root / "archive"
            archive.mkdir()
            message = SimpleNamespace(
                subject="Order", body="100tk first\n200tk second", close=lambda: None
            )
            settings: dict[str, object] = {
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
            }

            def save_attachments(
                message: object, directory: Path, dry_run: bool
            ) -> tuple[list[Path], dict[Path, bytes]]:
                files = [directory / "artwork-a.pdf", directory / "artwork-b.pdf"]
                for path in files:
                    path.write_bytes(b"pdf content")
                return files, {}

            selections = iter([0, None])
            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive),
                patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
                patch.object(get_pdf_from_msg, "save_attachments", side_effect=save_attachments),
            ):
                result = get_pdf_from_msg.process(
                    root / "order.msg", False, output,
                    order_selector=lambda pdf, unmatched, patterns: next(selections),
                )

            self.assertEqual(result, 1)
            crc = f"{zlib.crc32(b'pdf content'):08X}"
            self.assertTrue((output / f"artwork-a-100tk {crc}.pdf").exists())
            self.assertTrue((output / f"artwork-b {crc}.pdf").exists())
            self.assertIn("second", (root / "order_error.txt").read_text(encoding="utf-8"))

    def test_failed_archive_copy_does_not_remove_saved_file(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            output.mkdir()
            saved = output / "artwork.pdf"
            saved.write_bytes(b"artwork")
            archive = root / "archive"
            archive.mkdir()
            crc = CRC32Computer().compute_file(saved)
            (archive / f"source {crc}.ai").write_bytes(b"archive")

            with patch("start_project.files.get_pdf_hash.shutil.copy2", side_effect=OSError("copy failed")):
                with self.assertRaisesRegex(OSError, "copy failed"):
                    check_saved_files([saved], output, archive)
            self.assertEqual(saved.read_bytes(), b"artwork")

    def test_missing_or_overlapping_archive_preserves_saved_file(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            output.mkdir()
            saved = output / "artwork.pdf"
            saved.write_bytes(b"artwork")

            with self.assertRaises(OSError):
                check_saved_files([saved], output, root / "missing")
            with self.assertRaisesRegex(ValueError, "must not overlap"):
                check_saved_files([saved], output, root)
            self.assertEqual(saved.read_bytes(), b"artwork")

    def test_dry_run_does_not_check_or_modify_archive(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            message_path = root / "order.eml"
            email = EmailMessage()
            email.set_content("Test")
            email.add_attachment(
                b"artwork", maintype="image", subtype="png", filename="artwork.png"
            )
            message_path.write_bytes(email.as_bytes())
            settings: dict[str, object] = {
                "save_attachment_types": [".png"],
                "extract_saved_archives": False,
            }
            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "check_saved_files") as check,
            ):
                self.assertEqual(get_pdf_from_msg.process(message_path, True, root / "output"), 0)
            check.assert_not_called()
            self.assertFalse((root / "output").exists())

    def test_eskaro_download_manifest_is_checked(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            archive = root / "archive"
            archive.mkdir()
            crc = f"{zlib.crc32(b'ftp file'):08X}"
            (archive / f"artwork {crc}.ai").write_bytes(b"archived")
            message_path = root / "order.msg"
            message = SimpleNamespace(
                subject="1234567 - Eskaro", body="", close=lambda: None
            )
            settings: dict[str, object] = {
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": True,
            }

            def run_downloader(args: list[str], *, check: bool) -> SimpleNamespace:
                downloaded = output / "ftp.pdf"
                downloaded.write_bytes(b"ftp file")
                Path(args[args.index("--output-manifest") + 1]).write_text(
                    json.dumps([str(downloaded)]), encoding="utf-8"
                )
                return SimpleNamespace(returncode=0)

            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
                patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive),
                patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
                patch.object(get_pdf_from_msg, "save_attachments", return_value=([], {})),
                patch.object(get_pdf_from_msg.subprocess, "run", side_effect=run_downloader),
            ):
                self.assertEqual(get_pdf_from_msg.process(message_path, False, output), 0)

            self.assertFalse((output / "ftp.pdf").exists())
            self.assertEqual(
                (output / "ExistingFiles" / f"artwork {crc}.ai").read_bytes(),
                b"archived",
            )

    def test_eskaro_downloader_writes_manifest_of_downloads(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            output = root / "output"
            manifest = root / "manifest.json"
            downloaded = str(output / "_duplicates" / "artwork.pdf")
            with (
                patch.object(get_pdf_for_eskaro, "read_order_lines", return_value=["12345 artwork"]),
                patch.object(get_pdf_for_eskaro, "read_quantities", return_value={}),
                patch.object(
                    get_pdf_for_eskaro,
                    "download_file_by_code",
                    return_value=(True, [downloaded]),
                ),
                patch.object(get_pdf_for_eskaro, "update_order_dimensions"),
            ):
                self.assertTrue(
                    get_pdf_for_eskaro.download_files_from_list(
                        str(root / "order.msg"), str(output), str(manifest)
                    )
                )
            self.assertEqual(json.loads(manifest.read_text(encoding="utf-8")), [downloaded])

    def test_eskaro_downloader_receives_edited_quantity_file(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            edited = root / "order_edited (2).txt"
            edited.write_text("12345 artwork\n300 tk", encoding="utf-8")
            message = SimpleNamespace(
                subject="1234567 - Eskaro", body="old quantity", close=lambda: None
            )
            commands: list[list[str]] = []

            def run_downloader(args: list[str], *, check: bool) -> SimpleNamespace:
                commands.append(args)
                Path(args[args.index("--output-manifest") + 1]).write_text(
                    "[]", encoding="utf-8"
                )
                return SimpleNamespace(returncode=0)

            with (
                patch.object(get_pdf_from_msg, "load_settings", return_value={
                    "save_attachment_types": [".pdf"],
                    "extract_saved_archives": False,
                }),
                patch.object(get_pdf_from_msg.extract_msg, "Message", return_value=message),
                patch.object(get_pdf_from_msg, "save_attachments", return_value=([], {})),
                patch.object(get_pdf_from_msg.subprocess, "run", side_effect=run_downloader),
            ):
                self.assertEqual(
                    get_pdf_from_msg.process(
                        root / "order.msg", False, root / "output",
                        quantity_text_path=edited,
                    ),
                    0,
                )
            self.assertEqual(commands[0][commands[0].index("--quantity-text") + 1], str(edited))

    def test_eskaro_download_does_not_overwrite_existing_files(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            output = Path(temporary_directory)
            (output / "artwork.pdf").write_bytes(b"existing")
            (output / "artwork (2)_100tk.pdf").write_bytes(b"existing quantity")

            def download(remote: str, local: str) -> bool:
                Path(local).write_bytes(b"new")
                return True

            with (
                patch.object(get_pdf_for_eskaro, "find_orders_by_code", return_value=["12345 artwork"]),
                patch.object(
                    get_pdf_for_eskaro,
                    "find_remote_files_by_code",
                    return_value=[("artwork.pdf", "artwork.pdf")],
                ),
                patch.object(get_pdf_for_eskaro, "download_file_from_ftp", side_effect=download),
            ):
                success, files = get_pdf_for_eskaro.download_file_by_code(
                    "12345", output_dir=str(output), quantities={"12345": "100tk"}
                )

            self.assertTrue(success)
            self.assertEqual((output / "artwork.pdf").read_bytes(), b"existing")
            self.assertEqual((output / "artwork (2)_100tk.pdf").read_bytes(), b"existing quantity")
            self.assertIsNotNone(files)
            assert files is not None
            self.assertEqual(Path(files[0]).read_bytes(), b"new")


if __name__ == "__main__":
    unittest.main()
