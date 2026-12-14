from pathlib import Path
from zipfile import ZipFile

import py7zr

from start_project.files.archive_utils import extract_archives


def test_extracts_only_allowed_files_and_blocks_zip_path_traversal(
    tmp_path: Path,
) -> None:
    archive_path = tmp_path / "attachments.zip"
    with ZipFile(archive_path, "w") as archive:
        archive.writestr("folder/order.pdf", b"pdf")
        archive.writestr("logo.ai", b"artwork")
        archive.writestr("notes.txt", b"ignored")
        archive.writestr("../escape.png", b"outside")

    output_directory = tmp_path / "attachments"
    extracted = extract_archives(
        [archive_path],
        output_directory,
        [".pdf", ".ai"],
    )

    assert [path.name for path in extracted] == ["order.pdf", "logo.ai"]
    assert [path.read_bytes() for path in extracted] == [b"pdf", b"artwork"]
    assert not (tmp_path / "escape.png").exists()


def test_extracts_allowed_files_from_7zip_archive(tmp_path: Path) -> None:
    source_pdf = tmp_path / "order.pdf"
    source_pdf.write_bytes(b"pdf data")
    source_png = tmp_path / "preview.png"
    source_png.write_bytes(b"image data")
    archive_path = tmp_path / "artwork.7zip"
    with py7zr.SevenZipFile(archive_path, mode="w") as archive:
        archive.write(source_pdf, arcname="orders/order.pdf")
        archive.write(source_png, arcname="preview.png")

    output_directory = tmp_path / "extracted"
    extracted = extract_archives(
        [archive_path],
        output_directory,
        [".pdf"],
    )

    assert [path.name for path in extracted] == ["order.pdf"]
    assert extracted[0].read_bytes() == b"pdf data"
