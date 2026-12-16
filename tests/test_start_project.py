import json
import subprocess
import sys
import zlib
from email.message import EmailMessage
from pathlib import Path
from unittest.mock import patch

import pytest

from start_project import start_project
from start_project import get_pdf_from_msg
from start_project.files.get_pdf_hash import read_existing_files_path


@pytest.mark.parametrize("as_module", [True, False])
def test_hash_utility_legacy_entry_point(as_module: bool) -> None:
    if as_module:
        command = [sys.executable, "-m", "start_project.get_pdf_hash", "--help"]
    else:
        script = Path(__file__).resolve().parents[1] / "src" / "start_project" / "get_pdf_hash.py"
        command = [sys.executable, str(script), "--help"]
    result = subprocess.run(command, capture_output=True, text=True, check=False)
    assert result.returncode == 0, result.stderr
    assert "CRC32" in result.stdout


def test_create_project_saves_message_in_nested_save_path(
    tmp_path: Path,
) -> None:
    template = tmp_path / "template"
    template.mkdir()
    destination = tmp_path / "projects"
    message = tmp_path / "order.eml"
    message.write_text(
        "Subject: 1234567 - Sample\n\nOrder details\n",
        encoding="utf-8",
    )
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(template),
                "working_folder": str(destination),
                "save_message_path": r"__\__ original files",
            }
        ),
        encoding="utf-8",
    )

    with (
        patch.object(start_project, "set_folder_creation_time"),
        patch.object(start_project, "pin_folder_to_quick_access"),
        patch.object(start_project, "reveal_project_folder"),
    ):
        project = start_project.create_project(message, settings_path)

    saved_message = project / "__" / "__ original files" / "order.eml"
    assert saved_message.read_text(encoding="utf-8") == (
        "Subject: 1234567 - Sample\n\nOrder details\n"
    )
    assert not message.exists()


def test_create_project_uses_edited_folder_name(tmp_path: Path) -> None:
    template = tmp_path / "template"
    template.mkdir()
    message = tmp_path / "order.eml"
    message.write_text("Subject: 1234567 - Sample\n\nOrder details", encoding="utf-8")
    settings = tmp_path / "settings.json"
    settings.write_text(json.dumps({
        "template_folder": str(template),
        "working_folder": str(tmp_path / "projects"),
        "save_message_path": "messages",
    }), encoding="utf-8")
    with (
        patch.object(start_project, "set_folder_creation_time"),
        patch.object(start_project, "pin_folder_to_quick_access"),
    ):
        project = start_project.create_project(
            message, settings, reveal_after_creation=False,
            folder_name="1234567 Custom name",
        )
    assert project == tmp_path / "projects" / "1234567 Custom name"
    assert (project / "messages" / "order.eml").exists()
    assert not (tmp_path / "projects" / "1234567 sample").exists()


def test_edited_folder_name_does_not_replace_existing_project(tmp_path: Path) -> None:
    template = tmp_path / "template"
    template.mkdir()
    existing = tmp_path / "projects" / "Existing"
    existing.mkdir(parents=True)
    marker = existing / "keep.txt"
    marker.write_text("keep", encoding="utf-8")
    message = tmp_path / "order.eml"
    message.write_text("Subject: 1234567 - Sample\n\nOrder", encoding="utf-8")
    settings = tmp_path / "settings.json"
    settings.write_text(json.dumps({
        "template_folder": str(template),
        "working_folder": str(tmp_path / "projects"),
        "save_message_path": "messages",
    }), encoding="utf-8")

    with pytest.raises(FileExistsError, match="already exists"):
        start_project.create_project(message, settings, folder_name="Existing")
    assert message.exists()
    assert marker.read_text(encoding="utf-8") == "keep"


@pytest.mark.parametrize(
    "name",
    ["", " ", ".", "..", r"..\outside", "C:outside", "bad/name",
     "name.", "name ", "NUL", "con .txt", "COM\u00b9.txt", "a\x00b"],
)
def test_invalid_edited_folder_names_do_not_create_or_move_files(
    tmp_path: Path, name: str,
) -> None:
    template = tmp_path / "template"
    template.mkdir()
    message = tmp_path / "order.eml"
    message.write_text("Subject: 1234567 - Sample\n\nOrder details", encoding="utf-8")
    settings = tmp_path / "settings.json"
    settings.write_text(json.dumps({
        "template_folder": str(template),
        "working_folder": str(tmp_path / "projects"),
        "save_message_path": "messages",
    }), encoding="utf-8")

    with pytest.raises(ValueError, match="valid Windows folder name"):
        start_project.create_project(message, settings, folder_name=name)
    assert message.exists()
    assert not (tmp_path / "projects").exists()


def test_create_project_opens_resolved_attachment_path_after_processing(
    tmp_path: Path,
) -> None:
    template = tmp_path / "template"
    template.mkdir()
    destination = tmp_path / "projects"
    message = tmp_path / "order.eml"
    message.write_text("Subject: 1234567 - Sample\n\nOrder details\n", encoding="utf-8")
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(template),
                "destination_folder": str(destination),
                "download_message_path": "message",
                "download_attachment_path": r"downloads\artwork",
                "open_after_processing": True,
                "open_after_processing_path": "download_attachment_path",
            }
        ),
        encoding="utf-8",
    )

    with (
        patch.object(start_project, "set_folder_creation_time"),
        patch.object(start_project, "pin_folder_to_quick_access"),
        patch.object(start_project, "reveal_project_folder") as reveal,
    ):
        project = start_project.create_project(message, settings_path)

    reveal.assert_called_once_with(project / "downloads" / "artwork")
    assert (project / "downloads" / "artwork").is_dir()


@pytest.mark.parametrize(
    "subfolder",
    [r"..\outside", r"__\..\outside", r"C:\outside", r"\outside"],
)
def test_load_settings_rejects_absolute_or_parent_message_paths(
    tmp_path: Path,
    subfolder: str,
) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(tmp_path),
                "destination_folder": str(tmp_path),
                "save_message_path": subfolder,
            }
        ),
        encoding="utf-8",
    )

    with pytest.raises(ValueError, match="relative folder path"):
        start_project.load_settings(settings_path)


def test_load_settings_uses_save_attachment_types_as_the_single_setting(
    tmp_path: Path,
) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(tmp_path),
                "destination_folder": str(tmp_path),
                "save_message_path": "__",
                "save_attachment_types": [".png"],
                "download_attachment_types": [".jpg"],
                "download_file_types": [".pdf"],
            }
        ),
        encoding="utf-8",
    )

    settings = start_project.load_settings(settings_path)

    assert settings["save_attachment_types"] == [".png"]
    assert "download_attachment_types" not in settings
    assert "download_file_types" not in settings


def test_load_settings_reads_client_names_from_clients_file(
    tmp_path: Path,
) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(tmp_path),
                "working_folder": str(tmp_path),
                "save_message_path": "messages",
            }
        ),
        encoding="utf-8",
    )
    clients_path = tmp_path / "clients.json"
    clients_path.write_text(
        json.dumps(
            {
                "client_names": {
                    r" Example\s+(?:company|corporation) ": " Alias "
                },
                "client_name_exceptions": {
                    "starts_with": {" alias ": "Final name"}
                },
                "client_name_suffixes": [" Ltd "],
            }
        ),
        encoding="utf-8",
    )

    with patch.object(start_project, "CLIENTS_FILE", clients_path):
        settings = start_project.load_settings(settings_path)

    assert settings["client_names"] == {
        r"Example\s+(?:company|corporation)": "Alias"
    }
    assert settings["client_name_exceptions"] == {
        "starts_with": {"alias": "Final name"}
    }
    assert settings["client_name_suffixes"] == ["Ltd"]
    assert start_project.project_folder_name_from_settings(
        "1234567 - Example corporation order", settings
    ) == "1234567 finalname"
    assert start_project.project_folder_name_from_settings(
        "1234567 - Example corporations", settings
    ) == "1234567 examplecorporations"


def test_load_settings_prefers_save_message_path_and_normalizes_legacy_key(
    tmp_path: Path,
) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(tmp_path),
                "destination_folder": str(tmp_path),
                "save_message_path": "current",
                "download_message_path": "legacy",
            }
        ),
        encoding="utf-8",
    )

    settings = start_project.load_settings(settings_path)

    assert settings["save_message_path"] == "current"
    assert "download_message_path" not in settings


def test_load_settings_prefers_save_attachments_path_for_open_path_alias(
    tmp_path: Path,
) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(tmp_path),
                "destination_folder": str(tmp_path),
                "save_message_path": "messages",
                "save_attachments_path": "current-attachments",
                "download_attachment_path": "legacy-attachments",
                "open_after_processing_path": "download_attachment_path",
            }
        ),
        encoding="utf-8",
    )

    settings = start_project.load_settings(settings_path)

    assert settings["save_attachments_path"] == "current-attachments"
    assert settings["open_after_processing_path"] == "current-attachments"
    assert "download_attachment_path" not in settings


def test_renamed_settings_control_loading_and_archive_folder(tmp_path: Path) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(tmp_path),
                "working_folder": str(tmp_path / "work"),
                "destination_folder": str(tmp_path / "old-work"),
                "archive_folder": "archive",
                "existing_files_folder": "old-archive",
                "save_message_path": "messages",
                "save_attachment_types": [".PNG", ".png"],
                "download_attachment_types": [".pdf"],
                "extract_saved_archives": False,
                "extract_archives": True,
            }
        ),
        encoding="utf-8",
    )

    settings = start_project.load_settings(settings_path)
    assert settings["working_folder"] == str(tmp_path / "work")
    assert settings["save_attachment_types"] == [".png"]
    assert settings["extract_saved_archives"] is False
    assert read_existing_files_path(settings_path) == tmp_path / "archive"


def test_invalid_renamed_extract_setting_is_rejected(tmp_path: Path) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(tmp_path),
                "working_folder": str(tmp_path),
                "save_message_path": "messages",
                "extract_saved_archives": "false",
            }
        ),
        encoding="utf-8",
    )

    with pytest.raises(ValueError, match="extract_saved_archives"):
        start_project.load_settings(settings_path)


@pytest.mark.parametrize("archive_exists", [True, False])
def test_cli_processes_message_and_opens_folder_even_on_archive_failure(
    tmp_path: Path, archive_exists: bool
) -> None:
    template = tmp_path / "template"
    template.mkdir()
    archive = tmp_path / "archive"
    if archive_exists:
        archive.mkdir()
        crc = f"{zlib.crc32(b'artwork'):08X}"
        (archive / f"source {crc}.ai").write_bytes(b"archived")
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": str(template),
                "working_folder": str(tmp_path / "work"),
                "save_message_path": "messages",
                "save_attachments_path": "attachments",
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": False,
                "read_message_data_by_default": True,
                "open_after_processing": True,
                "open_after_processing_path": "attachments",
            }
        ),
        encoding="utf-8",
    )
    settings = start_project.load_settings(settings_path)
    message_path = tmp_path / "order.eml"
    email = EmailMessage()
    email["Subject"] = "1234567 - Sample"
    email.set_content("Order")
    email.add_attachment(
        b"artwork", maintype="application", subtype="pdf", filename="artwork.pdf"
    )
    message_path.write_bytes(email.as_bytes())

    with (
        patch.object(start_project, "load_settings", return_value=settings),
        patch.object(get_pdf_from_msg, "load_settings", return_value=settings),
        patch.object(get_pdf_from_msg, "read_existing_files_path", return_value=archive),
        patch.object(start_project, "set_folder_creation_time"),
        patch.object(start_project, "pin_folder_to_quick_access"),
        patch.object(start_project, "reveal_project_folder") as reveal,
    ):
        result = start_project.main([str(message_path)])

    project = next((tmp_path / "work").iterdir())
    output = project / "attachments"
    reveal.assert_called_once_with(output)
    if archive_exists:
        assert result == 0
        assert (output / "ExistingFiles" / f"source {crc}.ai").read_bytes() == b"archived"
        assert not (output / "artwork.pdf").exists()
    else:
        assert result == 1
        assert (output / "artwork.pdf").read_bytes() == b"artwork"


def test_cli_create_only_does_not_process_or_open(tmp_path: Path) -> None:
    settings = {
        "save_message_path": "messages",
        "read_message_data_by_default": True,
        "open_after_processing": True,
        "open_after_processing_path": "attachments",
    }
    with (
        patch.object(start_project, "create_project", return_value=tmp_path),
        patch.object(start_project, "load_settings", return_value=settings),
        patch.object(start_project, "reveal_project_folder") as reveal,
        patch.object(get_pdf_from_msg, "process") as process,
    ):
        assert start_project.main(["--create-only", str(tmp_path / "order.msg")]) == 0
    process.assert_not_called()
    reveal.assert_not_called()
