import json
from pathlib import Path
from unittest.mock import patch

import pytest

from start_project import start_project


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
                "destination_folder": str(destination),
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
