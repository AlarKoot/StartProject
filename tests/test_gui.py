<<<<<<< HEAD
import json
import os
from pathlib import Path
from unittest.mock import patch
=======
import os
from pathlib import Path
<<<<<<< HEAD
>>>>>>> f61f20a (Add GUI for project creation from Outlook messages and update dependencies)
=======
>>>>>>> f61f20ad5416bc35f948e902b00a10a645c6f359
>>>>>>> 2f40518f22ab9c1f1b55abcafe032efdebd2e1e5

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

pytest.importorskip("PySide6")

from PySide6.QtWidgets import QApplication

<<<<<<< HEAD
from start_project.gui import (
    App,
    MessageDropArea,
    ProjectCreationWorker,
    SettingsTab,
)


def ftp_settings_data() -> dict[str, object]:
    return {
        "Eskaro": {
            "host": "217.146.69.50",
            "dir": "Eskaro_BASE_labels",
            "path": "ftp://217.146.69.50/Eskaro_BASE_labels/",
            "timeout": 60,
            "retries": 3,
            "retry_delay": 2,
            "logging": "On",
        },
        "OtherCustomer": {
            "host": "ftp.example.test",
            "dir": "artwork",
            "timeout": 30,
            "retries": 2,
            "retry_delay": 1,
            "logging": "Off",
        },
    }
=======
from start_project.gui import App, MessageDropArea
<<<<<<< HEAD
>>>>>>> f61f20a (Add GUI for project creation from Outlook messages and update dependencies)
=======
>>>>>>> f61f20ad5416bc35f948e902b00a10a645c6f359
>>>>>>> 2f40518f22ab9c1f1b55abcafe032efdebd2e1e5


@pytest.fixture(scope="module")
def application() -> QApplication:
    existing_application = QApplication.instance()
    if isinstance(existing_application, QApplication):
        return existing_application
    return QApplication([])


class LocalUrl:
    def __init__(self, path: str) -> None:
        self.path = path

    def isLocalFile(self) -> bool:
        return True

    def toLocalFile(self) -> str:
        return self.path


class MimeData:
    def __init__(self, paths: list[str]) -> None:
        self._urls = [LocalUrl(path) for path in paths]

    def urls(self) -> list[LocalUrl]:
        return self._urls


class DropEvent:
    def __init__(self, paths: list[str]) -> None:
        self._mime_data = MimeData(paths)
        self.accepted = False

    def mimeData(self) -> MimeData:
        return self._mime_data

    def acceptProposedAction(self) -> None:
        self.accepted = True

    def ignore(self) -> None:
        self.accepted = False


def test_drop_area_emits_local_file_paths(application: QApplication, tmp_path: Path) -> None:
    message_path = tmp_path / "order.msg"
    message_path.touch()
    drop_area = MessageDropArea()
    dropped_paths: list[list[str]] = []
    drop_area.paths_dropped.connect(dropped_paths.append)
    event = DropEvent([str(message_path)])

    drop_area.dropEvent(event)  # type: ignore[arg-type]
    application.processEvents()

    assert event.accepted
    assert dropped_paths == [[str(message_path)]]
    drop_area.close()


def test_drop_selects_supported_existing_message(application: QApplication, tmp_path: Path) -> None:
    message_path = tmp_path / "order.eml"
    message_path.touch()
    window = App()

    window.handle_dropped_paths([str(message_path)])
    application.processEvents()

    assert window.message_path == message_path
    assert window.create_button.isEnabled()
    window.close()


def test_unsupported_drop_clears_previous_selection(
    application: QApplication,
    tmp_path: Path,
) -> None:
    message_path = tmp_path / "order.msg"
    message_path.touch()
    unsupported_path = tmp_path / "notes.txt"
    unsupported_path.touch()
    window = App()
    window.select_message(str(message_path))

    window.handle_dropped_paths([str(unsupported_path)])
    application.processEvents()

    assert window.message_path is None
    assert not window.create_button.isEnabled()
    assert "Outlook" in window.status.text()
    window.close()
<<<<<<< HEAD


def test_settings_tab_updates_editable_settings_and_preserves_other_values(
    application: QApplication,
    tmp_path: Path,
) -> None:
    settings_path = tmp_path / "settings.json"
    ftp_settings_path = tmp_path / "ftp_list.json"
    ftp_settings_path.write_text(
        json.dumps(ftp_settings_data()),
        encoding="utf-8",
    )
    original_settings: dict[str, object] = {
        "template_folder": r"C:\template",
        "destination_folder": r"C:\destination",
        "existing_files_folder": r"C:\existing",
        "download_message_path": "legacy-message-path",
        "download_attachment_path": "legacy-attachment-path",
        "message_subfolder": "__",
        "download_file_types": [".pdf"],
        "logging": "On",
        "client_names": {"Example": "example"},
    }
    settings_path.write_text(json.dumps(original_settings), encoding="utf-8")
    tab = SettingsTab(settings_path, ftp_settings_path)

    assert tab.logging_checkbox.isChecked()
    tab.path_fields["template_folder"].setText(r"D:\new-template")
    tab.path_fields["working_folder"].setText(r"D:\new-destination")
    tab.path_fields["archive_folder"].setText(r"D:\new-existing")
    tab.save_message_path_field.setText("__")
    tab.save_attachments_path_field.setText(r"__\__ original files")
    tab.save_attachment_types_field.setText(
        ".pdf, .ai, .eps, .svg, .png, .zip, .7zip, .jpg, .jpeg, .tif, .tiff"
    )
    tab.extract_saved_archives_checkbox.setChecked(True)
    tab.logging_checkbox.setChecked(False)
    tab.save_button.click()

    saved_settings = json.loads(settings_path.read_text(encoding="utf-8"))
    assert saved_settings["template_folder"] == r"D:\new-template"
    assert saved_settings["working_folder"] == r"D:\new-destination"
    assert saved_settings["archive_folder"] == r"D:\new-existing"
    assert "destination_folder" not in saved_settings
    assert "existing_files_folder" not in saved_settings
    assert saved_settings["save_message_path"] == "__"
    assert "download_message_path" not in saved_settings
    assert saved_settings["save_attachments_path"] == r"__\__ original files"
    assert "download_attachment_path" not in saved_settings
    assert saved_settings["save_attachment_types"] == [
        ".pdf",
        ".ai",
        ".eps",
        ".svg",
        ".png",
        ".zip",
        ".7zip",
        ".jpg",
        ".jpeg",
        ".tif",
        ".tiff",
    ]
    assert saved_settings["extract_saved_archives"] is True
    assert "download_file_types" not in saved_settings
    assert "message_subfolder" not in saved_settings
    assert "logging" not in saved_settings
    saved_ftp_settings = json.loads(ftp_settings_path.read_text(encoding="utf-8"))
    assert saved_ftp_settings["Eskaro"]["logging"] == "Off"
    assert saved_ftp_settings["OtherCustomer"]["logging"] == "Off"
    assert saved_settings["client_names"] == {"Example": "example"}
    assert not list(tmp_path.glob(".settings.json.*.tmp"))
    assert not list(tmp_path.glob(".ftp_list.json.*.tmp"))
    tab.extract_saved_archives_checkbox.setChecked(False)
    tab.save_button.click()
    assert json.loads(settings_path.read_text(encoding="utf-8"))[
        "extract_saved_archives"
    ] is False
    tab.close()


def test_settings_tab_rejects_parent_folder_segments(
    application: QApplication,
    tmp_path: Path,
) -> None:
    settings_path = tmp_path / "settings.json"
    ftp_settings_path = tmp_path / "ftp_list.json"
    ftp_settings_path.write_text(
        json.dumps(ftp_settings_data()),
        encoding="utf-8",
    )
    settings_path.write_text(
        json.dumps(
            {
                "template_folder": r"C:\template",
                "destination_folder": r"C:\destination",
                "existing_files_folder": r"C:\existing",
                "message_subfolder": "__",
                "logging": "On",
            }
        ),
        encoding="utf-8",
    )
    tab = SettingsTab(settings_path, ftp_settings_path)
    tab.save_message_path_field.setText(r"__\..\outside")

    tab.save_button.click()

    assert "relative folder path" in tab.status.text()
    assert json.loads(settings_path.read_text(encoding="utf-8"))[
        "message_subfolder"
    ] == "__"
    tab.close()


@pytest.mark.parametrize("extension", [".msg", ".eml"])
def test_worker_processes_attachments_in_configured_folder(
    tmp_path: Path,
    extension: str,
) -> None:
    source_message = tmp_path / f"order{extension}"
    source_message.touch()
    project_folder = tmp_path / "project"
    message_folder = project_folder / "__"
    message_folder.mkdir(parents=True)
    worker = ProjectCreationWorker(source_message, None, extract_attachments=True)
    project_folders: list[str] = []
    attachment_results: list[tuple[bool, str]] = []
    worker.project_created.connect(project_folders.append)
    worker.attachment_processing_finished.connect(
        lambda success, message: attachment_results.append((success, message))
    )

    def create_project_and_move(
        message_path: Path,
        *,
        reveal_after_creation: bool,
    ) -> Path:
        assert reveal_after_creation is False
        message_path.unlink()
        return project_folder

    processing_order: list[str] = []
    with (
        patch(
            "start_project.gui.load_settings",
            return_value={
                "save_message_path": "__",
                "save_attachments_path": r"__\__ original files",
                "save_attachment_types": [".pdf"],
                "extract_saved_archives": True,
                "open_after_processing": True,
                "open_after_processing_path": r"__\__ original files",
            },
        ),
        patch(
            "start_project.gui.create_project",
            side_effect=create_project_and_move,
        ),
        patch(
            "start_project.gui.process_msg",
            side_effect=lambda *args, **kwargs: processing_order.append("processed")
            or 0,
        ) as process_msg,
        patch(
            "start_project.gui.reveal_project_folder",
            side_effect=lambda path: processing_order.append(f"opened:{path}"),
        ) as reveal_project_folder,
    ):
        worker.run()

    process_msg.assert_called_once_with(
        message_folder / f"order{extension}",
        dry_run=False,
        output_dir=project_folder / "__" / "__ original files",
        order_selector=worker.select_order,
    )
    reveal_project_folder.assert_called_once_with(
        project_folder / "__" / "__ original files"
    )
    assert processing_order == [
        "processed",
        f"opened:{project_folder / '__' / '__ original files'}",
    ]
    assert project_folders == [str(project_folder)]
    assert attachment_results == [
        (
            True,
            "Message attachments and downloads saved to: "
            f"{project_folder / '__' / '__ original files'}",
        )
    ]
=======
<<<<<<< HEAD
>>>>>>> f61f20a (Add GUI for project creation from Outlook messages and update dependencies)
=======
>>>>>>> f61f20ad5416bc35f948e902b00a10a645c6f359
>>>>>>> 2f40518f22ab9c1f1b55abcafe032efdebd2e1e5
