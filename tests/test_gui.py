import json
import os
from email.message import EmailMessage
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

pytest.importorskip("PySide6")

from PySide6.QtWidgets import QApplication

from start_project.gui import (
    App,
    MessageDropArea,
    ProjectCreationWorker,
    SettingsTab,
    read_message_body,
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
    message_path.write_bytes(b"Subject: 1234567 - Sample\n\n100 pcs artwork\nUnimportant")
    window = App()

    window.handle_dropped_paths([str(message_path)])
    application.processEvents()

    assert window.message_path == message_path
    project_layout = window.tabs.widget(0).layout()
    assert project_layout.itemAt(0).widget().text() == "Project folder name"
    assert project_layout.itemAt(1).widget() is window.folder_name_field
    assert window.message_editor is window.drop_area
    assert not window.message_editor.isReadOnly()
    assert window.message_editor.toPlainText() == "100 pcs artwork\nUnimportant"
    assert window.folder_name_field.text() == "1234567 sample"
    assert window.extract_attachments_checkbox.parentWidget() is window.settings_tab
    assert window.create_button.isEnabled()
    window.close()


def test_unsupported_drop_clears_previous_selection(
    application: QApplication,
    tmp_path: Path,
) -> None:
    message_path = tmp_path / "order.eml"
    message_path.write_bytes(b"Subject: Order\n\nSome text")
    unsupported_path = tmp_path / "notes.txt"
    unsupported_path.touch()
    window = App()
    window.select_message(str(message_path))

    window.handle_dropped_paths([str(unsupported_path)])
    application.processEvents()

    assert window.message_path is None
    assert window.message_editor.toPlainText() == ""
    assert window.message_editor.isReadOnly()
    assert window.message_editor.isEnabled()
    assert window.folder_name_field.text() == ""
    assert not window.folder_name_field.isEnabled()
    assert not window.create_button.isEnabled()
    assert "Outlook" in window.status.text()
    window.close()


def test_message_preview_prefers_plain_text_and_ignores_attachments(
    application: QApplication, tmp_path: Path,
) -> None:
    message = EmailMessage()
    message.set_content("100 pcs artwork")
    message.add_alternative("<p>HTML copy</p>", subtype="html")
    message.add_attachment("Attachment text", filename="notes.txt")
    path = tmp_path / "order.eml"
    path.write_bytes(message.as_bytes())

    assert read_message_body(path) == "100 pcs artwork\n"


def test_message_preview_collapses_extra_blank_lines(
    application: QApplication, tmp_path: Path,
) -> None:
    path = tmp_path / "order.eml"
    path.write_bytes(
        b"Subject: 1234567 - Sample\n\nfirst line\r\r\nsecond line"
    )
    window = App()

    window.select_message(str(path))

    assert window.message_editor.toPlainText() == "first line\nsecond line"
    window.close()


def test_message_preview_renders_html_and_outlook_message(
    application: QApplication, tmp_path: Path,
) -> None:
    path = tmp_path / "order.eml"
    path.write_bytes(b"Content-Type: text/html; charset=utf-8\n\n<p>100 pcs artwork</p>")
    assert read_message_body(path) == "100 pcs artwork"

    with patch("start_project.gui.extract_msg.Message") as message_class:
        message_class.return_value.body = "200 pcs label"
        assert read_message_body(tmp_path / "order.msg") == "200 pcs label"
        message_class.return_value.close.assert_called_once()

    with patch("start_project.gui.extract_msg.Message") as message_class:
        message_class.return_value.body = ""
        message_class.return_value.htmlBody = "<p>K\u00f5ik</p>".encode("cp1252")
        message_class.return_value.stringEncoding = "cp1252"
        assert read_message_body(tmp_path / "order.msg") == "K\u00f5ik"
        message_class.return_value.close.assert_called_once()


def test_invalid_message_does_not_leave_previous_text(
    application: QApplication, tmp_path: Path,
) -> None:
    path = tmp_path / "order.eml"
    path.write_bytes(b"\nFirst order")
    window = App()
    window.select_message(str(path))
    window.handle_message_payload_dropped("broken.msg", b"not a message")

    assert not window.create_button.isEnabled()
    assert window.message_editor.toPlainText() == ""
    assert "Could not read message body" in window.status.text()
    window.close()


def test_gui_passes_current_editor_text_to_worker(
    application: QApplication, tmp_path: Path,
) -> None:
    path = tmp_path / "order.eml"
    path.write_bytes(b"Subject: 1234567 - Sample\n\nOriginal text")
    window = App()
    window.select_message(str(path))
    window.message_editor.setPlainText("100 pcs label")
    window.folder_name_field.setText("1234567 Custom")

    with patch("start_project.gui.ProjectCreationWorker") as worker:
        window.create_selected_project()

    worker.assert_called_once_with(
        path, None, window.extract_attachments_checkbox.isChecked(), "100 pcs label",
        "1234567 Custom",
    )
    worker.return_value.start.assert_called_once()
    window.worker = None
    window.close()


def test_gui_reports_invalid_folder_name_before_starting_worker(
    application: QApplication, tmp_path: Path,
) -> None:
    path = tmp_path / "order.eml"
    path.write_bytes(b"Subject: 1234567 - Sample\n\nOriginal text")
    window = App()
    window.select_message(str(path))
    window.folder_name_field.setText(r"..\outside")

    with patch("start_project.gui.ProjectCreationWorker") as worker:
        window.create_selected_project()

    worker.assert_not_called()
    assert "valid Windows folder name" in window.status.text()
    assert window.message_editor.toPlainText() == "Original text"
    window.close()


def test_preview_uses_saved_client_naming_settings(
    application: QApplication, tmp_path: Path,
) -> None:
    path = tmp_path / "order.eml"
    path.write_bytes(b"Subject: 1234567 - Example company\n\nOriginal text")
    window = App()
    with patch("start_project.gui.load_settings", return_value={
        "client_names": {"Example company": "Alias"},
        "client_name_exceptions": {},
        "client_name_suffixes": [],
    }):
        window.select_message(str(path))
    assert window.folder_name_field.text() == "1234567 alias"
    window.close()


@pytest.mark.parametrize("virtual", [False, True])
@pytest.mark.parametrize("extract", [False, True])
def test_worker_saves_edited_text_beside_message_without_overwriting(
    tmp_path: Path, virtual: bool, extract: bool,
) -> None:
    source = tmp_path / "order.eml"
    content = b"Subject: Order\n\nOriginal text"
    source.write_bytes(content)
    message_folder = tmp_path / "project" / "messages"
    message_folder.mkdir(parents=True)
    (message_folder / "order_edited.txt").write_text("Previous edit", encoding="utf-8")
    worker = ProjectCreationWorker(
        None if virtual else source,
        ("order.eml", content) if virtual else None,
        extract,
        "100 pcs label\n",
        "1234567 Custom",
    )
    created: list[str] = []
    worker.project_created.connect(created.append)

    def create(
        path: Path, *, reveal_after_creation: bool, folder_name: str | None,
    ) -> Path:
        assert folder_name == "1234567 Custom"
        (message_folder / path.name).write_bytes(path.read_bytes())
        path.unlink()
        return message_folder.parent

    with (
        patch("start_project.gui.load_settings", return_value={
            "save_message_path": "messages",
            "save_attachments_path": "attachments",
            "open_after_processing": False,
        }),
        patch("start_project.gui.create_project", side_effect=create),
        patch("start_project.gui.process_msg", return_value=0) as process,
    ):
        worker.run()

    assert created == [str(message_folder.parent)]
    assert (message_folder / "order.eml").read_bytes() == content
    assert (message_folder / "order_edited.txt").read_text(encoding="utf-8") == "Previous edit"
    assert (message_folder / "order_edited (2).txt").read_bytes() == b"100 pcs label\n"
    assert process.called == extract
    if extract:
        assert process.call_args.kwargs["quantity_text_path"] == message_folder / "order_edited (2).txt"


def test_worker_reports_save_failure_without_processing(tmp_path: Path) -> None:
    source = tmp_path / "order.eml"
    source.touch()
    worker = ProjectCreationWorker(source, None, True, "Edited text")
    failures: list[str] = []
    worker.message_save_failed.connect(failures.append)
    with (
        patch("start_project.gui.load_settings", return_value={
            "save_message_path": "messages",
            "save_attachments_path": "attachments",
            "open_after_processing": False,
        }),
        patch("start_project.gui.create_project", return_value=tmp_path / "project"),
        patch("start_project.gui.save_edited_message", side_effect=OSError("disk full")),
        patch("start_project.gui.process_msg") as process,
    ):
        worker.run()

    assert failures and "disk full" in failures[0]
    assert "Project created" in failures[0]
    process.assert_not_called()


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
    assert tab.extract_attachments_checkbox.isChecked()
    tab.path_fields["template_folder"].setText(r"D:\new-template")
    tab.path_fields["working_folder"].setText(r"D:\new-destination")
    tab.path_fields["archive_folder"].setText(r"D:\new-existing")
    tab.save_message_path_field.setText("__")
    tab.save_attachments_path_field.setText(r"__\__ original files")
    tab.save_attachment_types_field.setText(
        ".pdf, .ai, .eps, .svg, .png, .zip, .7zip, .jpg, .jpeg, .tif, .tiff"
    )
    tab.extract_attachments_checkbox.setChecked(False)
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
    assert saved_settings["read_message_data_by_default"] is False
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
    reloaded_tab = SettingsTab(settings_path, ftp_settings_path)
    assert not reloaded_tab.extract_attachments_checkbox.isChecked()
    reloaded_tab.close()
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
        folder_name: str | None,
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
        quantity_text_path=None,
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
