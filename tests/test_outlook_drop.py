import os
import struct
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

pytest.importorskip("PySide6")

from PySide6.QtCore import QByteArray, QEventLoop, QMimeData, QTimer
from PySide6.QtWidgets import QApplication, QCheckBox, QWidget

from start_project.gui import (
    App,
    MessageDropArea,
    ProjectCreationWorker,
    virtual_message_from_mime_data,
)
from start_project.get_pdf_from_msg import OrderLine, load_quantity_patterns, QUANTITY_SETTINGS_FILE


@pytest.fixture(scope="module")
def application() -> QApplication:
    existing_application = QApplication.instance()
    if isinstance(existing_application, QApplication):
        return existing_application
    return QApplication([])


class DropEvent:
    def __init__(self, mime_data: QMimeData) -> None:
        self._mime_data = mime_data
        self.accepted = False

    def mimeData(self) -> QMimeData:
        return self._mime_data

    def acceptProposedAction(self) -> None:
        self.accepted = True

    def ignore(self) -> None:
        self.accepted = False


def virtual_message_mime_data(
    filename: str = "order.msg",
    content: bytes = b"outlook message",
    *,
    unicode_name: bool = True,
    item_count: int = 1,
) -> QMimeData:
    descriptor_size = 72 + (520 if unicode_name else 260)
    descriptor = bytearray(4 + descriptor_size * item_count)
    struct.pack_into("<I", descriptor, 0, item_count)
    if item_count:
        if unicode_name:
            encoding = "utf-16-le"
        else:
            encoding = "mbcs" if os.name == "nt" else "cp1252"
        encoded_name = filename.encode(encoding)
        name_start = 4 + 72
        descriptor[name_start:name_start + len(encoded_name)] = encoded_name

    mime_data = QMimeData()
    descriptor_name = "FileGroupDescriptorW" if unicode_name else "FileGroupDescriptor"
    mime_data.setData(
        f'application/x-qt-windows-mime;value="{descriptor_name}"',
        descriptor,
    )
    mime_data.setData(
        'application/x-qt-windows-mime;value="FileContents";index=0',
        content,
    )
    return mime_data


def test_extracts_unicode_virtual_message_with_indexed_contents() -> None:
    mime_data = virtual_message_mime_data("1263373 - Order.msg")

    assert virtual_message_from_mime_data(mime_data) == (
        "1263373 - Order.msg",
        b"outlook message",
    )


def test_extracts_ansi_virtual_message() -> None:
    mime_data = virtual_message_mime_data(
        "order.eml",
        unicode_name=False,
    )

    assert virtual_message_from_mime_data(mime_data) == (
        "order.eml",
        b"outlook message",
    )


def test_rejects_multiple_virtual_messages() -> None:
    mime_data = virtual_message_mime_data(item_count=2)

    with pytest.raises(ValueError, match="one Outlook message"):
        virtual_message_from_mime_data(mime_data)


def test_rejects_virtual_non_message_files() -> None:
    mime_data = virtual_message_mime_data("order.pdf")

    with pytest.raises(ValueError, match=r"\.msg or \.eml"):
        virtual_message_from_mime_data(mime_data)


def test_uses_another_available_file_contents_index() -> None:
    mime_data = virtual_message_mime_data(content=b"")
    mime_data.setData(
        'application/x-qt-windows-mime;value="FileContents";index=1',
        b"message contents",
    )

    assert virtual_message_from_mime_data(mime_data) == (
        "order.msg",
        b"message contents",
    )


def test_requests_index_zero_when_contents_format_is_unindexed() -> None:
    indexed_mime_data = virtual_message_mime_data()
    descriptor_format = (
        'application/x-qt-windows-mime;value="FileGroupDescriptorW"'
    )
    unindexed_contents_format = (
        'application/x-qt-windows-mime;value="FileContents"'
    )
    indexed_contents_format = (
        'application/x-qt-windows-mime;value="FileContents";index=0'
    )

    class UnindexedContentsMimeData:
        def formats(self) -> list[str]:
            return [descriptor_format, unindexed_contents_format]

        def data(self, format_name: str) -> QByteArray:
            if format_name == descriptor_format:
                return indexed_mime_data.data(descriptor_format)
            if format_name == indexed_contents_format:
                return indexed_mime_data.data(indexed_contents_format)
            return QByteArray()

    assert virtual_message_from_mime_data(UnindexedContentsMimeData()) == (
        "order.msg",
        b"outlook message",
    )


def test_reports_when_virtual_contents_are_empty() -> None:
    mime_data = virtual_message_mime_data(content=b"")

    with pytest.raises(ValueError, match="returned no data"):
        virtual_message_from_mime_data(mime_data)


def test_drop_area_emits_virtual_message_payload(application) -> None:
    mime_data = virtual_message_mime_data()
    drop_area = MessageDropArea()
    received: list[tuple[str, bytes]] = []
    drop_area.message_payload_dropped.connect(
        lambda filename, content: received.append((filename, content))
    )
    event = DropEvent(mime_data)

    drop_area.dropEvent(event)  # type: ignore[arg-type]

    assert event.accepted
    assert received == [("order.msg", b"outlook message")]
    drop_area.close()


def test_app_enables_project_creation_for_virtual_message(application) -> None:
    window = App()
    content = b"Subject: 1234567 - Sample\nContent-Type: text/plain; charset=utf-8\n\n100 pcs artwork"
    window.handle_message_payload_dropped("order.eml", content)

    assert window.message_path is None
    assert window.message_payload == ("order.eml", content)
    assert window.message_editor.toPlainText() == "100 pcs artwork"
    assert window.folder_name_field.text() == "1234567 sample"
    assert window.create_button.isEnabled()
    window.close()


def test_worker_removes_temporary_message_after_processing(
    tmp_path: Path,
) -> None:
    observed: dict[str, object] = {}

    def inspect_message(
        message_path: Path,
        *,
        reveal_after_creation: bool,
        folder_name: str | None,
    ) -> Path:
        assert reveal_after_creation is False
        observed["path"] = message_path
        observed["filename"] = message_path.name
        observed["content"] = message_path.read_bytes()
        return tmp_path / "created-project"

    worker = ProjectCreationWorker(None, ("order.msg", b"outlook message"))
    created: list[str] = []
    worker.project_created.connect(created.append)

    with (
        patch(
            "start_project.gui.load_settings",
            return_value={
                "save_message_path": "__",
                "save_attachments_path": "__",
                "open_after_processing": False,
                "open_after_processing_path": "__",
            },
        ),
        patch("start_project.gui.create_project", side_effect=inspect_message),
    ):
        worker.run()

    assert observed["filename"] == "order.msg"
    assert observed["content"] == b"outlook message"
    assert isinstance(observed["path"], Path)
    assert not observed["path"].exists()
    assert created == [str(tmp_path / "created-project")]


def test_worker_removes_temporary_message_after_processing_error() -> None:
    observed_path: Path | None = None

    def fail_processing(
        message_path: Path,
        *,
        reveal_after_creation: bool,
        folder_name: str | None,
    ) -> Path:
        nonlocal observed_path
        assert reveal_after_creation is False
        observed_path = message_path
        raise ValueError("test failure")

    worker = ProjectCreationWorker(None, ("order.msg", b"outlook message"))
    failures: list[str] = []
    worker.creation_failed.connect(failures.append)

    with (
        patch(
            "start_project.gui.load_settings",
            return_value={
                "save_message_path": "__",
                "save_attachments_path": "__",
                "open_after_processing": False,
                "open_after_processing_path": "__",
            },
        ),
        patch("start_project.gui.create_project", side_effect=fail_processing),
    ):
        worker.run()

    assert observed_path is not None
    assert not observed_path.exists()
    assert failures == ["test failure"]


def test_worker_reports_archive_matches(
    application: QApplication, tmp_path: Path
) -> None:
    message_path = tmp_path / "order.eml"
    message_path.write_bytes(b"message")
    project = tmp_path / "project"
    worker = ProjectCreationWorker(message_path, None, extract_attachments=True)
    results: list[tuple[bool, str]] = []
    worker.attachment_processing_finished.connect(
        lambda success, message: results.append((success, message))
    )

    def create_project(
        path: Path, *, reveal_after_creation: bool, folder_name: str | None,
    ) -> Path:
        path.unlink()
        return project

    def process_msg(*args: object, **kwargs: object) -> int:
        print("Copied existing archived file 'source.ai' to 'ExistingFiles'")
        return 0

    with (
        patch(
            "start_project.gui.load_settings",
            return_value={
                "save_message_path": "messages",
                "save_attachments_path": "attachments",
                "open_after_processing": False,
            },
        ),
        patch("start_project.gui.create_project", side_effect=create_project),
        patch("start_project.gui.process_msg", side_effect=process_msg),
    ):
        worker.run()

    assert results and results[0][0]
    assert "Copied existing archived file 'source.ai'" in results[0][1]


def test_worker_reports_crc_when_no_archive_match(tmp_path: Path) -> None:
    message_path = tmp_path / "order.eml"
    message_path.write_bytes(b"message")
    worker = ProjectCreationWorker(message_path, None, extract_attachments=True)
    results: list[tuple[bool, str]] = []
    worker.attachment_processing_finished.connect(
        lambda success, message: results.append((success, message))
    )

    def create_project(
        path: Path, *, reveal_after_creation: bool, folder_name: str | None,
    ) -> Path:
        path.unlink()
        return tmp_path / "project"

    def process_msg(*args: object, **kwargs: object) -> int:
        print("CRC32: artwork.pdf = 12345678")
        print("CRC32: no archive match; saved as artwork 12345678.pdf")
        return 0

    with (
        patch(
            "start_project.gui.load_settings",
            return_value={
                "save_message_path": "messages",
                "save_attachments_path": "attachments",
                "open_after_processing": False,
            },
        ),
        patch("start_project.gui.create_project", side_effect=create_project),
        patch("start_project.gui.process_msg", side_effect=process_msg),
    ):
        worker.run()

    assert results and results[0][0]
    assert "CRC32: artwork.pdf = 12345678" in results[0][1]
    assert "no archive match" in results[0][1]


@pytest.mark.parametrize("accepted", [True, False])
def test_worker_uses_gui_for_ambiguous_order_selection(
    application: QApplication, accepted: bool
) -> None:
    worker = ProjectCreationWorker(None, None)
    window = SimpleNamespace(worker=worker)
    seen_choices: list[str] = []

    def show_dialog(
        parent: object, title: str, label: str, choices: list[str], *args: object
    ) -> tuple[str, bool]:
        seen_choices.extend(choices)
        return choices[1], accepted

    worker.order_selection_requested.connect(
        lambda filename, choices: App.select_order(window, filename, choices)
    )
    unmatched = {
        4: (OrderLine(100, ("first",), 1), "first"),
        9: (OrderLine(200, ("second",), 2), "second"),
    }
    with patch("start_project.gui.QInputDialog.getItem", side_effect=show_dialog):
        selected = worker.select_order(
            Path("unmatched.pdf"), unmatched, load_quantity_patterns(QUANTITY_SETTINGS_FILE)
        )

    assert selected == (9 if accepted else None)
    assert len(seen_choices) == 3


@pytest.mark.parametrize("with_row", [True, False])
def test_gui_offers_skip_without_consuming_an_order(
    application: QApplication, with_row: bool,
) -> None:
    worker = ProjectCreationWorker(None, None)
    window = SimpleNamespace(worker=worker)
    worker.order_selection_requested.connect(
        lambda filename, choices: App.select_order(window, filename, choices)
    )
    unmatched = {4: (OrderLine(100, ("first",), 1), "first")} if with_row else {}
    with patch(
        "start_project.gui.QInputDialog.getItem",
        side_effect=lambda parent, title, label, choices, *args: (choices[-1], True),
    ):
        selected = worker.select_order(
            Path("information.pdf"), unmatched, load_quantity_patterns(QUANTITY_SETTINGS_FILE)
        )

    assert selected == "skip"
    assert len(unmatched) == int(with_row)


def test_gui_order_dialog_unblocks_worker_thread(
    application: QApplication, tmp_path: Path
) -> None:
    class SettingsStub(QWidget):
        def __init__(self) -> None:
            super().__init__()
            self.extract_attachments_checkbox = QCheckBox()
            self.extract_attachments_checkbox.setChecked(True)

    message_path = tmp_path / "order.msg"
    message_path.touch()
    patterns = load_quantity_patterns(QUANTITY_SETTINGS_FILE)
    selected_rows: list[int | None] = []
    results: list[tuple[bool, str]] = []

    def create_project(
        path: Path, *, reveal_after_creation: bool, folder_name: str | None,
    ) -> Path:
        path.unlink()
        return tmp_path / "project"

    def process_msg(*args: object, order_selector: object, **kwargs: object) -> int:
        assert callable(order_selector)
        unmatched = {7: (OrderLine(100, ("first",), 1), "first")}
        selected_rows.append(order_selector(Path("artwork.pdf"), unmatched, patterns))
        return 0

    with (
        patch("start_project.gui.SettingsTab", SettingsStub),
        patch("start_project.gui.load_settings", return_value={
            "save_message_path": "messages",
            "save_attachments_path": "attachments",
            "open_after_processing": False,
        }),
        patch("start_project.gui.create_project", side_effect=create_project),
        patch("start_project.gui.process_msg", side_effect=process_msg),
        patch(
            "start_project.gui.QInputDialog.getItem",
            side_effect=lambda parent, title, label, choices, *args: (choices[0], True),
        ),
    ):
        window = App()
        worker = ProjectCreationWorker(message_path, None, extract_attachments=True)
        window.worker = worker
        worker.order_selection_requested.connect(window.select_order)
        worker.attachment_processing_finished.connect(
            lambda success, message: results.append((success, message))
        )
        loop = QEventLoop()
        worker.finished.connect(loop.quit)
        QTimer.singleShot(5000, loop.quit)
        worker.start()
        loop.exec()
        if worker.isRunning():
            worker.complete_order_selection(None)
            worker.wait(2000)
            pytest.fail("Order-selection dialog did not unblock the worker thread")

    assert selected_rows == [7]
    assert results and results[0][0]
