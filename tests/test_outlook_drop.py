import os
import struct
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

pytest.importorskip("PySide6")

from PySide6.QtCore import QByteArray, QMimeData
from PySide6.QtWidgets import QApplication

from start_project.gui import App, MessageDropArea, ProjectCreationWorker
from start_project.outlook_drop import (
    FILE_DESCRIPTOR_A_SIZE,
    FILE_DESCRIPTOR_NAME_OFFSET,
    FILE_DESCRIPTOR_W_SIZE,
    virtual_message_from_mime_data,
)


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
    descriptor_size = FILE_DESCRIPTOR_W_SIZE if unicode_name else FILE_DESCRIPTOR_A_SIZE
    descriptor = bytearray(4 + descriptor_size * item_count)
    struct.pack_into("<I", descriptor, 0, item_count)
    if item_count:
        if unicode_name:
            encoding = "utf-16-le"
        else:
            encoding = "mbcs" if os.name == "nt" else "cp1252"
        encoded_name = filename.encode(encoding)
        name_start = 4 + FILE_DESCRIPTOR_NAME_OFFSET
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
    window.handle_message_payload_dropped("order.msg", b"outlook message")

    assert window.message_path is None
    assert window.message_payload == ("order.msg", b"outlook message")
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
