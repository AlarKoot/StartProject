import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

pytest.importorskip("PySide6")

from PySide6.QtWidgets import QApplication

from start_project.gui import App, MessageDropArea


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
