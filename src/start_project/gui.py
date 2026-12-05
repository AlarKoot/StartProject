"""PySide6 front end for creating projects from Outlook messages."""

from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtCore import QThread, Qt, Signal
from PySide6.QtGui import QCloseEvent, QDragEnterEvent, QDragMoveEvent, QDropEvent
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from .start_project import create_project


class MessageDropArea(QLabel):
    paths_dropped = Signal(list)

    def __init__(self) -> None:
        super().__init__("Drop one Outlook .msg or .eml message here")
        self.setAcceptDrops(True)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setMinimumHeight(140)
        self.setStyleSheet(
            "QLabel { border: 2px dashed #7b8794; border-radius: 8px; "
            "padding: 20px; }"
        )

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        urls = event.mimeData().urls()
        if urls and all(url.isLocalFile() for url in urls):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:
        urls = event.mimeData().urls()
        if urls and all(url.isLocalFile() for url in urls):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        urls = event.mimeData().urls()
        if urls and all(url.isLocalFile() for url in urls):
            self.paths_dropped.emit([url.toLocalFile() for url in urls])
            event.acceptProposedAction()
        else:
            event.ignore()


class ProjectCreationWorker(QThread):
    project_created = Signal(str)
    creation_failed = Signal(str)

    def __init__(self, message_path: Path) -> None:
        super().__init__()
        self.message_path = message_path

    def run(self) -> None:
        try:
            project_folder = create_project(self.message_path)
        except (OSError, ValueError) as error:
            self.creation_failed.emit(str(error))
        else:
            self.project_created.emit(str(project_folder))


class App(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.message_path: Path | None = None
        self.worker: ProjectCreationWorker | None = None

        self.setWindowTitle("Create Project")
        self.resize(520, 300)
        self.setMinimumSize(420, 260)

        body = QWidget()
        self.setCentralWidget(body)
        layout = QVBoxLayout(body)
        layout.addWidget(QLabel("Create a project folder from an order message"))

        self.drop_area = MessageDropArea()
        self.drop_area.paths_dropped.connect(self.handle_dropped_paths)
        layout.addWidget(self.drop_area)

        self.selected_message = QLabel("No message selected")
        self.selected_message.setWordWrap(True)
        layout.addWidget(self.selected_message)

        buttons = QHBoxLayout()
        self.choose_button = QPushButton("Choose message…")
        self.choose_button.clicked.connect(self.choose_message)
        buttons.addWidget(self.choose_button)
        self.create_button = QPushButton("Create project")
        self.create_button.setEnabled(False)
        self.create_button.clicked.connect(self.create_selected_project)
        buttons.addWidget(self.create_button)
        layout.addLayout(buttons)

        self.status = QLabel("Ready")
        self.status.setWordWrap(True)
        layout.addWidget(self.status)

    def choose_message(self) -> None:
        filename, _ = QFileDialog.getOpenFileName(
            self,
            "Select Outlook message",
            "",
            "Outlook messages (*.msg *.eml)",
        )
        if filename:
            self.select_message(filename)

    def handle_dropped_paths(self, paths: list[str]) -> None:
        if len(paths) != 1:
            self.clear_selection()
            self.status.setText("Drop one message at a time.")
            return
        self.select_message(paths[0])

    def select_message(self, filename: str) -> None:
        message_path = Path(filename)
        if message_path.suffix.casefold() not in {".msg", ".eml"}:
            self.clear_selection()
            self.status.setText("Choose an Outlook .msg or .eml message.")
            return
        if not message_path.is_file():
            self.clear_selection()
            self.status.setText(f"Message file not found: {message_path}")
            return

        self.message_path = message_path
        self.selected_message.setText(str(message_path))
        self.create_button.setEnabled(True)
        self.status.setStyleSheet("")
        self.status.setText("Ready to create project")

    def clear_selection(self) -> None:
        self.message_path = None
        self.selected_message.setText("No valid message selected")
        self.create_button.setEnabled(False)

    def create_selected_project(self) -> None:
        if self.message_path is None:
            return

        self.choose_button.setEnabled(False)
        self.create_button.setEnabled(False)
        self.drop_area.setEnabled(False)
        self.status.setText("Creating project…")

        self.worker = ProjectCreationWorker(self.message_path)
        self.worker.project_created.connect(self.project_created)
        self.worker.creation_failed.connect(self.creation_failed)
        self.worker.finished.connect(self.creation_finished)
        self.worker.start()

    def project_created(self, folder: str) -> None:
        self.message_path = None
        self.selected_message.setText("No message selected")
        self.status.setStyleSheet("color: #247a3c;")
        self.status.setText(f"Project created: {folder}")

    def creation_failed(self, error: str) -> None:
        self.status.setStyleSheet("color: #b42318;")
        self.status.setText(f"Could not create project: {error}")

    def creation_finished(self) -> None:
        self.worker = None
        self.choose_button.setEnabled(True)
        self.drop_area.setEnabled(True)
        self.create_button.setEnabled(self.message_path is not None)

    def closeEvent(self, event: QCloseEvent) -> None:
        if self.worker is not None and self.worker.isRunning():
            self.status.setText("Wait for project creation to finish before closing.")
            event.ignore()
            return
        event.accept()


def main() -> int:
    application = QApplication(sys.argv)
    window = App()
    window.show()
    return application.exec()


if __name__ == "__main__":
    raise SystemExit(main())
