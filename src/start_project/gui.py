"""PySide6 front end for creating projects from Outlook messages."""

from __future__ import annotations

import json
import re
import sys
import tempfile
from contextlib import redirect_stderr, redirect_stdout
from email import policy
from email.parser import BytesParser
from io import StringIO
from pathlib import Path
from threading import Event
from typing import cast

import extract_msg
from PySide6.QtCore import QMimeData, QThread, Qt, Signal
from PySide6.QtGui import QCloseEvent, QDragEnterEvent, QDragMoveEvent, QDropEvent, QTextDocument
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QPlainTextEdit,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .ftp_settings import (
    DEFAULT_FTP_SITE,
    FTP_SETTINGS_FILE,
    load_ftp_site_settings,
    read_ftp_sites,
    validate_ftp_site,
)
from .get_pdf_from_msg import (
    OrderLine,
    OrderSelection,
    QuantityPatterns,
    possible_order_matches,
    process as process_msg,
)
from .messages.outlook_drop import descriptor_filename
from .start_project import (
    DEFAULT_DOWNLOAD_FILE_TYPES,
    SETTINGS_FILE,
    create_project,
    load_settings,
    normalize_download_file_types,
    open_after_processing_directory,
    project_folder_name_from_settings,
    read_message_subject,
    relative_project_path,
    reveal_project_folder,
    validate_project_folder_name,
)


WINDOWS_MIME_PREFIX = "application/x-qt-windows-mime"
FILE_DESCRIPTOR_FORMATS = ("FileGroupDescriptorW", "FileGroupDescriptor")
VIRTUAL_FILE_GROUP_FORMATS = {name.casefold() for name in FILE_DESCRIPTOR_FORMATS}
FILE_CONTENTS_FORMAT = "FileContents"
_FORMAT_PARAMETER = re.compile(r"^([^=]+)=(.*)$")


def read_message_body(message_path: Path) -> str:
    try:
        if message_path.suffix.casefold() == ".eml":
            with message_path.open("rb") as source:
                message = BytesParser(policy=policy.default).parse(source)
            part = message.get_body(preferencelist=("plain", "html"))
            if part is None:
                return ""
            content: object = part.get_content()  # pyright: ignore[reportUnknownMemberType, reportUnknownVariableType]
            if not isinstance(content, str):
                raise ValueError("The message body is not text.")
            if part.get_content_type() == "text/plain":
                return content
            html = content
        elif message_path.suffix.casefold() == ".msg":
            outlook_message = extract_msg.Message(str(message_path))
            try:
                body = outlook_message.body
                if body:
                    return body
                html_body = outlook_message.htmlBody
                if not html_body:
                    return ""
                try:
                    html = html_body.decode("utf-8")
                except UnicodeDecodeError:
                    html = html_body.decode(outlook_message.stringEncoding)
            finally:
                outlook_message.close()
        else:
            raise ValueError("Choose an Outlook .msg or .eml message.")
        document = QTextDocument()
        document.setHtml(html)
        return document.toPlainText()
    except (OSError, ValueError, LookupError, extract_msg.exceptions.ExMsgBaseException) as error:
        raise ValueError(f"Could not read message body '{message_path.name}': {error}") from error


def _normalize_preview_text(text: str) -> str:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    return re.sub(r"\n{2,}", "\n", normalized)


def save_edited_message(message_path: Path, text: str) -> Path:
    number = 1
    while True:
        suffix = "" if number == 1 else f" ({number})"
        destination = message_path.with_name(f"{message_path.stem}_edited{suffix}.txt")
        try:
            with destination.open("x", encoding="utf-8", newline="") as output:
                output.write(text)
            return destination
        except FileExistsError:
            number += 1


def _windows_format(format_name: str) -> tuple[str, int | None] | None:
    parts = format_name.split(";")
    if not parts or parts[0].casefold() != WINDOWS_MIME_PREFIX:
        return None

    parameters: dict[str, str] = {}
    for part in parts[1:]:
        match = _FORMAT_PARAMETER.match(part.strip())
        if match is not None:
            parameters[match.group(1).strip().casefold()] = (
                match.group(2).strip().strip('"')
            )

    native_name = parameters.get("value")
    if native_name is None:
        return None
    index_value = parameters.get("index")
    if index_value is None:
        return native_name, None
    try:
        return native_name, int(index_value)
    except ValueError:
        return None


def has_virtual_message(mime_data: QMimeData) -> bool:
    return any(
        parsed[0].casefold() in VIRTUAL_FILE_GROUP_FORMATS
        for format_name in mime_data.formats()
        if (parsed := _windows_format(format_name)) is not None
    )


def virtual_message_from_mime_data(mime_data: QMimeData) -> tuple[str, bytes]:
    formats = mime_data.formats()
    parsed_formats = [
        (format_name, _windows_format(format_name))
        for format_name in formats
    ]

    descriptor = next(
        (
            (format_name, native_name)
            for format_name, parsed in parsed_formats
            if parsed is not None
            for native_name, _ in (parsed,)
            if native_name.casefold() == "filegroupdescriptorw"
        ),
        None,
    )
    unicode_name = descriptor is not None
    if descriptor is None:
        descriptor = next(
            (
                (format_name, native_name)
                for format_name, parsed in parsed_formats
                if parsed is not None
                for native_name, _ in (parsed,)
                if native_name.casefold() == "filegroupdescriptor"
            ),
            None,
        )
    if descriptor is None:
        raise ValueError(
            "Outlook did not provide a message file. Save it as .msg or .eml, "
            "then drop the saved file."
        )

    filename = descriptor_filename(
        bytes(mime_data.data(descriptor[0]).data()),
        unicode_name=unicode_name,
    )
    content_formats = [
        (format_name, index)
        for format_name, parsed in parsed_formats
        if parsed is not None
        for native_name, index in (parsed,)
        if native_name.casefold() == FILE_CONTENTS_FORMAT.casefold()
    ]
    if not content_formats:
        raise ValueError("Outlook did not provide the message contents.")

    advertised_indexes = {
        index for _, index in content_formats if index is not None
    }
    has_unindexed_contents = any(
        index is None for _, index in content_formats
    )
    if has_unindexed_contents and 0 not in advertised_indexes:
        content_formats.append(
            (
                f'{WINDOWS_MIME_PREFIX};value="{FILE_CONTENTS_FORMAT}";index=0',
                0,
            )
        )

    content_formats.sort(
        key=lambda item: (
            0 if item[1] == 0 else 1 if item[1] is None else item[1] + 2
        )
    )
    for format_name, _ in content_formats:
        content = bytes(mime_data.data(format_name).data())
        if content:
            return filename, content

    available_indexes = ", ".join(
        str(index) for index in sorted(advertised_indexes)
    )
    if not available_indexes:
        available_indexes = "unindexed"
    raise ValueError(
        "Outlook advertised message contents but returned no data "
        f"(FileContents indexes: {available_indexes})."
    )


class MessageDropArea(QLabel):
    paths_dropped = Signal(list)
    message_payload_dropped = Signal(str, bytes)
    drop_rejected = Signal(str)

    def __init__(self) -> None:
        super().__init__("Drop one Outlook message or .msg/.eml file here")
        self.setAcceptDrops(True)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setMinimumHeight(140)
        self.setStyleSheet(
            "QLabel { border: 2px dashed #7b8794; border-radius: 8px; "
            "padding: 20px; }"
        )

    @staticmethod
    def can_accept(mime_data: QMimeData) -> bool:
        urls = mime_data.urls()
        return (
            (bool(urls) and all(url.isLocalFile() for url in urls))
            or has_virtual_message(mime_data)
            or mime_data.hasText()
            or mime_data.hasHtml()
        )

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if self.can_accept(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event: QDragMoveEvent) -> None:
        if self.can_accept(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        mime_data = event.mimeData()
        urls = mime_data.urls()
        if urls and all(url.isLocalFile() for url in urls):
            self.paths_dropped.emit([url.toLocalFile() for url in urls])
            event.acceptProposedAction()
        elif has_virtual_message(mime_data):
            try:
                filename, content = virtual_message_from_mime_data(mime_data)
            except ValueError as error:
                self.drop_rejected.emit(str(error))
                event.acceptProposedAction()
            else:
                self.message_payload_dropped.emit(filename, content)
                event.acceptProposedAction()
        else:
            self.drop_rejected.emit(
                "Outlook did not provide a .msg or .eml file. Save the message "
                "as a file, then drop it here."
            )
            event.ignore()


class ProjectCreationWorker(QThread):
    project_created = Signal(str)
    creation_failed = Signal(str)
    message_save_failed = Signal(str)
    attachment_processing_finished = Signal(bool, str)
    order_selection_requested = Signal(str, list)

    def __init__(
        self,
        message_path: Path | None,
        message_payload: tuple[str, bytes] | None,
        extract_attachments: bool = False,
        edited_message: str | None = None,
        folder_name: str | None = None,
    ) -> None:
        super().__init__()
        self.message_path = message_path
        self.message_payload = message_payload
        self.extract_attachments = extract_attachments
        self.edited_message = edited_message
        self.folder_name = folder_name
        self._selection_ready = Event()
        self._selection_index: int | None = None

    def select_order(
        self,
        pdf: Path,
        unmatched: dict[int, tuple[OrderLine, str]],
        patterns: QuantityPatterns,
    ) -> OrderSelection:
        row_ids = list(unmatched)
        candidates = possible_order_matches(pdf, unmatched, patterns)
        choices = [
            f"{number}. {unmatched[row_id][0].quantity} {patterns.destination} - "
            f"{unmatched[row_id][1]}"
            f"{' (filename candidate)' if row_id in candidates else ''}"
            for number, row_id in enumerate(row_ids, start=1)
        ]
        choices.append("Skip this file")
        self._selection_index = None
        self._selection_ready.clear()
        self.order_selection_requested.emit(pdf.name, choices)
        self._selection_ready.wait()
        if self._selection_index is None:
            return None
        if self._selection_index == len(row_ids):
            return "skip"
        return row_ids[self._selection_index]

    def complete_order_selection(self, index: int | None) -> None:
        self._selection_index = index
        self._selection_ready.set()

    def run(self) -> None:
        try:
            settings = load_settings()
            save_message_path = relative_project_path(
                str(settings["save_message_path"])
            )
            save_attachments_path = relative_project_path(
                str(settings["save_attachments_path"]),
                "save_attachments_path",
            )
            if self.message_payload is not None:
                filename, content = self.message_payload
                with tempfile.TemporaryDirectory(prefix="start-project-") as directory:
                    message_path = Path(directory) / filename
                    message_path.write_bytes(content)
                    project_folder = create_project(
                        message_path,
                        reveal_after_creation=False,
                        folder_name=self.folder_name,
                    )
                    message_was_moved = not message_path.exists()
            elif self.message_path is not None:
                filename = self.message_path.name
                project_folder = create_project(
                    self.message_path,
                    reveal_after_creation=False,
                    folder_name=self.folder_name,
                )
                message_was_moved = not self.message_path.exists()
            else:
                raise ValueError("No Outlook message is selected.")
        except (OSError, ValueError) as error:
            self.creation_failed.emit(str(error))
        else:
            saved_message = project_folder / save_message_path / filename
            edited_message_path = None
            if self.edited_message is not None:
                try:
                    edited_message_path = save_edited_message(saved_message, self.edited_message)
                except OSError as error:
                    self.message_save_failed.emit(
                        f"Project created at {project_folder}, but the edited message "
                        f"could not be saved: {error}. Copy your edits before closing."
                    )
                    return
            self.project_created.emit(str(project_folder))
            if self.extract_attachments:
                if not message_was_moved:
                    self.attachment_processing_finished.emit(
                        True,
                        "Message already exists in this project; attachment "
                        "extraction was skipped.",
                    )
                else:
                    try:
                        output_directory = project_folder / save_attachments_path
                        stdout = StringIO()
                        stderr = StringIO()
                        with redirect_stdout(stdout), redirect_stderr(stderr):
                            result = process_msg(
                                saved_message,
                                dry_run=False,
                                output_dir=output_directory,
                                order_selector=self.select_order,
                                quantity_text_path=edited_message_path,
                            )
                        if result != 0:
                            details = (
                                stderr.getvalue().strip()
                                or stdout.getvalue().strip()
                            )
                            raise ValueError(
                                details or f"Message processing returned {result}."
                            )
                    except (OSError, ValueError) as error:
                        self.attachment_processing_finished.emit(
                            False,
                            "Project created, but message processing did not complete: "
                            f"{error}",
                        )
                    else:
                        archive_matches = [
                            line for line in stdout.getvalue().splitlines()
                            if line.startswith(("CRC32:", "Copied existing archived file "))
                        ]
                        self.attachment_processing_finished.emit(
                            True,
                            f"Message attachments and downloads saved to: "
                            f"{output_directory}"
                            + ("\n" + "\n".join(archive_matches) if archive_matches else ""),
                        )
            if cast(bool, settings["open_after_processing"]):
                reveal_project_folder(
                    open_after_processing_directory(project_folder, settings)
                )


class SettingsTab(QWidget):
    PATH_SETTING_KEYS = (
        "template_folder",
        "working_folder",
        "archive_folder",
    )

    def __init__(
        self,
        settings_path: Path = SETTINGS_FILE,
        ftp_settings_path: Path = FTP_SETTINGS_FILE,
    ) -> None:
        super().__init__()
        self.settings_path = settings_path
        self.ftp_settings_path = ftp_settings_path
        self.path_fields: dict[str, QLineEdit] = {}

        layout = QVBoxLayout(self)
        form = QFormLayout()
        for key, label in (
            ("template_folder", "Template folder"),
            ("working_folder", "Working folder"),
            ("archive_folder", "Archive folder"),
        ):
            field, browse_button = self._create_folder_field(key)
            row = QWidget()
            row_layout = QHBoxLayout(row)
            row_layout.setContentsMargins(0, 0, 0, 0)
            row_layout.addWidget(field)
            row_layout.addWidget(browse_button)
            form.addRow(label, row)

        self.save_message_path_field = QLineEdit()
        self.save_message_path_field.setPlaceholderText(
            r"Relative path, e.g. __\__ original files"
        )
        form.addRow("Save message path", self.save_message_path_field)
        self.save_attachments_path_field = QLineEdit()
        self.save_attachments_path_field.setPlaceholderText(
            r"Relative path, e.g. __\__ original files"
        )
        form.addRow("Save attachments path", self.save_attachments_path_field)
        self.save_attachment_types_field = QLineEdit()
        self.save_attachment_types_field.setPlaceholderText(
            ", ".join(DEFAULT_DOWNLOAD_FILE_TYPES)
        )
        form.addRow("Download file types", self.save_attachment_types_field)
        self.extract_attachments_checkbox = QCheckBox(
            "Save attachments and process downloadable links"
        )
        form.addRow("Message processing", self.extract_attachments_checkbox)
        self.extract_saved_archives_checkbox = QCheckBox("Extract downloaded archives")
        form.addRow("Archives", self.extract_saved_archives_checkbox)
        self.logging_checkbox = QCheckBox("Enable logging")
        form.addRow("Logging", self.logging_checkbox)
        layout.addLayout(form)

        self.status = QLabel()
        self.status.setWordWrap(True)
        layout.addWidget(self.status)

        self.save_button = QPushButton("Save settings")
        self.save_button.clicked.connect(self.save_settings)
        layout.addWidget(self.save_button)
        layout.addStretch()

        self.load_settings()

    def _create_folder_field(self, key: str) -> tuple[QLineEdit, QPushButton]:
        field = QLineEdit()
        field.setClearButtonEnabled(True)
        browse_button = QPushButton("Browse…")
        browse_button.clicked.connect(
            lambda _checked=False, target=field, setting=key: self.browse_folder(
                target, setting
            )
        )
        self.path_fields[key] = field
        return field, browse_button

    def browse_folder(self, field: QLineEdit, setting: str) -> None:
        folder = QFileDialog.getExistingDirectory(
            self,
            f"Select {setting.replace('_', ' ')}",
            field.text(),
        )
        if folder:
            field.setText(folder)

    def _read_settings(self) -> dict[str, object]:
        try:
            settings: object = json.loads(
                self.settings_path.read_text(encoding="utf-8")
            )
        except OSError as error:
            raise ValueError(
                f"Could not read settings file '{self.settings_path}': {error}"
            ) from error
        except json.JSONDecodeError as error:
            raise ValueError(
                f"Invalid JSON in settings file '{self.settings_path}': {error}"
            ) from error

        if not isinstance(settings, dict):
            raise ValueError(
                f"Settings file '{self.settings_path}' must contain a JSON object."
            )
        settings = cast(dict[str, object], settings)
        if "working_folder" not in settings and "destination_folder" in settings:
            settings["working_folder"] = settings["destination_folder"]
        if "archive_folder" not in settings and "existing_files_folder" in settings:
            settings["archive_folder"] = settings["existing_files_folder"]
        for key in self.PATH_SETTING_KEYS:
            value = settings.get(key)
            if not isinstance(value, str) or not value.strip():
                raise ValueError(f"Setting '{key}' must be a non-empty string.")

        normalized_settings = load_settings(self.settings_path)
        settings["read_message_data_by_default"] = normalized_settings[
            "read_message_data_by_default"
        ]
        settings["save_message_path"] = normalized_settings["save_message_path"]
        settings["save_attachments_path"] = normalized_settings[
            "save_attachments_path"
        ]
        settings.pop("download_file_types", None)
        settings["save_attachment_types"] = normalized_settings["save_attachment_types"]
        settings["extract_saved_archives"] = normalized_settings["extract_saved_archives"]

        ftp_settings = load_ftp_site_settings(self.ftp_settings_path)
        logging = ftp_settings.get("logging", "Off")
        if not isinstance(logging, str) or logging.casefold() not in {"on", "off"}:
            raise ValueError(
                f"FTP setting '{DEFAULT_FTP_SITE}.logging' must be 'On' or 'Off'."
            )
        settings["logging"] = logging
        return settings

    def load_settings(self) -> None:
        try:
            settings = self._read_settings()
        except ValueError as error:
            self._show_status(f"Could not load settings: {error}", error=True)
            self.save_button.setEnabled(False)
            return

        for key, field in self.path_fields.items():
            field.setText(str(settings[key]))
        self.save_message_path_field.setText(str(settings["save_message_path"]))
        self.save_attachments_path_field.setText(
            str(settings["save_attachments_path"])
        )
        self.save_attachment_types_field.setText(
            ", ".join(cast(list[str], settings["save_attachment_types"]))
        )
        self.extract_attachments_checkbox.setChecked(
            cast(bool, settings["read_message_data_by_default"])
        )
        self.extract_saved_archives_checkbox.setChecked(
            cast(bool, settings["extract_saved_archives"])
        )
        self.logging_checkbox.setChecked(
            str(settings.get("logging", "On")).casefold() == "on"
        )
        self.save_button.setEnabled(True)
        self._show_status("Settings loaded")

    def save_settings(self) -> None:
        values: dict[str, object] = {
            key: field.text().strip()
            for key, field in self.path_fields.items()
        }
        values["save_message_path"] = self.save_message_path_field.text().strip()
        values["save_attachments_path"] = (
            self.save_attachments_path_field.text().strip()
        )
        raw_file_types = [
            item.strip()
            for item in self.save_attachment_types_field.text().split(",")
            if item.strip()
        ]
        values["read_message_data_by_default"] = (
            self.extract_attachments_checkbox.isChecked()
        )
        try:
            values["save_attachment_types"] = normalize_download_file_types(
                raw_file_types
            )
        except ValueError as error:
            self._show_status(str(error), error=True)
            return
        values["extract_saved_archives"] = self.extract_saved_archives_checkbox.isChecked()
        values["logging"] = "On" if self.logging_checkbox.isChecked() else "Off"
        for key in (*self.PATH_SETTING_KEYS, "save_message_path", "save_attachments_path"):
            if not str(values[key]).strip():
                self._show_status(
                    f"Setting '{key}' must be a non-empty value.",
                    error=True,
                )
                return

        try:
            relative_project_path(str(values["save_message_path"]))
            relative_project_path(
                str(values["save_attachments_path"]),
                "save_attachments_path",
            )
        except ValueError as error:
            self._show_status(str(error), error=True)
            return

        temporary_paths: list[Path] = []
        try:
            settings = self._read_settings()
            settings.update(values)
            settings.pop("download_message_path", None)
            settings.pop("download_attachment_path", None)
            settings.pop("destination_folder", None)
            settings.pop("existing_files_folder", None)
            settings.pop("download_attachment_types", None)
            settings.pop("extract_archives", None)
            settings.pop("message_subfolder", None)
            settings.pop("logging", None)

            ftp_sites = read_ftp_sites(self.ftp_settings_path)
            ftp_site = ftp_sites.get(DEFAULT_FTP_SITE)
            if ftp_site is None:
                raise ValueError(f"FTP site '{DEFAULT_FTP_SITE}' is not configured.")
            ftp_site["logging"] = values["logging"]
            validate_ftp_site(ftp_site, DEFAULT_FTP_SITE)

            for target_path, data in (
                (self.settings_path, settings),
                (self.ftp_settings_path, ftp_sites),
            ):
                with tempfile.NamedTemporaryFile(
                    mode="w",
                    encoding="utf-8",
                    dir=target_path.parent,
                    prefix=f".{target_path.name}.",
                    suffix=".tmp",
                    delete=False,
                ) as temporary_file:
                    temporary_path = Path(temporary_file.name)
                    temporary_paths.append(temporary_path)
                    json.dump(data, temporary_file, ensure_ascii=False, indent=2)
                    temporary_file.write("\n")
            load_settings(temporary_paths[0])
            load_ftp_site_settings(temporary_paths[1])
            temporary_paths[0].replace(self.settings_path)
            temporary_paths[1].replace(self.ftp_settings_path)
        except (OSError, ValueError, TypeError) as error:
            self._show_status(f"Could not save settings: {error}", error=True)
        else:
            self._show_status("Settings saved")
        finally:
            for temporary_path in temporary_paths:
                if temporary_path.exists():
                    temporary_path.unlink()

    def _show_status(self, message: str, *, error: bool = False) -> None:
        color = "#b42318" if error else "#247a3c"
        self.status.setStyleSheet(f"color: {color};")
        self.status.setText(message)


class App(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.message_path: Path | None = None
        self.message_payload: tuple[str, bytes] | None = None
        self.worker: ProjectCreationWorker | None = None

        self.setWindowTitle("Create Project")
        self.resize(900, 750)
        self.setMinimumSize(560, 520)
        self.settings_tab = SettingsTab()

        body = QWidget()
        self.setCentralWidget(body)
        layout = QVBoxLayout(body)
        self.tabs = QTabWidget()
        layout.addWidget(self.tabs)

        self.extract_attachments_checkbox = (
            self.settings_tab.extract_attachments_checkbox
        )
        project_tab = QWidget()
        project_layout = QVBoxLayout(project_tab)
        project_layout.addWidget(
            QLabel("Create a project folder from an order message")
        )
        self.drop_area = MessageDropArea()
        self.drop_area.paths_dropped.connect(self.handle_dropped_paths)
        self.drop_area.message_payload_dropped.connect(
            self.handle_message_payload_dropped
        )
        self.drop_area.drop_rejected.connect(self.handle_drop_rejected)
        project_layout.addWidget(self.drop_area)

        self.selected_message = QLabel("No message selected")
        self.selected_message.setWordWrap(True)
        project_layout.addWidget(self.selected_message)

        project_layout.addWidget(QLabel("Project folder name"))
        self.folder_name_field = QLineEdit()
        self.folder_name_field.setPlaceholderText("Project folder name")
        self.folder_name_field.setEnabled(False)
        project_layout.addWidget(self.folder_name_field)

        project_layout.addWidget(QLabel("Message text (edit before creating the project)"))
        self.message_editor = QPlainTextEdit()
        self.message_editor.setPlaceholderText("The selected message text will appear here.")
        self.message_editor.setEnabled(False)
        self.message_editor.setMinimumHeight(240)
        project_layout.addWidget(self.message_editor, 1)

        buttons = QHBoxLayout()
        self.choose_button = QPushButton("Choose message…")
        self.choose_button.clicked.connect(self.choose_message)
        buttons.addWidget(self.choose_button)
        self.create_button = QPushButton("Create project")
        self.create_button.setEnabled(False)
        self.create_button.clicked.connect(self.create_selected_project)
        buttons.addWidget(self.create_button)
        project_layout.addLayout(buttons)

        self.status = QLabel("Ready")
        self.status.setWordWrap(True)
        project_layout.addWidget(self.status)
        self.tabs.addTab(project_tab, "Create project")
        self.tabs.addTab(self.settings_tab, "Settings")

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

    def handle_message_payload_dropped(self, filename: str, content: bytes) -> None:
        self.clear_selection()
        try:
            with tempfile.TemporaryDirectory(prefix="start-project-preview-") as directory:
                message_path = Path(directory) / Path(filename).name
                message_path.write_bytes(content)
                self.populate_message_preview(message_path)
        except (OSError, ValueError) as error:
            self.status.setText(str(error))
            return
        self.message_payload = (filename, content)
        self.selected_message.setText(f"{filename} (from Outlook)")
        self.create_button.setEnabled(True)

    def handle_drop_rejected(self, reason: str) -> None:
        self.clear_selection()
        self.status.setText(reason)

    def select_message(self, filename: str) -> None:
        self.clear_selection()
        message_path = Path(filename)
        if message_path.suffix.casefold() not in {".msg", ".eml"}:
            self.status.setText("Choose an Outlook .msg or .eml message.")
            return
        if not message_path.is_file():
            self.status.setText(f"Message file not found: {message_path}")
            return

        try:
            self.populate_message_preview(message_path)
        except ValueError as error:
            self.status.setText(str(error))
            return
        self.message_path = message_path
        self.selected_message.setText(str(message_path))
        self.create_button.setEnabled(True)

    def populate_message_preview(self, message_path: Path) -> None:
        body = _normalize_preview_text(read_message_body(message_path))
        self.message_editor.setPlainText(body)
        self.message_editor.setEnabled(True)
        self.folder_name_field.setEnabled(True)
        try:
            subject = read_message_subject(message_path)
            folder_name = project_folder_name_from_settings(subject, load_settings())
        except (OSError, ValueError) as error:
            self.status.setText(f"Could not suggest a project folder name: {error}")
        else:
            self.folder_name_field.setText(folder_name)
            self.status.setStyleSheet("")
            self.status.setText("Ready to create project")

    def clear_selection(self) -> None:
        self.message_path = None
        self.message_payload = None
        self.message_editor.clear()
        self.message_editor.setEnabled(False)
        self.folder_name_field.clear()
        self.folder_name_field.setEnabled(False)
        self.selected_message.setText("No valid message selected")
        self.create_button.setEnabled(False)

    def create_selected_project(self) -> None:
        if self.message_path is None and self.message_payload is None:
            return

        try:
            folder_name = validate_project_folder_name(self.folder_name_field.text())
        except ValueError as error:
            self.status.setText(str(error))
            return

        self.choose_button.setEnabled(False)
        self.create_button.setEnabled(False)
        self.drop_area.setEnabled(False)
        self.extract_attachments_checkbox.setEnabled(False)
        self.tabs.setEnabled(False)
        self.status.setText("Creating project…")

        self.worker = ProjectCreationWorker(
            self.message_path,
            self.message_payload,
            self.extract_attachments_checkbox.isChecked(),
            self.message_editor.toPlainText(),
            folder_name,
        )
        self.worker.project_created.connect(self.project_created)
        self.worker.creation_failed.connect(self.creation_failed)
        self.worker.message_save_failed.connect(self.message_save_failed)
        self.worker.order_selection_requested.connect(self.select_order)
        self.worker.attachment_processing_finished.connect(
            self.attachment_processing_finished
        )
        self.worker.finished.connect(self.creation_finished)
        self.worker.start()

    def select_order(self, filename: str, choices: list[str]) -> None:
        worker = self.worker
        if worker is None:
            return
        selection: int | None = None
        try:
            selected, accepted = QInputDialog.getItem(
                self, "Match PDF to order", f"Select an order row for {filename}:",
                choices, 0, False,
            )
            if accepted:
                selection = choices.index(selected)
        finally:
            worker.complete_order_selection(selection)

    def project_created(self, folder: str) -> None:
        self.clear_selection()
        self.status.setStyleSheet("color: #247a3c;")
        self.status.setText(f"Project created: {folder}")

    def creation_failed(self, error: str) -> None:
        self.status.setStyleSheet("color: #b42318;")
        self.status.setText(f"Could not create project: {error}")

    def message_save_failed(self, error: str) -> None:
        self.status.setStyleSheet("color: #b42318;")
        self.status.setText(error)

    def attachment_processing_finished(self, success: bool, message: str) -> None:
        color = "#247a3c" if success else "#b42318"
        self.status.setStyleSheet(f"color: {color};")
        self.status.setText(message)

    def creation_finished(self) -> None:
        self.worker = None
        self.choose_button.setEnabled(True)
        self.drop_area.setEnabled(True)
        self.extract_attachments_checkbox.setEnabled(True)
        self.tabs.setEnabled(True)
        self.create_button.setEnabled(
            self.message_path is not None or self.message_payload is not None
        )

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
