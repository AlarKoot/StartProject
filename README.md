# Start Project

Create a project folder from an Outlook `.msg` or `.eml` order message, then
optionally extract its attachments and check downloaded PDF files.

## Setup

On Windows, install a standard (non-free-threaded) Python 3.14, then from the
project directory create an isolated environment and install the application,
GUI, and test dependencies:

```powershell
py -3.14 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e ".[gui,test]"
```

This installs the runtime dependencies (`extract-msg`, `keyring`, `openpyxl`,
and `py7zr`), the GUI dependency (`PySide6`), and `pytest`. The dependency
versions are defined in `pyproject.toml`. Select `.venv\Scripts\python.exe` as
the interpreter in VS Code. Use the same environment for installation and
running the project; `py -3` can select a different Python installation.

Python 3.15 may require Microsoft C++ Build Tools to build dependencies without
prebuilt wheels; Python 3.14 avoids that requirement for the tested setup.

## Run

Drag an Outlook message onto `start_project.bat` (which uses `.venv` when
present), or run:

```powershell
.\.venv\Scripts\python.exe -m start_project "C:\path\to\order.msg"
```

When `read_message_data_by_default` is enabled, both launchers save attachments
and check their CRC32 against the archive. `open_after_processing` controls
whether the configured output folder opens.
The GUI prompts for an order row when a PDF cannot be matched automatically.
Choose **Skip this file** (or press Enter in the command line) to leave an
informational PDF without a quantity; it is still included in the CRC check.
Extra quantity rows are ignored once all PDFs have been processed.
Standalone quantities and totals (such as `Kokku - 2000tki`) are offered for
manual selection rather than assigned automatically. Standalone quantities
show their message line number.

`quantity_source` in `settings.json` is a Python regular expression matching a
number and its unit. It must contain a named `(?P<quantity>...)` group for the
number; matching is case-insensitive. Include the `quantity_destination` unit
among its alternatives. Quantities must be positive integers. The supplied
pattern accepts numbers with
optional space or comma thousands separators (for example, `1 000 pcs` or
`1,000 tk`); groups after a separator must contain three digits. Fractional
quantities are not supported. JSON requires backslashes in the pattern to be
escaped as `\\`. Use scoped flags such as `(?i:...)`, not `(?i...)`.

## Run the GUI

From the project directory in PowerShell:

```powershell
.\.venv\Scripts\python.exe -m start_project.gui
```

Or use the installed command:

```powershell
.\.venv\Scripts\start-project-gui.exe
```

The included Windows shortcut uses an absolute path. If the project is moved
or cloned elsewhere, update its target to that project's
`.venv\Scripts\pythonw.exe`, its arguments to `-m start_project.gui`, and its
working directory to the project directory.

Drop one `.msg` or `.eml` file, or drag one Outlook message into the window,
review or edit the suggested project folder name and message text, then choose
**Create project**. The folder name must be a valid Windows folder name, not a
path; the message subject must still start with a seven-digit project ID.
The edited text is saved as UTF-8 beside the original message as
`<message name>_edited.txt`; if that file already exists, a numbered name is
used instead. The original message remains unchanged and is used for attachments
and download links. For `.msg` orders, quantity lookup uses the edited text,
not the original message or attached spreadsheets. Eskaro product codes still
come from the original message, but their quantities come from the edited text.
`.eml` processing currently saves attachments and downloads without automatically
assigning quantities.
Message attachments and supported downloads are
saved to the configured attachments folder by default; uncheck **Save
attachments and process downloadable links** in the Settings tab to skip this.
Direct Outlook dragging depends on the client providing a virtual message
file; if it does not, save the message as `.msg` or `.eml` and drop that file
instead.
Hidden and inline message-body images, such as signature logos, are not saved;
ordinary image attachments are retained.

Use the GUI's **Settings** tab to set `save_message_path` and
`save_attachments_path`, along with `template_folder` and `working_folder`.
Both paths are relative to each project and can contain nested folders; for
example, `__\__ original files` is an `__ original files` folder inside `__`.
Attachments and files from supported downloadable links go to
`save_attachments_path`. The `save_attachment_types` list controls supported
link file types, and `extract_saved_archives` enables extracting allowed files from
ZIP and 7-Zip archives. **Save settings** writes changes to
`src/start_project/settings.json`; archive extraction is enabled by default.
The attachment-processing checkbox is also saved there as
`read_message_data_by_default`.
The GUI's logging checkbox updates the Eskaro FTP site's logging option.
`open_after_processing` controls whether the output folder opens when processing
finishes. `open_after_processing_path` can refer to `save_attachments_path`;
that configured project-relative folder is then opened.
Client name mappings, suffixes, and `client_name_exceptions` used for suggested
project folder names are stored separately in `src/start_project/clients.json`.
Each `client_names` source is a case-insensitive regular expression matched at
the start of the client name; a match cannot end in the middle of an alphanumeric
word.

FTP site settings are stored in `src/start_project/ftp_list.json`, grouped by
customer/site name. The existing connection is under `Eskaro`; add other
customer configurations as sibling groups. FTP credentials remain in the
Windows keyring.

The existing files folder is stored under `archive_folder`.
After saving attachments and downloads, the application computes their CRC32
and searches archive filenames recursively. Matching archived files are copied
into an `ExistingFiles` folder under the attachments folder; the corresponding
newly saved files are removed after the copies succeed. Files without a match
are kept with their CRC32 added to the filename, and the GUI displays the
results.

## Test

```powershell
.\.venv\Scripts\python.exe -m pytest
```

## Layout

- `src/start_project/` contains the application entry points and runtime settings.
- `src/start_project/messages/` contains message and Outlook descriptor handling.
- `src/start_project/files/` contains archive and file-processing utilities.
- `src/start_project/downloads/` contains shared-file download providers.
- `gui.py` handles Qt drag-and-drop; `messages/outlook_drop.py` decodes Outlook
  file descriptors without requiring Qt.
- The original downloader and hash script paths remain as compatibility
  entry points.
- `start_project.bat` is a Windows drag-and-drop launcher.

The `outlook_drop` settings contain the binary descriptor layout used by
Outlook and its accepted message suffixes. The layout values must match the
Windows format; the application supports `.msg` and `.eml` messages.
