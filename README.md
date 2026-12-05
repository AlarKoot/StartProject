# Start Project

Create a project folder from an Outlook `.msg` or `.eml` order message, then
optionally extract its attachments and check downloaded PDF files.

## Setup

```powershell
py -3 -m pip install -e .
```

For development and test dependencies:

```powershell
py -3 -m pip install -e ".[test]"
```

## Run

Drag an Outlook message onto `start_project.bat`, or run:

```powershell
py -3 -m start_project "C:\path\to\order.msg"
```

<<<<<<< HEAD
## Run the GUI

From the project directory in PowerShell, install the GUI extra once:

```powershell
py -3 -m pip install -e ".[gui]"
```

Start the GUI with:

```powershell
py -3 -m start_project.gui
```

You can also start it with the installed command:

```powershell
start-project-gui
```

Drop one `.msg` or `.eml` file, or drag one Outlook message into the window,
then choose **Create project**. Message attachments and supported downloads are
saved to the configured attachments folder by default; uncheck the extraction
option in the GUI to skip this. Direct Outlook dragging depends on the client
providing a virtual message file; if it does not, save the message as `.msg` or
`.eml` and drop that file instead.

Use the GUI's **Settings** tab to set `save_message_path` and
`save_attachments_path`, along with the template and destination folders.
Both paths are relative to each project and can contain nested folders; for
example, `__\__ original files` is an `__ original files` folder inside `__`.
Attachments and files from supported downloadable links go to
`save_attachments_path`. The `download_file_types` list controls supported
link file types, and `extract_archives` enables extracting allowed files from
ZIP and 7-Zip archives. **Save settings** writes changes to
`src/start_project/settings.json`; archive extraction is enabled by default.
The GUI's logging checkbox updates the Eskaro FTP site's logging option.
`open_after_processing` controls whether the output folder opens when processing
finishes. `open_after_processing_path` can refer to `download_attachment_path`;
that configured project-relative folder is then opened.

FTP site settings are stored in `src/start_project/ftp_list.json`, grouped by
customer/site name. The existing connection is under `Eskaro`; add other
customer configurations as sibling groups. FTP credentials remain in the
Windows keyring.

The existing files folder is stored under `existing_files_folder`.

## Test

```powershell
py -3 -m pytest
```
=======
To use the drag-and-drop GUI, install the GUI extra and launch it:

```powershell
py -3 -m pip install -e ".[gui]"
py -3 -m start_project.gui
```

Drop one `.msg` or `.eml` message into the window, then choose **Create project**.
The installed `start-project-gui` command can also be used to open the GUI.

All application settings are in `src/start_project/settings.json`.
>>>>>>> f61f20a (Add GUI for project creation from Outlook messages and update dependencies)

## Test

```powershell
py -3 -m pytest
```

## Layout

- `src/start_project/` contains the installable Python package and its runtime
  settings.
- `start_project.bat` is a Windows drag-and-drop launcher.
