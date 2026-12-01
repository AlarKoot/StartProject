# Start Project

Create a project folder from an Outlook `.msg` or `.eml` order message, then
optionally extract its attachments and check downloaded PDF files.

## Setup

```powershell
py -3 -m venv .venv
.venv\Scripts\python.exe -m pip install -e .
```

## Run

Drag an Outlook message onto `start_project.bat`, or run:

```powershell
.venv\Scripts\python.exe -m start_project "C:\path\to\order.msg"
```

The project settings are in `src/start_project/settings.json`. The supporting
message-processing and PDF-hash tools use the JSON settings beside their
modules in `src/start_project/`.

## Layout

- `src/start_project/` contains the installable Python package and its runtime
  settings.
- `start_project.bat` is a Windows drag-and-drop launcher.
- `.venv/` is the local virtual environment and is not part of the package.
