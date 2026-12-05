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

To use the drag-and-drop GUI, install the GUI extra and launch it:

```powershell
py -3 -m pip install -e ".[gui]"
py -3 -m start_project.gui
```

Drop one `.msg` or `.eml` message into the window, then choose **Create project**.
The installed `start-project-gui` command can also be used to open the GUI.

All application settings are in `src/start_project/settings.json`.

## Test

```powershell
py -3 -m pytest
```

## Layout

- `src/start_project/` contains the installable Python package and its runtime
  settings.
- `start_project.bat` is a Windows drag-and-drop launcher.
