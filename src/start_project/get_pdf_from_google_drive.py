"""Compatibility entry point for the Google Drive downloader."""

import sys
from pathlib import Path

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from start_project.downloads.get_pdf_from_google_drive import main


if __name__ == "__main__":
    raise SystemExit(main())
