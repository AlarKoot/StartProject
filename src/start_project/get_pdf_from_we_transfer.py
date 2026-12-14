"""Compatibility entry point for the WeTransfer downloader."""

import sys
from pathlib import Path

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from start_project.downloads.get_pdf_from_we_transfer import main


if __name__ == "__main__":
    raise SystemExit(main())
