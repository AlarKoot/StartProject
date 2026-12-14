"""Compatibility entry point for the file hash utility."""

import sys
from pathlib import Path

if not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from start_project.files.get_pdf_hash import (
    CRC32Computer as CRC32Computer,
    EXISTING_FILES_CONFIG as EXISTING_FILES_CONFIG,
    HEX_RE as HEX_RE,
    check_saved_files as check_saved_files,
    copy_matching_archived_files as copy_matching_archived_files,
    filename_has_crc32 as filename_has_crc32,
    main as main,
    pick_folder as pick_folder,
    process_file as process_file,
    read_existing_files_path as read_existing_files_path,
)


if __name__ == "__main__":
    main()
