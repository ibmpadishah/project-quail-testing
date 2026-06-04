"""Safe Excel write utilities — atomic saves and file locking.

Prevents corruption from:
- Interrupted saves (process killed mid-write)
- Concurrent writes (two processes accessing the same file)
"""

import fcntl
import os
import tempfile
from contextlib import contextmanager
from typing import Generator

from openpyxl import Workbook, load_workbook


@contextmanager
def locked_excel(path: str) -> Generator[Workbook, None, None]:
    """Open an Excel workbook with an exclusive file lock and save atomically.

    Usage:
        with locked_excel("/path/to/file.xlsx") as wb:
            ws = wb["Sheet1"]
            ws["A1"] = "hello"
        # File is saved atomically on exit

    How it works:
    1. Acquires an exclusive lock on a .lock file (blocks if another process holds it)
    2. Loads the workbook for editing
    3. On successful exit, saves to a temp file first, then atomically replaces the original
    4. Releases the lock
    """
    lock_path = path + ".lock"
    lock_fd = open(lock_path, "w")

    try:
        # Acquire exclusive lock (blocks until available)
        fcntl.flock(lock_fd, fcntl.LOCK_EX)

        # Load workbook for editing
        wb = load_workbook(path)
        yield wb

        # Atomic save: write to temp file, then replace original
        dir_name = os.path.dirname(path)
        fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir=dir_name)
        os.close(fd)

        try:
            wb.save(tmp_path)
            os.replace(tmp_path, path)  # atomic on POSIX
        except Exception:
            # Clean up temp file on failure
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)
            raise

    finally:
        # Release lock
        fcntl.flock(lock_fd, fcntl.LOCK_UN)
        lock_fd.close()
