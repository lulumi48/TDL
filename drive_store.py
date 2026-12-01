"""Store the online database as a private file owned by the Google Drive account."""

import hashlib
import json
import os
import re
import sqlite3
import tempfile
from contextlib import closing, contextmanager
from pathlib import Path
from threading import RLock

from google.auth.exceptions import GoogleAuthError
from google.auth.transport.requests import AuthorizedSession
from google.oauth2.credentials import Credentials
from requests import RequestException

DRIVE_SCOPE = "https://www.googleapis.com/auth/drive.file"
DRIVE_API = "https://www.googleapis.com/drive/v3/files"
UPLOAD_API = "https://www.googleapis.com/upload/drive/v3/files"
SQLITE_MIME = "application/vnd.sqlite3"


class StorageUnavailable(RuntimeError):
    """The authoritative database is unavailable or its last write is uncertain."""


def connect(path):
    conn = sqlite3.connect(path, timeout=15)
    conn.row_factory = sqlite3.Row
    return conn


class Database:
    def __init__(self, path, file_id=None, credentials=None):
        self.path = Path(path)
        self.file_id = file_id
        self.http = AuthorizedSession(credentials) if credentials else None
        self.lock = RLock()
        self.reload_required = bool(file_id)
        self.path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)

    @classmethod
    def from_environment(cls, path, production):
        if not production:
            return cls(path)
        file_id = os.environ.get("TDL_DRIVE_FILE_ID", "")
        if not re.fullmatch(r"[A-Za-z0-9_-]+", file_id):
            raise RuntimeError("Set TDL_DRIVE_FILE_ID to the private Drive database ID.")
        try:
            info = json.loads(os.environ["TDL_DRIVE_CREDENTIALS"])
            credentials = Credentials.from_authorized_user_info(info, [DRIVE_SCOPE])
        except (KeyError, ValueError, TypeError):
            raise RuntimeError("Set TDL_DRIVE_CREDENTIALS to the authorized user JSON.") from None
        return cls(path, file_id, credentials)

    def _download(self):
        response = self.http.get(
            f"{DRIVE_API}/{self.file_id}", params={"alt": "media"}, timeout=(8, 30)
        )
        response.raise_for_status()
        return response.content

    def _upload(self, path):
        content = path.read_bytes()
        try:
            response = self.http.patch(
                f"{UPLOAD_API}/{self.file_id}",
                params={"uploadType": "media"},
                data=content,
                headers={"Content-Type": SQLITE_MIME},
                timeout=(8, 30),
            )
            response.raise_for_status()
        except (RequestException, GoogleAuthError):
            # An interrupted response can follow a successful commit on Drive.
            if hashlib.sha256(self._download()).digest() != hashlib.sha256(content).digest():
                raise

    def _restore(self, staging):
        staging.write_bytes(self._download())
        with closing(connect(staging)) as conn:
            if conn.execute("PRAGMA quick_check").fetchone()[0] != "ok":
                raise StorageUnavailable("Invalid SQLite file on Google Drive.")
            if not conn.execute("SELECT 1 FROM users LIMIT 1").fetchone():
                raise StorageUnavailable("Initialize the Google Drive database before deployment.")
        staging.replace(self.path)
        self.reload_required = False

    @contextmanager
    def transaction(self, write=False):
        with self.lock:
            if not self.file_id:
                with closing(connect(self.path)) as conn, conn:
                    if write:
                        conn.execute("BEGIN IMMEDIATE")
                    yield conn
                return

            with tempfile.TemporaryDirectory(dir=self.path.parent) as temp:
                staging = Path(temp) / "database.sqlite"
                if self.reload_required:
                    try:
                        self._restore(staging)
                    except (RequestException, GoogleAuthError, sqlite3.DatabaseError, OSError):
                        raise StorageUnavailable("Could not restore the database from Google Drive.") from None

                if not write:
                    with closing(connect(self.path)) as conn:
                        yield conn
                    return

                with closing(connect(self.path)) as original, closing(connect(staging)) as conn:
                    original.backup(conn)
                    with conn:
                        conn.execute("BEGIN IMMEDIATE")
                        changes_before = conn.total_changes
                        yield conn
                    changed = conn.total_changes != changes_before
                if changed:
                    try:
                        self._upload(staging)
                        staging.replace(self.path)
                    except (RequestException, GoogleAuthError, OSError):
                        self.reload_required = True
                        raise StorageUnavailable("Could not save the database to Google Drive.") from None
