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
from urllib.parse import urlsplit
from uuid import uuid4

from google.auth.exceptions import GoogleAuthError
from google.auth.transport.requests import AuthorizedSession
from google.oauth2.credentials import Credentials
from requests import RequestException

DRIVE_SCOPE = "https://www.googleapis.com/auth/drive.file"
DRIVE_API = "https://www.googleapis.com/drive/v3/files"
UPLOAD_API = "https://www.googleapis.com/upload/drive/v3/files"
SQLITE_MIME = "application/vnd.sqlite3"
FOLDER_MIME = "application/vnd.google-apps.folder"
MARKET_SNAPSHOT_KEY = "tdlMarketProjectDatabase"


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
        self.attachment_folder = None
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

    def attachments_folder(self):
        if self.attachment_folder:
            return self.attachment_folder
        query = (
            f"trashed = false and mimeType = '{FOLDER_MIME}' and "
            f"appProperties has {{ key='tdlAttachmentDatabase' and value='{self.file_id}' }}"
        )
        response = self.http.get(
            DRIVE_API,
            params={"q": query, "fields": "files(id)", "pageSize": 1},
            timeout=(8, 20),
        )
        response.raise_for_status()
        folders = response.json()["files"]
        if folders:
            self.attachment_folder = folders[0]["id"]
        else:
            response = self.http.post(
                DRIVE_API,
                params={"fields": "id"},
                json={
                    "name": "TDL 報告圖片",
                    "mimeType": FOLDER_MIME,
                    "appProperties": {"tdlAttachmentDatabase": self.file_id},
                },
                timeout=(8, 20),
            )
            response.raise_for_status()
            self.attachment_folder = response.json()["id"]
        return self.attachment_folder

    def market_snapshot_id(self):
        try:
            response = self.http.get(
                DRIVE_API,
                params={
                    "q": (f"trashed = false and 'me' in owners and appProperties has "
                          f"{{ key='{MARKET_SNAPSHOT_KEY}' and value='{self.file_id}' }}"),
                    "fields": "files(id),nextPageToken", "pageSize": 2,
                },
                timeout=(4, 8),
            )
            response.raise_for_status()
            parts = response.json()
            files = parts["files"]
            if len(files) > 1 or parts.get("nextPageToken"):
                raise StorageUnavailable("Multiple market project snapshots on Drive.")
            return files[0]["id"] if files else None
        except (RequestException, GoogleAuthError, KeyError, ValueError):
            raise StorageUnavailable("Could not locate the market project snapshot on Drive.") from None

    def save_attachment(self, name, mime_type, content, *, app_properties=None):
        if not self.file_id:
            directory = self.path.parent / "attachments"
            directory.mkdir(mode=0o700, exist_ok=True)
            file_id = uuid4().hex
            path = directory / file_id
            with os.fdopen(os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600), "wb") as file:
                file.write(content)
            return file_id

        try:
            info = {"name": name, "mimeType": mime_type, "parents": [self.attachments_folder()]}
            if app_properties:
                info["appProperties"] = app_properties
            session = self.http.post(
                UPLOAD_API,
                params={"uploadType": "resumable", "fields": "id"},
                json=info,
                headers={
                    "X-Upload-Content-Type": mime_type,
                    "X-Upload-Content-Length": str(len(content)),
                },
                timeout=(8, 20),
            )
            session.raise_for_status()
            upload_url = session.headers.get("Location", "")
            origin = urlsplit(upload_url)
            if origin.scheme != "https" or origin.netloc != "www.googleapis.com":
                raise StorageUnavailable("Invalid Google Drive upload session.")
            response = self.http.put(
                upload_url, data=content, headers={"Content-Type": mime_type},
                timeout=(8, 35),
            )
            response.raise_for_status()
            return response.json()["id"]
        except (RequestException, GoogleAuthError):
            raise StorageUnavailable("Could not upload a report attachment to Google Drive.") from None

    def read_attachment(self, file_id):
        if not re.fullmatch(r"[A-Za-z0-9_-]+", file_id):
            raise FileNotFoundError(file_id)
        if not self.file_id:
            return (self.path.parent / "attachments" / file_id).read_bytes()
        try:
            response = self.http.get(
                f"{DRIVE_API}/{file_id}", params={"alt": "media"}, timeout=(8, 25)
            )
            if response.status_code in (404, 410):
                raise FileNotFoundError(file_id)
            response.raise_for_status()
            return response.content
        except (RequestException, GoogleAuthError):
            raise StorageUnavailable("Could not read a report attachment from Google Drive.") from None

    def discard_attachment(self, file_id):
        if not self.file_id:
            (self.path.parent / "attachments" / file_id).unlink(missing_ok=True)
            return
        try:
            response = self.http.patch(
                f"{DRIVE_API}/{file_id}", json={"trashed": True}, timeout=(8, 15)
            )
            if response.status_code not in (404, 410):
                response.raise_for_status()
        except (RequestException, GoogleAuthError):
            raise StorageUnavailable("Could not move a report attachment to Google Drive trash.") from None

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
                if self.reload_required or write:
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
