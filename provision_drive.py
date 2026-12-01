"""Create the SQLite file in the owner's Google Drive with per-file OAuth access."""

import json
import os
import sqlite3
import uuid
from contextlib import closing
from pathlib import Path

import click
from google.auth.transport.requests import AuthorizedSession
from google_auth_oauthlib.flow import InstalledAppFlow

from drive_store import DRIVE_SCOPE, SQLITE_MIME, UPLOAD_API


@click.command()
@click.argument("oauth_client", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.argument("database", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.argument("output", type=click.Path(dir_okay=False, path_type=Path))
def provision(oauth_client, database, output):
    """Authorize a Google Desktop OAuth client and upload DATABASE as a private file."""
    if output.exists():
        raise click.ClickException("Choose a new output path.")
    with closing(sqlite3.connect(database)) as connection:
        connection.execute("BEGIN IMMEDIATE")
        if not connection.execute("SELECT 1 FROM users LIMIT 1").fetchone():
            raise click.ClickException("Initialize the database before uploading it.")
        if connection.execute("PRAGMA journal_mode").fetchone()[0] != "delete":
            raise click.ClickException("Use the initialized TDL database with default journal mode.")
        content = database.read_bytes()
    flow = InstalledAppFlow.from_client_secrets_file(
        str(oauth_client), scopes=[DRIVE_SCOPE], autogenerate_code_verifier=True
    )
    credentials = flow.run_local_server(port=0, prompt="consent")
    boundary = uuid.uuid4().hex
    metadata = json.dumps({"name": "TDL.sqlite", "mimeType": SQLITE_MIME}).encode()
    multipart = (
        f"--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n".encode()
        + metadata
        + f"\r\n--{boundary}\r\nContent-Type: {SQLITE_MIME}\r\n\r\n".encode()
        + content
        + f"\r\n--{boundary}--\r\n".encode()
    )
    with AuthorizedSession(credentials) as http:
        response = http.post(
            UPLOAD_API,
            params={"uploadType": "multipart", "fields": "id"},
            data=multipart,
            headers={"Content-Type": f"multipart/related; boundary={boundary}"},
            timeout=(8, 60),
        )
        if not response.ok:
            raise click.ClickException(f"Google Drive returned HTTP {response.status_code}.")
    with os.fdopen(os.open(output, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600), "w") as file:
        file.write(f"TDL_DRIVE_FILE_ID={response.json()['id']}\n")
        file.write(f"TDL_DRIVE_CREDENTIALS={credentials.to_json(strip=['token'])}\n")
    click.echo(f"Google Drive 資料庫已建立。部署設定已寫入 {output}。")


if __name__ == "__main__":
    provision()
