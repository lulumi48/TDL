"""Publish a checked market project snapshot using TDL's existing private Drive."""

import argparse
import os
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from google.auth.exceptions import GoogleAuthError
from requests import RequestException

from drive_store import DRIVE_API, MARKET_SNAPSHOT_KEY, UPLOAD_API, Database, StorageUnavailable
from market_project import parse_market_project


ROOT = Path(__file__).resolve().parent
MIME = "application/json"


def require_private(store, file_id):
    response = store.http.get(
        f"{DRIVE_API}/{file_id}", params={"fields": "ownedByMe,permissions(type,role)"}, timeout=(5, 12),
    )
    response.raise_for_status()
    body = response.json()
    permissions = body.get("permissions", [])
    if not body.get("ownedByMe") or len(permissions) != 1 or permissions[0].get("role") != "owner":
        raise StorageUnavailable("市場快照的保存位置必須只開放給 Drive 擁有者。")


def publish_snapshot(content):
    today = datetime.now(ZoneInfo("Asia/Taipei")).date()
    incoming = parse_market_project(content, today)
    for line in (ROOT / "data" / "render-deploy.txt").read_text().splitlines():
        key, _, value = line.partition("=")
        if key in ("TDL_DRIVE_FILE_ID", "TDL_DRIVE_CREDENTIALS"):
            os.environ[key] = value
    store = Database.from_environment(ROOT / "data" / "rd.sqlite", production=True)
    file_id = store.market_snapshot_id()
    if file_id is None:
        require_private(store, store.attachments_folder())
        file_id = store.save_attachment(
            "TDL 市場分析快照.json", MIME, content,
            app_properties={MARKET_SNAPSHOT_KEY: store.file_id},
        )
    else:
        require_private(store, file_id)
        previous = store.read_attachment(file_id)
        if parse_market_project(previous, today).checked_on > incoming.checked_on:
            raise ValueError("Drive 中已有較新的市場快照。")
        if previous != content:
            response = store.http.patch(
                f"{UPLOAD_API}/{file_id}", params={"uploadType": "media"}, data=content,
                headers={"Content-Type": MIME}, timeout=(5, 20),
            )
            response.raise_for_status()
    require_private(store, file_id)
    if store.read_attachment(file_id) != content:
        raise StorageUnavailable("Drive 回讀內容與市場快照不一致。")
    return incoming


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("snapshot", type=Path)
    args = parser.parse_args()
    try:
        project = publish_snapshot(args.snapshot.read_bytes())
    except (GoogleAuthError, OSError, RequestException, RuntimeError, ValueError) as error:
        parser.exit(1, f"市場同步失敗（{type(error).__name__}）。\n")
    print(f"已同步 {project.checked_on} 的六個市場，共 {sum(len(s.metrics) for s in project.sectors)} 組數據。")
