"""Google Sheets에 연결하고 영업 시트의 백업 탭을 정리한다."""

from __future__ import annotations

import os
import re
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from gspread import Spreadsheet, Worksheet


def open_gsheet(url: str) -> tuple[Spreadsheet, Worksheet]:
    """서비스 계정으로 스프레드시트를 열고 URL의 gid에 해당하는 탭을 반환한다."""
    import gspread
    from gspread.http_client import BackOffHTTPClient

    sheet_id = re.search(r"/d/([\w-]+)", url)
    worksheet_id = re.search(r"gid=(\d+)", url)
    if not sheet_id:
        raise SystemExit("구글 시트 URL에서 ID를 못 찾음")
    credentials_path = os.environ.get("GOOGLE_SA_JSON")
    if not credentials_path or not os.path.exists(credentials_path):
        raise SystemExit(
            ".env의 GOOGLE_SA_JSON(서비스 계정 키 파일)이 없습니다. README '구글 시트 연결'을 참고하세요."
        )
    client = gspread.service_account(
        filename=credentials_path, http_client=BackOffHTTPClient
    )
    spreadsheet = client.open_by_key(sheet_id.group(1))
    worksheet = (
        spreadsheet.get_worksheet_by_id(int(worksheet_id.group(1)))
        if worksheet_id
        else spreadsheet.sheet1
    )
    return spreadsheet, worksheet


def keep_latest_backup(sh: Spreadsheet, prefix: str, keep_id: int) -> None:
    """지정한 백업을 숨기고 같은 접두사로 만든 이전 백업 탭을 삭제한다."""
    requests = [
        {
            "updateSheetProperties": {
                "properties": {"sheetId": keep_id, "hidden": True},
                "fields": "hidden",
            }
        }
    ]
    old_backups = [
        worksheet
        for worksheet in sh.worksheets(exclude_hidden=False)
        if worksheet.title.startswith(prefix) and worksheet.id != keep_id
    ]
    requests.extend(
        {"deleteSheet": {"sheetId": worksheet.id}} for worksheet in old_backups
    )
    sh.batch_update({"requests": requests})
    if old_backups:
        titles = ", ".join(
            worksheet.title.replace(prefix, "") for worksheet in old_backups
        )
        print(f"  이전 백업 탭 {len(old_backups)}개 삭제: {titles}")
