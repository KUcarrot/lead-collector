"""분기별 가맹본부 데이터 수집과 영업 시트 갱신을 실행한다."""

import argparse
import os
import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import config

PROJECT_DIR = Path(__file__).resolve().parent


def main(argv: list[str] | None = None) -> None:
    """갱신 옵션을 읽고 분기 작업을 순서대로 실행한다."""
    parser = argparse.ArgumentParser(
        description="가맹본부 데이터를 수집하고 Google Sheets에 반영합니다.",
        allow_abbrev=False,
    )
    parser.add_argument("--no-contacts", action="store_true", help="담당자 탐색 생략")
    parser.add_argument("--no-new", action="store_true", help="신규 브랜드 추가 생략")
    parser.add_argument(
        "--no-myfranchise",
        action="store_true",
        help="마이프차 수집 및 관련 탭 갱신 생략",
    )
    args = parser.parse_args(argv)
    output_dir = Path(config.OUTPUT_DIR)
    workers = os.environ.get("WORKERS") or "8"

    # 1. Collect FTC Leads
    _step("1/9 공정위 데이터 수집 (기준년도 자동 선택)")
    _run_script("collect.py", "run", "--no-homepage", "--year", "auto")

    # 2. Collect MyFranchise Leads
    if not args.no_myfranchise:
        _step("2/9 마이프차 브랜드 탐색 수집")
        _run_script("collect_myfranchise.py")

    # 3. Sync Sales Sheet
    _step("3/9 영업 시트 정리: 빈칸 채움, 값 수정, 이름 통일, 중복 표시, 신규 브랜드")
    # 기존 주소의 변경 여부는 6단계에서 홈페이지 하단의 사업자번호와 주소를 확인해 판단한다.
    new_brand_options = ("--no-new",) if args.no_new else ()
    _run_script("sync_sheet.py", "--apply", "--addr-fill-only", *new_brand_options)

    # 4. Find Sales Contacts
    # 5. Sync Sales Contacts
    if args.no_contacts:
        _step("4/9, 5/9 담당자 탐색 생략 (--no-contacts)")
    else:
        _step("4/9 담당자 탐색 (담당자 칸이 빈 행, 이메일 주소는 저장하지 않음)")
        targets = output_dir / "contact_targets.csv"
        _run_script("sync_sheet.py", "--export-contact-targets", targets)
        _run_script("find_contacts.py", targets, "--no-email", "--workers", workers)

        _step("5/9 담당자 반영 (빈 칸만, 보라색)")
        _run_script(
            "sync_sheet.py",
            "--contacts",
            output_dir / "summary.csv",
            "--only-contacts",
            "--no-fill",
            "--no-new",
            "--no-naver",
            "--apply",
        )

    # 6. Sync MyFranchise Sales Tabs
    if not args.no_myfranchise:
        _step("6/9 마이프차 영업 시트 및 공정위+마이프차 탭 갱신")
        _sync_myfranchise_tabs(output_dir, workers, contacts=not args.no_contacts)

    # 7. Build FTC Dataset
    _step("7/9 공정위 API 3종 통합 및 사업자상태 조회")
    _run_script("build_ftc.py", "auto", "auto-1", "--fill", "auto-2")

    # 8. Refresh MyFranchise History
    # 9. Export Integrated Dataset
    if args.no_myfranchise:
        _step("8/9, 9/9 마이프차 전체 갱신 및 통합 탭 생략 (--no-myfranchise)")
    else:
        sheet_url = config.GSHEET_SALES_URL
        _step("8/9 마이프차 전체 갱신 (기존 시트의 수집 이력 사용)")
        _run_script(
            "collect_myfranchise.py",
            "--refresh-xlsx",
            "--sheet-url",
            sheet_url,
            "--apply",
            "--delay",
            "0.5",
        )

        _step("9/9 홈페이지 확인 및 공정위+마이프차 통합 탭 갱신")
        _run_script(
            "export_integrated.py", "--check-homepages", "--apply", "--url", sheet_url
        )

    _step("완료")


def _sync_myfranchise_tabs(output_dir: Path, workers: str, *, contacts: bool) -> None:
    contact_options = ()
    if contacts:
        targets = output_dir / "mf_contact_targets.csv"
        _run_script(
            "sync_myfranchise.py",
            "--export-contact-targets",
            targets,
            "--homepage-check",
        )
        with (PROJECT_DIR / targets).open("rb") as rows:
            next(rows, None)
            has_targets = next(rows, None) is not None
        if has_targets:
            summary = PROJECT_DIR / output_dir / "summary.csv"
            backup = summary.with_name("summary_ftc.csv")
            mf_summary = output_dir / "mf_summary.csv"
            has_ftc_summary = summary.is_file()
            if has_ftc_summary:
                shutil.copyfile(summary, backup)
            try:
                _run_script(
                    "find_contacts.py", targets, "--no-email", "--workers", workers
                )
                summary.replace(PROJECT_DIR / mf_summary)
            finally:
                if has_ftc_summary:
                    backup.replace(summary)
            contact_options = ("--contacts", mf_summary)

    _run_script(
        "sync_myfranchise.py",
        *contact_options,
        "--apply",
        "--fill-sales",
        "--homepage-check",
    )


def _run_script(script: str, *args: str | Path) -> None:
    subprocess.run([sys.executable, script, *args], cwd=PROJECT_DIR, check=True)


def _step(message: str) -> None:
    print(f"\n===== [{datetime.now():%H:%M:%S}] {message} =====", flush=True)


if __name__ == "__main__":
    try:
        main()
    except subprocess.CalledProcessError as error:
        raise SystemExit(error.returncode) from None
