"""마이프차의 수집 이력을 읽고 브랜드 변경과 본사 집계를 계산한다."""

import datetime as dt
import json
import re
from collections import Counter, defaultdict
from collections.abc import Iterable, Iterator
from pathlib import Path
from typing import Any

BRAND_FIELDS = [
    "브랜드ID",
    "브랜드명",
    "본사ID",
    "본사명",
    "업종",
    "원천세부업종",
    "탐색 상태",
    "표시매장수(개)",
    "창업비용구간",
    "사이트등록번호",
    "공정위 연결키",
    "정보공개서갱신일",
    "가맹사업시작일(사이트값)",
    "출처URL",
    "상세조회상태",
    "본사명연결방법",
    "가맹점수(개)",
    "직영점수(개)",
    "창업비용 합계(원)",
    "업종 분류 원본",
    "창업비용 원본",
]
HISTORY_FIELDS = ["최초수집일", "최종확인일", "수집 상태", "변경된 칸"]
DATE_FIELDS = {
    "정보공개서갱신일",
    "가맹사업시작일(사이트값)",
    *HISTORY_FIELDS[:2],
    "수집일",
}
COMPARE_FIELDS = (
    "브랜드명",
    "본사ID",
    "본사명",
    "탐색 상태",
    "표시매장수(개)",
    "가맹점수(개)",
    "직영점수(개)",
    "창업비용 합계(원)",
    "사이트등록번호",
    "정보공개서갱신일",
    "가맹사업시작일(사이트값)",
    "원천세부업종",
)
COUNT_FIELDS = {"표시매장수(개)", "가맹점수(개)", "직영점수(개)", "창업비용 합계(원)"}
PRESENT_STATES = {"신규", "변경", "변경 없음"}
HQ_FIELDS = [
    "본사ID",
    "본사명",
    "현재탐색브랜드수(개)",
    "중단종료브랜드수(개)",
    "전체연결브랜드수(개)",
    "현재탐색업종",
    "현재탐색브랜드목록",
    "전체연결브랜드목록",
    "현재브랜드표시매장수합계(개)",
    "매장수미확인브랜드수(개)",
    "탐색분류",
    "대표자",
    "본사전화",
    "이메일",
    "본사주소",
    "홈페이지",
    "연락처확인상태",
    "대표출처URL",
    "최초수집일",
    "최종확인일",
    "비고",
    "이번 수집에 없는 브랜드수(개)",
]
ALIASES = {"탐색상태": "탐색 상태"}
STATE_ALIASES = {
    "가맹 중단": "중단",
    "가맹 종료": "종료",
    "가맹 중단·종료": "중단·종료",
}
ACTIVE = "중단·종료 미표시"
ABSENT = "이번 수집에 없음"

HistoryRow = dict[str, Any]
History = dict[str, HistoryRow]
CompanySpellings = dict[tuple[str, str], str]


def as_date(value):
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, str) and value:
        try:
            return dt.date.fromisoformat(value)
        except ValueError:
            return value
    return value or None


def history_rows(rows: Iterable[Iterable[Any]], title: str, id_field: str) -> History:
    """엑셀 또는 Google Sheets의 행을 ID로 색인하고 이전 열과 상태 표기를 변환한다."""
    rows = iter(rows)
    fields = [ALIASES.get(f, f) for f in next(rows, ())]
    if len(fields) != len(set(fields)) or id_field not in fields:
        raise ValueError(f"{title}: 유효한 ID 헤더가 필요합니다")
    result = {}
    for values in rows:
        row = dict(zip(fields, values))
        key = row.get(id_field)
        if not key:
            if any(value not in ("", None) for value in values):
                raise ValueError(f"{title}: {id_field}가 빈 데이터 행이 있습니다")
            continue
        if key in result:
            raise ValueError(f"{title}: {id_field}가 중복됩니다")
        for field in DATE_FIELDS & row.keys():
            row[field] = as_date(row[field])
        if "탐색 상태" in row:
            state = row["탐색 상태"]
            row["탐색 상태"] = STATE_ALIASES.get(state, state)
        if id_field == "브랜드ID" and not row.get("탐색 상태"):
            stopped, terminated = (row.get(f) for f in ("가맹중단표시", "가맹종료표시"))
            legacy = {"예": True, "아니오": False}
            if stopped in legacy and terminated in legacy:
                row["탐색 상태"] = search_state(legacy[stopped], legacy[terminated])
        result[key] = row
    return result


def read_history_sheets(
    path: str | Path, titles: Iterable[str], id_field: str
) -> History:
    """같은 이력 형식의 엑셀 탭을 읽어 단일 ID 색인으로 합친다."""
    from openpyxl import load_workbook

    book = load_workbook(path, read_only=True, data_only=True)
    result = {}
    try:
        for title in titles:
            rows = history_rows(book[title].values, title, id_field)
            if result.keys() & rows.keys():
                raise ValueError(f"{title}: 다른 탭과 {id_field}가 중복됩니다")
            result.update(rows)
    finally:
        book.close()
    return result


def load_history(
    baseline: Path | None,
    previous: Path | None,
    baseline_tabs: Iterable[str],
    previous_tab: str,
    id_field: str,
    *,
    sheet_rows: History | None = None,
    previous_company_ids: dict[str, set[str]] | None = None,
) -> History:
    """최초 자료와 직전 스냅샷을 합쳐 신규 및 변경 판정에 사용할 이력을 만든다."""
    # 기준 엑셀이 없으면(자동 실행) 구글시트의 이력 탭만으로 최초수집일을 잇는다.
    initial = read_history_sheets(baseline, baseline_tabs, id_field) if baseline else {}
    history = {
        key: {**row, "최초수집일": row["수집일"], "최종확인일": row["수집일"]}
        for key, row in initial.items()
    }
    latest = (
        sheet_rows
        if sheet_rows is not None
        else (
            read_history_sheets(previous, [previous_tab], id_field) if previous else {}
        )
    )
    if previous_company_ids is not None:
        for snapshot in (initial, latest):
            for brand_id, row in snapshot.items():
                if row.get("본사ID"):
                    previous_company_ids[brand_id].add(row["본사ID"])
    for key, row in latest.items():
        first = history.get(key, {}).get("최초수집일")
        history[key] = {
            **row,
            "최초수집일": first or row.get("최초수집일") or row.get("수집일"),
            "최종확인일": row.get("최종확인일") or row.get("수집일"),
        }
    if any(
        not all(isinstance(row.get(field), dt.date) for field in HISTORY_FIELDS[:2])
        for row in history.values()
    ):
        raise ValueError("기존 자료의 최초수집일 또는 최종확인일을 확인할 수 없습니다")
    return history


def search_state(stopped: bool | None, terminated: bool | None) -> str:
    """가맹 중단 및 종료 값에 대응하는 탐색 상태를 반환한다."""
    return (
        {
            (False, False): ACTIVE,
            (True, False): "중단",
            (False, True): "종료",
            (True, True): "중단·종료",
        }.get((stopped, terminated), "미확인")
        if type(stopped) is bool and type(terminated) is bool
        else "미확인"
    )


def ftc_key(reg: str | int | None) -> str:
    """마이프차 사이트등록번호 → 공정위 브랜드관리번호와 맞출 키 (연도 4자리 + 일련번호 정수).
    공정위 'BRD_20110100215'와 마이프차 '20110100215' / '20210552'는 같은 연도·일련번호다.
    8자리·11자리 숫자만 공정위 번호로 본다 (13~14자리는 사이트 수동 등록 번호)."""
    d = re.sub(r"\D", "", str(reg or ""))
    if len(d) not in (8, 11):
        return ""
    return f"{d[:4]}-{int(d[4:])}"


def comparable(value):
    if isinstance(value, str):
        value = value.strip()
        if value.startswith(("[", "{")):
            try:
                return json.dumps(json.loads(value), ensure_ascii=False, sort_keys=True)
            except ValueError:
                pass
    return None if value == "" else value


def comparison_value(field, value):
    if isinstance(value, str):
        value = value.strip()
    if field == "원천세부업종" and isinstance(value, str) and value.upper() == "N/A":
        return "기타"
    if value in (None, "", "-", "미확인", "정보 미확인", "N/A"):
        return None
    if field in COUNT_FIELDS and isinstance(value, str):
        number = value.replace(",", "")
        if re.fullmatch(r"[+-]?\d+(?:\.0+)?", number):
            return int(number.partition(".")[0])
    if field in DATE_FIELDS:
        return as_date(value)
    if field in ("본사ID", "사이트등록번호"):
        return str(value)
    return value


def company_name_for_history(value):
    """주식회사 표시와 공백을 제외한 비교값. 출력에는 현재 확인한 상호를 쓴다."""
    name = "" if value is None else "".join(str(value).split())
    return re.sub(r"㈜|\(주\)|（주）|주식회사", "", name)


def current_company_spellings(
    rows: list[HistoryRow], previous_company_ids: dict[str, set[str]]
) -> CompanySpellings:
    """공개 상세 조회에서 확인한 본사명을 본사ID와 비교용 이름으로 색인한다."""
    counts = defaultdict(Counter)
    present_ids = {row.get("본사ID") for row in rows}
    for row in rows:
        hq, name = row.get("본사ID"), row.get("본사명")
        name_key = company_name_for_history(name)
        if hq and name_key and row.get("본사명연결방법") == "공개 상세 본사명":
            counts[hq, name_key][name] += 1
    current = {
        key: min(names, key=lambda name: (-names[name], name))
        for key, names in counts.items()
    }
    # 이전 본사ID는 같은 브랜드의 이동 이력이 있고 현행 표기가 하나일 때만 따라간다.
    retired = defaultdict(set)
    for row in rows:
        name_key = company_name_for_history(row.get("본사명"))
        name = current.get((row.get("본사ID"), name_key))
        if name:
            for old_id in previous_company_ids.get(row["브랜드ID"], ()):
                if old_id not in present_ids:
                    retired[old_id, name_key].add(name)
    for key, names in retired.items():
        if len(names) == 1:
            current[key] = next(iter(names))
    return current


def with_current_company_name(
    row: HistoryRow, spellings: CompanySpellings
) -> HistoryRow:
    """본사ID와 비교용 이름이 일치하면 확인한 본사명 표기를 적용한다."""
    name = row.get("본사명")
    current = spellings.get((row.get("본사ID"), company_name_for_history(name)))
    return {**row, "본사명": current} if current and current != name else row


def changed_fields(old: HistoryRow, record: HistoryRow) -> str:
    """양쪽에 확인값이 있고 실제로 값이 달라진 항목을 줄 단위로 반환한다."""
    changes = []
    for field in COMPARE_FIELDS:
        before = comparison_value(field, old.get(field))
        after = comparison_value(field, record.get(field))
        if before is None or after is None or before == after:
            continue
        if field == "본사명" and company_name_for_history(
            before
        ) == company_name_for_history(after):
            continue
        changes.append(f"{field}: {before} → {after}")
    return "\n".join(changes)


def is_company_spelling_change(line):
    if not line.startswith("본사명: "):
        return False
    before, arrow, after = line.removeprefix("본사명: ").partition(" → ")
    return bool(arrow) and company_name_for_history(before) == company_name_for_history(
        after
    )


def reconcile(
    current: Iterable[HistoryRow],
    history: History,
    today: dt.date,
    *,
    spellings: CompanySpellings | None = None,
) -> Iterator[HistoryRow]:
    """현재 브랜드에 수집 이력을 연결하고 이번 수집에 빠진 행도 이어서 반환한다."""
    if spellings is None:
        current = list(current)
        spellings = current_company_spellings(current, {})
    seen = set()
    for record in current:
        record = with_current_company_name(record, spellings)
        key = record["브랜드ID"]
        seen.add(key)
        old = history.get(key, {})
        first_seen = old.get("최초수집일") or today
        same_day = (
            old.get("최종확인일") == today and old.get("수집 상태") in PRESENT_STATES
        )
        if first_seen == today:
            state, changes = "신규", None
        elif same_day:
            state, changes = old["수집 상태"], old.get("변경된 칸")
            if state == "변경" and changes:
                changes = "\n".join(
                    line
                    for line in changes.splitlines()
                    if not is_company_spelling_change(line)
                )
                state = "변경" if changes else "변경 없음"
        else:
            changes = changed_fields(old, record)
            state = "변경" if changes else "변경 없음"
        yield {
            **record,
            "공정위 연결키": ftc_key(record.get("사이트등록번호")),
            "최초수집일": first_seen,
            "최종확인일": today,
            "수집 상태": state,
            "변경된 칸": changes,
        }
    for key, old in history.items():
        if key not in seen:
            old = with_current_company_name(old, spellings)
            yield {
                **old,
                "공정위 연결키": ftc_key(old.get("사이트등록번호")),
                "수집 상태": ABSENT,
                "변경된 칸": None,
            }


def company_records(
    brands: Iterable[HistoryRow], history: History, today: dt.date
) -> Iterator[HistoryRow]:
    """브랜드의 탐색 상태와 매장 수를 본사ID 단위로 집계한다."""
    groups = defaultdict(list)
    for row in brands:
        if row.get("본사ID"):
            groups[row["본사ID"]].append(row)

    def joined(rows, key):
        return ", ".join(dict.fromkeys(r[key] for r in rows if r.get(key)))

    for key in dict.fromkeys((*groups, *history)):
        all_brands = groups.get(key, [])
        old = history.get(key, {})
        found = [r for r in all_brands if r["수집 상태"] != ABSENT]
        active = [r for r in found if r["탐색 상태"] == ACTIVE]
        closed = sum(r["탐색 상태"] in ("중단", "종료", "중단·종료") for r in found)
        names = Counter(r["본사명"] for r in (found or all_brands) if r.get("본사명"))
        url = next(
            (r.get("출처URL") for r in active + found + all_brands if r.get("출처URL")),
            old.get("대표출처URL"),
        )
        yield dict(
            zip(
                HQ_FIELDS,
                [
                    key,
                    names.most_common(1)[0][0] if names else old.get("본사명"),
                    len(active),
                    closed,
                    len(found),
                    joined(active, "업종"),
                    joined(active, "브랜드명"),
                    joined(found, "브랜드명"),
                    sum(
                        r["표시매장수(개)"]
                        for r in active
                        if r.get("표시매장수(개)") is not None
                    ),
                    sum(r.get("표시매장수(개)") is None for r in active),
                    "현재 탐색 포함"
                    if active
                    else "중단·종료 이력"
                    if closed
                    else "미확인"
                    if found
                    else ABSENT,
                    None,
                    None,
                    None,
                    None,
                    None,
                    "공개 본사 연락처 미확보",
                    url,
                    old.get("최초수집일")
                    or min((r["최초수집일"] for r in all_brands), default=today),
                    today
                    if found
                    else old.get("최종확인일")
                    or max(r["최종확인일"] for r in all_brands),
                    "본사명 복수 표기" if len(names) > 1 else None,
                    len(all_brands) - len(found),
                ],
            )
        )
