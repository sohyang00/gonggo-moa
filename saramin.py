"""사람인 채용정보 API에서 진행 중인 IT 공고를 읽어 엑셀로 저장한다.

조건: IT개발·데이터 직무, 서울·대전·강원(원주 포함), 정규직·무기계약직·전환형 인턴,
신입이 지원할 수 있는 공고(신입, 신입/경력, 경력무관), 헤드헌팅·파견 제외.

사용법
  python saramin.py          위 조건의 공고 저장
  python saramin.py --raw    첫 번째 공고의 원본 응답 출력

접근키는 환경변수 SARAMIN_ACCESS_KEY 또는 같은 폴더의 .env 파일에서 읽는다.
"""

import argparse
import datetime as dt
import html
import json
import os
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

import mailer

API_URL = "https://oapi.saramin.co.kr/job-search"
HERE = Path(__file__).resolve().parent
OUTPUT = HERE / "saramin_채용공고.xlsx"

# 코드값 출처: https://oapi.saramin.co.kr/guide (code-table1, 2, 5)
SEARCH = {
    "job_mid_cd": "2",  # IT개발·데이터
    "loc_cd": "101000,105000,109000",  # 서울, 대전, 강원
    "job_type": "1,11,17",  # 정규직, 인턴직(정규직 전환가능), 무기계약직
    "sr": "directhire",
    "sort": "pd",
}
NEWCOMER_LEVELS = {"0", "1", "3"}  # 경력무관, 신입, 신입/경력
REGION_PRIORITY = ("서울", "원주", "대전", "강원")
PAGE_SIZE = 110
MAX_PAGES = 100  # 하루 호출 한도 500회를 넘지 않게 막는다.


class SaraminError(Exception):
    pass


def load_key():
    key = os.environ.get("SARAMIN_ACCESS_KEY", "").strip()
    env_file = HERE / ".env"
    if not key and env_file.exists():
        for line in env_file.read_text(encoding="utf-8-sig").splitlines():
            name, sep, value = line.partition("=")
            if sep and name.strip() == "SARAMIN_ACCESS_KEY":
                key = value.strip().strip("\"'")
    if not key:
        raise SaraminError("접근키가 없습니다. job-crawler/.env 에 SARAMIN_ACCESS_KEY=발급받은키 를 넣으세요.")
    return key


def fetch_page(key, page, count):
    query = urllib.parse.urlencode({"access-key": key, "start": page, "count": count, **SEARCH})
    request = urllib.request.Request(f"{API_URL}?{query}", headers={"Accept": "application/json"})
    # 오류 메시지에 URL을 넣지 않는다. URL에 접근키가 들어 있다.
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            body = response.read().decode("utf-8")
    except urllib.error.HTTPError as error:
        detail = error.read().decode("utf-8", "replace")
        raise SaraminError(f"API 호출 실패 (HTTP {error.code})\n{detail[:500]}") from None
    except (urllib.error.URLError, TimeoutError) as error:
        raise SaraminError(f"API에 접속하지 못했습니다: {error}") from None

    try:
        data = json.loads(body)
    except json.JSONDecodeError:
        raise SaraminError(f"JSON이 아닌 응답을 받았습니다.\n{body[:500]}") from None
    jobs = data.get("jobs") if isinstance(data, dict) else None
    if not isinstance(jobs, dict):
        raise SaraminError(f"API가 오류를 돌려줬거나 응답 구조가 다릅니다.\n{body[:500]}")
    return jobs


def fetch_all(key, size=PAGE_SIZE, fetch=fetch_page):
    """(공고 목록, 전체 건수)를 돌려준다."""
    items, total = [], 0
    for page in range(MAX_PAGES):
        jobs = fetch(key, page, size)
        batch = jobs.get("job") or []
        items.extend(batch)
        total = int(jobs.get("total") or 0)
        if not batch or len(items) >= total:
            break
    return items, total


def pick(item, *path):
    value = item
    for name in path:
        value = value.get(name) if isinstance(value, dict) else None
    return html.unescape(value) if isinstance(value, str) else value


def is_wanted(item):
    if str(item.get("active", 1)) != "1":
        return False
    return str(pick(item, "position", "experience-level", "code")) in NEWCOMER_LEVELS


def parse_time(value):
    try:
        return dt.datetime.fromtimestamp(int(value)).date()
    except (TypeError, ValueError, OverflowError, OSError):
        return None


def deadline(item):
    # 마감일 방식(code 1)이 아니면(채용시·상시·수시) 만료 시각은 마감일이 아니다.
    if str(pick(item, "close-type", "code")) != "1":
        return None
    return parse_time(item.get("expiration-timestamp"))


def region_rank(item):
    regions = str(pick(item, "position", "location", "name") or "")
    for rank, name in enumerate(REGION_PRIORITY):
        if name in regions:
            return rank
    return len(REGION_PRIORITY)


def sort_key(item):
    return region_rank(item), deadline(item) or dt.date.max


def to_row(item, today):
    end = deadline(item)
    return [
        end or pick(item, "close-type", "name"),
        (end - today).days if end else None,
        pick(item, "company", "detail", "name"),
        pick(item, "position", "title"),
        pick(item, "position", "location", "name"),
        pick(item, "position", "job-type", "name"),
        pick(item, "position", "experience-level", "name"),
        pick(item, "position", "required-education-level", "name"),
        pick(item, "salary", "name"),
        pick(item, "position", "job-code", "name"),
        parse_time(item.get("posting-timestamp")),
        item.get("url"),
    ]


def save(items, path, today):
    columns = [
        ("마감일", 12), ("D-day", 8), ("회사", 24), ("공고명", 60), ("근무지", 24), ("고용형태", 16),
        ("경력", 14), ("학력", 16), ("연봉", 18), ("직무", 40), ("게시일", 12), ("링크", 50),
    ]
    book = Workbook()
    sheet = book.active
    sheet.title = "진행중"
    sheet.append([title for title, _ in columns])
    for item in items:
        sheet.append(to_row(item, today))
        current = sheet.max_row
        for column in (1, 11):
            sheet.cell(current, column).number_format = "yyyy-mm-dd"
        link = sheet.cell(current, len(columns))
        if str(link.value or "").startswith(("http://", "https://")):
            link.hyperlink = link.value
            link.style = "Hyperlink"
        # 외부에서 받은 문자열이 '='로 시작해도 수식으로 실행되지 않게 한다.
        for cell in sheet[current]:
            if cell.data_type == "f":
                cell.data_type = "s"
    for index, (_, width) in enumerate(columns):
        sheet.column_dimensions[sheet.cell(1, index + 1).column_letter].width = width
        sheet.cell(1, index + 1).font = Font(bold=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    book.save(path)


def to_mail(item):
    return {"id": item.get("id"), "company": pick(item, "company", "detail", "name"),
            "title": pick(item, "position", "title"), "region": pick(item, "position", "location", "name"),
            "deadline": deadline(item) or pick(item, "close-type", "name"), "url": item.get("url")}


def main():
    parser = argparse.ArgumentParser(description="사람인 채용공고 수집")
    parser.add_argument("--raw", action="store_true", help="첫 번째 공고의 원본 응답 출력")
    args = parser.parse_args()
    if sys.stdout is None:
        # 작업 스케줄러가 pythonw로 실행하면 화면이 없으므로 결과를 로그 파일에 남긴다.
        sys.stdout = sys.stderr = open(HERE / "saramin.log", "a", encoding="utf-8", buffering=1)
        print(f"--- {dt.datetime.now():%Y-%m-%d %H:%M}")
    sys.stdout.reconfigure(encoding="utf-8")

    try:
        key = load_key()
        if args.raw:
            print(json.dumps(fetch_page(key, 0, 1), ensure_ascii=False, indent=2))
            return 0
        items, total = fetch_all(key)
        picked = sorted((i for i in items if is_wanted(i)), key=sort_key)
        save(picked, OUTPUT, dt.date.today())
    except PermissionError:
        print(f"{OUTPUT.name} 파일이 열려 있으면 닫고 다시 실행하세요.", file=sys.stderr)
        return 1
    except SaraminError as error:
        print(error, file=sys.stderr)
        return 1

    if len(items) < total:
        print(f"주의: 전체 {total}건 중 최신 {len(items)}건만 읽었습니다.")
    print(f"검색 결과 {len(items)}건 중 {len(picked)}건 저장: {OUTPUT}")
    try:
        print(mailer.notify("사람인", [to_mail(i) for i in picked], dt.date.today()))
    except mailer.MailError as error:
        print(error, file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
