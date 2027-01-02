"""잡알리오(재정경제부 공공기관 채용정보 API)에서 진행 중인 전산·ICT 공고를 읽어 엑셀로 저장한다.

정규직·무기계약직·채용형 인턴을 하나라도 뽑는 전산·ICT 공고를 남긴다.
체험형 인턴은 근무지가 서울·경기·강원·대전이고 직무분야가 일반(사무·금융)이거나 전산·ICT인 공고를 남긴다.
장애인·취업지원대상자만 뽑는 전형, 고졸 채용, 제한경쟁, 경력직만 뽑는 공고는 뺀다.

사용법
  python alio.py          위 조건의 공고만 저장
  python alio.py --all    진행 중인 공고 전부 저장
  python alio.py --raw    첫 번째 공고의 원본 필드 출력 (필드 이름 확인용)

인증키는 환경변수 ALIO_SERVICE_KEY 또는 같은 폴더의 .env 파일에서 읽는다.
"""

import argparse
import datetime as dt
import http.client
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

import mailer

BASE_URL = "https://apis.data.go.kr/1051000/recruitment"
HERE = Path(__file__).resolve().parent
OUTPUT = HERE / "alio_채용공고.xlsx"

NCS_KEYWORD = "정보통신"
TITLE_KEYWORDS = ("전산", "ICT", "정보보안", "정보보호", "정보통신", "소프트웨어", "데이터", "정보화")
HIRE_TYPES = {"정규직", "무기계약직", "청년인턴(채용형)"}
REGION_PRIORITY = ("서울", "원주", "대전", "강원")
INTERN_TYPE = "청년인턴(체험형)"
INTERN_REGIONS = ("서울", "경기", "강원", "대전")
GENERAL_FIELDS = ("경영.회계.사무", "금융.보험")
# 기관명(한국장애인고용공단)에 걸리지 않게 전형을 뜻하는 표현만 찾는다.
RESTRICTED = re.compile(r"장애인?\s*(제한|전형|청년\s*인턴)|취업지원\s*대상자?\s*제한")
# 일반전형을 함께 뽑는 공고는 남긴다.
OPEN_TRACK = re.compile(r"일반\s*전형|일반\s*[·,/및]\s*장애")

NOT_ELIGIBLE = re.compile(r"고졸|고등학교\s*졸업|제한\s*(경쟁|채용)")
ALSO_OPEN = re.compile(r"대졸|공개\s*경쟁")

# 응답 항목의 필드 이름. 인증키로 실제 응답을 받으면 --raw 로 대조할 것.
F_ID = "recrutPblntSn"
F_INST = "instNm"
F_TITLE = "recrutPbancTtl"
F_NCS = "ncsCdNmLst"
F_REGION = "workRgnNmLst"
F_HIRE = "hireTypeNmLst"
F_CAREER = "recrutSeNm"
F_EDU = "acbgCondNmLst"
F_COUNT = "recrutNope"
F_BEGIN = "pbancBgngYmd"
F_END = "pbancEndYmd"
F_PREFER = "prefCondCn"
F_URL = "srcUrl"
REQUIRED = (F_ID, F_INST, F_TITLE, F_NCS, F_REGION, F_HIRE, F_END)


class AlioError(Exception):
    pass


def load_key():
    key = os.environ.get("ALIO_SERVICE_KEY", "").strip()
    env_file = HERE / ".env"
    if not key and env_file.exists():
        for line in env_file.read_text(encoding="utf-8-sig").splitlines():
            name, sep, value = line.partition("=")
            if sep and name.strip() == "ALIO_SERVICE_KEY":
                key = value.strip().strip("\"'")
    if not key:
        raise AlioError("인증키가 없습니다. job-crawler/.env 에 ALIO_SERVICE_KEY=발급받은키 를 넣으세요.")
    # 포털은 인코딩 키와 디코딩 키를 둘 다 주므로, 어느 쪽을 넣어도 되게 한 번 푼다.
    return urllib.parse.unquote(key)


def read_url(url, waits=(10, 30, 60)):
    """서버가 연결을 끊거나 5xx를 돌려주면 잠시 뒤 다시 시도한다."""
    for wait in (*waits, None):
        try:
            with urllib.request.urlopen(url, timeout=30) as response:
                return response.read().decode("utf-8")
        except urllib.error.HTTPError as error:
            if error.code < 500 or wait is None:
                detail = error.read().decode("utf-8", "replace")
                raise AlioError(f"API 호출 실패 (HTTP {error.code})\n{detail[:500]}") from None
        except (OSError, http.client.HTTPException) as error:
            if wait is None:
                raise AlioError(f"API에 접속하지 못했습니다: {error}") from None
        time.sleep(wait)


def fetch_page(key, page, rows):
    query = urllib.parse.urlencode(
        {"serviceKey": key, "resultType": "json", "ongoingYn": "Y", "pageNo": page, "numOfRows": rows}
    )
    body = read_url(f"{BASE_URL}/list?{query}")

    try:
        data = json.loads(body)
    except json.JSONDecodeError:
        raise AlioError(f"JSON이 아닌 응답을 받았습니다.\n{body[:500]}") from None
    if not isinstance(data, dict) or not isinstance(data.get("result"), list):
        raise AlioError(f"예상과 다른 응답 구조입니다.\n{body[:500]}")
    return data


def fetch_all(key, rows=100, fetch=fetch_page):
    items, page = [], 1
    while True:
        data = fetch(key, page, rows)
        batch = data["result"]
        items.extend(batch)
        total = int(data.get("totalCount") or 0)
        if not batch or len(items) >= total:
            return items
        page += 1


def check_fields(items):
    if not items:
        return
    missing = [name for name in REQUIRED if name not in items[0]]
    if missing:
        raise AlioError(
            f"응답에 없는 필드: {', '.join(missing)}\n실제 필드: {', '.join(items[0])}"
        )


def is_ict(item):
    title = str(item.get(F_TITLE) or "").upper()
    return NCS_KEYWORD in str(item.get(F_NCS) or "") or any(word in title for word in TITLE_KEYWORDS)


def is_wanted_hire(item):
    # "비정규직"에 "정규직"이 들어 있으므로 부분 문자열이 아니라 항목 단위로 비교한다.
    types = str(item.get(F_HIRE) or "").split(",")
    return any(name.strip() in HIRE_TYPES for name in types)


def is_restricted(item):
    title = str(item.get(F_TITLE) or "")
    return bool(RESTRICTED.search(title)) and not OPEN_TRACK.search(title)


def is_wanted_intern(item):
    types = [name.strip() for name in str(item.get(F_HIRE) or "").split(",")]
    regions = str(item.get(F_REGION) or "")
    fields = str(item.get(F_NCS) or "")
    return (
        INTERN_TYPE in types
        and any(name in regions for name in INTERN_REGIONS)
        and (any(name in fields for name in GENERAL_FIELDS) or is_ict(item))
    )


def is_not_eligible(item):
    # 대졸 지원자가 낼 수 없는 고졸 채용과 제한경쟁. 대졸·일반전형·공개경쟁을 함께 뽑으면 남긴다.
    title = str(item.get(F_TITLE) or "")
    return bool(NOT_ELIGIBLE.search(title)) and not (OPEN_TRACK.search(title) or ALSO_OPEN.search(title))


def is_experienced_only(item):
    # "신입+경력"은 신입도 지원할 수 있으므로 남긴다.
    return str(item.get(F_CAREER) or "").strip() == "경력"


def is_wanted(item):
    if is_restricted(item) or is_not_eligible(item) or is_experienced_only(item):
        return False
    return ((is_ict(item) and is_wanted_hire(item)) or is_wanted_intern(item))


def region_rank(item):
    regions = str(item.get(F_REGION) or "")
    for rank, name in enumerate(REGION_PRIORITY):
        if name in regions:
            return rank
    return len(REGION_PRIORITY)


def parse_date(value):
    text = str(value or "").replace("-", "")
    try:
        return dt.datetime.strptime(text, "%Y%m%d").date()
    except ValueError:
        return None


def sort_key(item):
    return region_rank(item), parse_date(item.get(F_END)) or dt.date.max


def save(items, path, today):
    columns = [
        ("마감일", None, 12), ("D-day", None, 8), ("기관", F_INST, 24), ("공고명", F_TITLE, 60),
        ("근무지", F_REGION, 18), ("고용형태", F_HIRE, 16), ("채용구분", F_CAREER, 12),
        ("학력", F_EDU, 16), ("인원", F_COUNT, 7), ("직무분야", F_NCS, 30),
        ("시작일", F_BEGIN, 12), ("우대조건", F_PREFER, 50), ("링크", F_URL, 50),
    ]
    book = Workbook()
    sheet = book.active
    sheet.title = "진행중"
    sheet.append([title for title, _, _ in columns])
    for item in items:
        end = parse_date(item.get(F_END))
        row = [end, (end - today).days if end else None]
        row += [item.get(field) for _, field, _ in columns[2:]]
        sheet.append(row)
        current = sheet.max_row
        sheet.cell(current, 1).number_format = "yyyy-mm-dd"
        link = sheet.cell(current, len(columns))
        if str(link.value or "").startswith(("http://", "https://")):
            link.hyperlink = link.value
            link.style = "Hyperlink"
        # 외부에서 받은 문자열이 '='로 시작해도 수식으로 실행되지 않게 한다.
        for cell in sheet[current]:
            if cell.data_type == "f":
                cell.data_type = "s"
    for index, (_, _, width) in enumerate(columns):
        sheet.column_dimensions[sheet.cell(1, index + 1).column_letter].width = width
        sheet.cell(1, index + 1).font = Font(bold=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    book.save(path)


def to_mail(item):
    return {"id": item.get(F_ID), "company": item.get(F_INST), "title": item.get(F_TITLE),
            "region": item.get(F_REGION), "deadline": parse_date(item.get(F_END)), "url": item.get(F_URL),
            "field": item.get(F_NCS), "hire": item.get(F_HIRE), "career": item.get(F_CAREER),
            "prefer": item.get(F_PREFER)}


def main():
    parser = argparse.ArgumentParser(description="잡알리오 채용공고 수집")
    parser.add_argument("--all", action="store_true", help="필터 없이 전부 저장")
    parser.add_argument("--raw", action="store_true", help="첫 번째 공고의 원본 필드 출력")
    args = parser.parse_args()
    if sys.stdout is None:
        # 작업 스케줄러가 pythonw로 실행하면 화면이 없으므로 결과를 로그 파일에 남긴다.
        sys.stdout = sys.stderr = open(HERE / "alio.log", "a", encoding="utf-8", buffering=1)
        print(f"--- {dt.datetime.now():%Y-%m-%d %H:%M}")
    sys.stdout.reconfigure(encoding="utf-8")

    try:
        key = load_key()
        if args.raw:
            print(json.dumps(fetch_page(key, 1, 1)["result"], ensure_ascii=False, indent=2))
            return 0
        items = fetch_all(key)
        check_fields(items)
        picked = sorted((i for i in items if args.all or is_wanted(i)), key=sort_key)
        save(picked, OUTPUT, dt.date.today())
    except PermissionError:
        print(f"{OUTPUT.name} 파일이 열려 있으면 닫고 다시 실행하세요.", file=sys.stderr)
        return 1
    except AlioError as error:
        print(error, file=sys.stderr)
        return 1

    print(f"진행 중 공고 {len(items)}건 중 {len(picked)}건 저장: {OUTPUT}")
    if not args.all:
        try:
            print(mailer.notify("잡알리오", [to_mail(i) for i in picked], dt.date.today()))
        except mailer.MailError as error:
            print(error, file=sys.stderr)
            return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
