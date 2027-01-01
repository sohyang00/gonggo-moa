"""노션 지원 현황에서 아직 지원하지 않은 기업을 읽어 메일에 넣을 추천 문구를 만든다.

설정(환경변수 또는 .env)
  NOTION_TOKEN        노션 통합(integration)의 읽기 전용 토큰
  NOTION_DATABASE_ID  지원 현황 데이터베이스 ID

속성 이름: 기업명(제목), 지원상태(상태), 마감일(날짜), URL
둘 중 하나라도 비어 있으면 아무것도 넣지 않는다.
실행 기록이 공개될 수 있으므로 읽은 내용은 화면에 출력하지 않는다.
"""

import datetime as dt
import html
import http.client
import json
import urllib.request

API = "https://api.notion.com/v1"
VERSION = "2022-06-28"
PENDING = ("지원 전", "서류 작성 중")
LIMIT = 2
SUMMARY_LINES = 4
HEADING = "오늘은 이 기업들에 지원해보면 어떨까요?"


def call(token, path, body=None):
    request = urllib.request.Request(
        f"{API}/{path}",
        data=None if body is None else json.dumps(body).encode("utf-8"),
        headers={"Authorization": f"Bearer {token}", "Notion-Version": VERSION,
                 "Content-Type": "application/json"},
    )
    with urllib.request.urlopen(request, timeout=30) as response:
        return json.load(response)


def plain(parts):
    return "".join(part.get("plain_text", "") for part in parts or []).strip()


def read_page(page):
    props = page["properties"]
    end = (props.get("마감일") or {}).get("date") or {}
    text = end.get("end") or end.get("start")
    return {
        "id": page["id"],
        "company": plain(props["기업명"]["title"]),
        "status": (props["지원상태"]["status"] or {}).get("name"),
        "deadline": dt.date.fromisoformat(text[:10]) if text else None,
        "url": (props.get("URL") or {}).get("url") or "",
    }


def pending(token, database, today, api=call):
    """지원 완료가 아니고 마감이 지나지 않은 기업을 마감이 빠른 순서로 돌려준다."""
    found, cursor = [], None
    while True:
        body = {"page_size": 100, **({"start_cursor": cursor} if cursor else {})}
        data = api(token, f"databases/{database}/query", body)
        found += [read_page(page) for page in data["results"]]
        cursor = data.get("next_cursor")
        if not data.get("has_more"):
            break
    left = [row for row in found if row["status"] in PENDING
            and (row["deadline"] is None or row["deadline"] >= today)]
    return sorted(left, key=lambda row: row["deadline"] or dt.date.max)


def summary(token, page_id, api=call):
    """페이지 본문의 앞쪽 글머리표 몇 줄을 채용 내용으로 쓴다."""
    blocks = api(token, f"blocks/{page_id}/children?page_size=100")["results"]
    lines = [plain(b["bulleted_list_item"]["rich_text"]) for b in blocks if b.get("type") == "bulleted_list_item"]
    return [line for line in lines if line][:SUMMARY_LINES]


def when(deadline, today):
    if deadline is None:
        return "마감일 미정"
    days = (deadline - today).days
    return f"{deadline:%m/%d} 마감 (D-{days})" if days else f"{deadline:%m/%d} 마감 (오늘)"


def section(settings, today, api=call):
    """메일 앞에 붙일 (글, HTML)을 돌려준다. 노션을 못 읽어도 공고 메일은 나가야 한다."""
    token, database = settings.get("NOTION_TOKEN"), settings.get("NOTION_DATABASE_ID")
    if not token or not database:
        return "", ""
    try:
        rows = pending(token, database, today, api)[:LIMIT]
        for row in rows:
            row["lines"] = summary(token, row["id"], api)
    except (OSError, http.client.HTTPException, ValueError, KeyError, TypeError) as error:
        print(f"노션 지원 현황을 읽지 못했습니다 ({type(error).__name__}).")
        notice = "노션 지원 현황을 읽지 못해 오늘 추천은 비워 두었습니다."
        return f"{notice}\n\n", f"<p>{notice}</p><hr>"
    if not rows:
        notice = "노션에 남은 지원 예정 기업이 없습니다. 아래 공고에서 골라 추가해 보세요."
        return f"{notice}\n\n", f"<p>{notice}</p><hr>"

    text, blocks = [HEADING], []
    for number, row in enumerate(rows, 1):
        head = f"{row['company']} · {when(row['deadline'], today)} · {row['status']}"
        link = row["url"] if row["url"].startswith(("http://", "https://")) else ""
        text.append("\n".join([f"{number}. {head}", *(f"   - {line}" for line in row["lines"]),
                               *([f"   {link}"] if link else [])]))
        items = "".join(f"<br>- {html.escape(line)}" for line in row["lines"])
        anchor = f'<br><a href="{html.escape(link)}">채용 공고 보기</a>' if link else ""
        blocks.append(f"<li><b>{html.escape(head)}</b>{items}{anchor}</li>")
    return "\n".join(text) + "\n\n", f"<p><b>{HEADING}</b></p><ol>{''.join(blocks)}</ol><hr>"
