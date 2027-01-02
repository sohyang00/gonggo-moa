"""처음 보는 공고만 골라 메일로 보낸다. 새 공고가 없으면 없다고 알린다.

설정은 환경변수 또는 같은 폴더의 .env 파일에서 읽는다.
  MAIL_ADDRESS       보내는 계정 (gmail 또는 naver)
  MAIL_APP_PASSWORD  메일 서비스에서 발급한 앱 비밀번호
  MAIL_TO            받는 주소 (비우면 MAIL_ADDRESS)
  SPEC_FILE          자격사항 표가 있는 마크다운 파일 경로 (선택)
  NOTION_TOKEN, NOTION_DATABASE_ID  지원 추천 문구 (선택, notion.py)

보낸 공고 번호는 seen_<출처>.json 에 적어 두고 다시 보내지 않는다.

같은 폴더의 spec.txt 에 내 스펙을 적으면 우대조건에 언급된 항목이 많은 공고부터 보낸다.

  python mailer.py   설정 확인용 시험 메일 보내기
"""

import datetime as dt
import html
import json
import os
import smtplib
import sys
from email.message import EmailMessage
from pathlib import Path

import notion

HERE = Path(__file__).resolve().parent
SMTP_HOSTS = {"gmail.com": "smtp.gmail.com", "naver.com": "smtp.naver.com"}
SMTP_PORT = 465


class MailError(Exception):
    pass


def load_settings():
    values = {}
    env_file = HERE / ".env"
    if env_file.exists():
        for line in env_file.read_text(encoding="utf-8-sig").splitlines():
            name, sep, value = line.partition("=")
            if sep:
                values[name.strip()] = value.strip().strip("\"'")
    for name in ("MAIL_ADDRESS", "MAIL_APP_PASSWORD", "MAIL_TO", "MAIL_HOST", "SPEC_FILE",
                 "NOTION_TOKEN", "NOTION_DATABASE_ID"):
        if os.environ.get(name):
            values[name] = os.environ[name].strip()
    return values


def send(settings, subject, text, body_html, smtp=smtplib.SMTP_SSL):
    address = settings["MAIL_ADDRESS"]
    host = settings.get("MAIL_HOST") or SMTP_HOSTS.get(address.rpartition("@")[2].lower(), "smtp.gmail.com")
    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = address
    message["To"] = settings.get("MAIL_TO") or address
    message.set_content(text)
    message.add_alternative(body_html, subtype="html")
    # 구글은 앱 비밀번호를 네 글자씩 띄어 보여 주므로 공백을 지운다.
    password = settings["MAIL_APP_PASSWORD"].replace(" ", "")
    try:
        with smtp(host, SMTP_PORT, timeout=30) as server:
            server.login(address, password)
            server.send_message(message)
    except smtplib.SMTPAuthenticationError:
        raise MailError("메일 로그인에 실패했습니다. MAIL_ADDRESS 와 앱 비밀번호를 확인하세요.") from None
    except (OSError, smtplib.SMTPException, UnicodeError) as error:
        raise MailError(f"메일을 보내지 못했습니다: {error}") from None


def describe(job, today):
    end = job.get("deadline")
    if not isinstance(end, dt.date):
        return str(end or "마감일 미정")
    days = (end - today).days
    return f"{end:%m/%d} 마감 (D-{days})" if days > 0 else f"{end:%m/%d} 마감 (오늘)"


def load_spec(folder=HERE):
    """spec.txt 의 '이름 = 키워드, 키워드' 줄을 읽는다. 키워드가 없으면 이름으로 찾는다."""
    path = folder / "spec.txt"
    if not path.exists():
        return []
    spec = []
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        name, _, words = line.partition("=")
        name = name.strip()
        keywords = [w.strip().casefold() for w in words.split(",") if w.strip()]
        if name:
            spec.append((name, keywords or [name.casefold()]))
    return spec


def load_table(path):
    """자격사항 마크다운 표에서 이름이 적힌 줄만 읽는다. 열: 이름 | ... | 찾을 단어"""
    spec = []
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        if not line.strip().startswith("|"):
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        name = cells[0]
        if not name or name == "이름" or not name.strip("-: "):
            continue
        words = cells[-1] if len(cells) > 1 else ""
        keywords = [w.strip().casefold() for w in words.split(",") if w.strip()]
        spec.append((name, keywords or [name.casefold()]))
    return spec


def matched(job, spec):
    text = str(job.get("prefer") or "").casefold()
    return [name for name, keywords in spec if any(word in text for word in keywords)]


def details(job, spec):
    rows = [(label, str(job[key])) for label, key in
            (("직무분야", "field"), ("고용형태", "hire"), ("채용구분", "career")) if job.get(key)]
    if spec and "prefer" in job:
        found = matched(job, spec)
        rows.append(("우대 해당", f"{len(found)}개: {', '.join(found)}" if found else "확인된 항목 없음"))
    return rows


def group_by_company(jobs):
    """기관마다 대표 공고 하나와 나머지 공고를 묶는다. 고졸·제한경쟁 공고는 대표에서 뒤로 민다."""
    groups = {}
    for job in jobs:
        groups.setdefault(str(job["company"]), []).append(job)
    for group in groups.values():
        group.sort(key=lambda job: any(word in str(job["title"]) for word in ("고졸", "제한경쟁")))
    return [(group[0], group[1:]) for group in groups.values()]


def compose(source, jobs, today, spec=()):
    # 우대조건이 많이 겹치는 공고를 앞에 둔다. 개수가 같으면 원래 순서를 유지한다.
    jobs = sorted(jobs, key=lambda job: -len(matched(job, spec)))
    lines, blocks = [], []
    groups = group_by_company(jobs)
    for job, others in groups:
        when, url = describe(job, today), str(job.get("url") or "")
        rows = details(job, spec)
        if others:
            rows.append(("같은 기관", f"새 공고 {len(others)}건 더 있음"))
        extra = "".join(f"{label}: {value}\n" for label, value in rows)
        lines.append(f"[{when}] {job['company']} - {job['title']} ({job.get('region') or ''})\n{extra}{url}")
        extra_html = "".join(f"<br>{label}: {html.escape(value)}" for label, value in rows)
        title = html.escape(str(job["title"]))
        if url.startswith(("http://", "https://")):
            title = f'<a href="{html.escape(url)}">{title}</a>'
        blocks.append(
            f"<p><b>{html.escape(str(job['company']))}</b> · {html.escape(when)}<br>{title}<br>"
            f"<span style='color:#666'>{html.escape(str(job.get('region') or ''))}{extra_html}</span></p>"
        )
    subject = f"[공고모아] {source} 새 공고 {len(groups)}곳"
    return subject, "\n\n".join(lines), "".join(blocks)


def notify(source, jobs, today, smtp=smtplib.SMTP_SSL, settings=None, folder=HERE):
    """새 공고를 메일로 보내고 결과를 한 줄로 돌려준다. 보내기에 성공해야 '본 공고'로 기록한다."""
    settings = load_settings() if settings is None else settings
    if not settings.get("MAIL_ADDRESS") or not settings.get("MAIL_APP_PASSWORD"):
        return "메일 설정이 없어 보내지 않았습니다."

    seen_file = folder / f"seen_{source}.json"
    seen = set(json.loads(seen_file.read_text(encoding="utf-8"))) if seen_file.exists() else set()
    new = [job for job in jobs if str(job["id"]) not in seen]
    advice, advice_html = notion.section(settings, today)
    if not new:
        notice = "오늘은 새로 올라온 채용공고가 없었습니다."
        send(settings, f"[공고모아] {source} 오늘 새 공고 없음", advice + notice,
             f"{advice_html}<p>{notice}</p>", smtp=smtp)
        return "새 공고가 없다는 안내 메일을 보냈습니다."

    spec, warning = load_spec(folder), ""
    table = settings.get("SPEC_FILE")
    if table:
        if Path(table).is_file():
            spec += load_table(Path(table))
        else:
            warning = " (SPEC_FILE 을 찾지 못해 자격사항은 반영하지 않았습니다.)"
    subject, text, body_html = compose(source, new, today, spec)
    send(settings, subject, advice + text, advice_html + body_html, smtp=smtp)
    seen.update(str(job["id"]) for job in new)
    seen_file.write_text(json.dumps(sorted(seen)), encoding="utf-8")
    return f"새 공고 {len(new)}건을 메일로 보냈습니다.{warning}"


def main():
    settings = load_settings()
    if not settings.get("MAIL_ADDRESS") or not settings.get("MAIL_APP_PASSWORD"):
        print(".env 에 MAIL_ADDRESS 와 MAIL_APP_PASSWORD 를 넣으세요.", file=sys.stderr)
        return 1
    try:
        send(settings, "[공고모아] 시험 메일", "메일 설정이 정상입니다.", "<p>메일 설정이 정상입니다.</p>")
    except MailError as error:
        print(error, file=sys.stderr)
        return 1
    print("시험 메일을 보냈습니다.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
