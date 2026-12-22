"""처음 보는 공고만 골라 메일로 보낸다.

설정은 환경변수 또는 같은 폴더의 .env 파일에서 읽는다.
  MAIL_ADDRESS       보내는 계정 (gmail 또는 naver)
  MAIL_APP_PASSWORD  메일 서비스에서 발급한 앱 비밀번호
  MAIL_TO            받는 주소 (비우면 MAIL_ADDRESS)

보낸 공고 번호는 seen_<출처>.json 에 적어 두고 다시 보내지 않는다.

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
    for name in ("MAIL_ADDRESS", "MAIL_APP_PASSWORD", "MAIL_TO", "MAIL_HOST"):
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


def compose(source, jobs, today):
    lines, blocks = [], []
    for job in jobs:
        when, url = describe(job, today), str(job.get("url") or "")
        lines.append(f"[{when}] {job['company']} - {job['title']} ({job.get('region') or ''})\n{url}")
        title = html.escape(str(job["title"]))
        if url.startswith(("http://", "https://")):
            title = f'<a href="{html.escape(url)}">{title}</a>'
        blocks.append(
            f"<p><b>{html.escape(str(job['company']))}</b> · {html.escape(when)}<br>{title}<br>"
            f"<span style='color:#666'>{html.escape(str(job.get('region') or ''))}</span></p>"
        )
    subject = f"[공고모아] {source} 새 공고 {len(jobs)}건"
    return subject, "\n\n".join(lines), "".join(blocks)


def notify(source, jobs, today, smtp=smtplib.SMTP_SSL, settings=None, folder=HERE):
    """새 공고를 메일로 보내고 결과를 한 줄로 돌려준다. 보내기에 성공해야 '본 공고'로 기록한다."""
    settings = load_settings() if settings is None else settings
    if not settings.get("MAIL_ADDRESS") or not settings.get("MAIL_APP_PASSWORD"):
        return "메일 설정이 없어 보내지 않았습니다."

    seen_file = folder / f"seen_{source}.json"
    seen = set(json.loads(seen_file.read_text(encoding="utf-8"))) if seen_file.exists() else set()
    new = [job for job in jobs if str(job["id"]) not in seen]
    if not new:
        return "새 공고가 없어 메일을 보내지 않았습니다."

    send(settings, *compose(source, new, today), smtp=smtp)
    seen.update(str(job["id"]) for job in new)
    seen_file.write_text(json.dumps(sorted(seen)), encoding="utf-8")
    return f"새 공고 {len(new)}건을 메일로 보냈습니다."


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
