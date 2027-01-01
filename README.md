# gonggo-moa (공고모아)

취업 준비생이 함께 쓰려고 만든 채용공고 모음 도구입니다. 공식 API로 전산·IT 공고와 체험형 인턴 공고를 읽어 엑셀 파일로 저장합니다.
비영리로 사용하며 판매하지 않습니다.

| 파일 | 출처 |
|---|---|
| `alio.py` | [재정경제부 공공기관 채용정보 API](https://www.data.go.kr/data/15125273/openapi.do) |
| `saramin.py` | [사람인 채용정보 API](https://oapi.saramin.co.kr/) |

## 실행

Python 3와 `openpyxl`이 필요합니다.

```
pip install openpyxl
```

같은 폴더에 `.env` 파일을 만들고 발급받은 키를 넣습니다.

```
ALIO_SERVICE_KEY=
SARAMIN_ACCESS_KEY=
```

```
python alio.py
python saramin.py
```

## 새 공고 메일 (선택)

`.env`에 아래 항목을 넣으면 처음 보는 공고만 메일로 보냅니다. 새 공고가 없는 날에는 없다는 안내 메일을 보냅니다. 비워 두면 메일을 보내지 않습니다.

```
MAIL_ADDRESS=
MAIL_APP_PASSWORD=
MAIL_TO=
```

gmail 또는 naver 계정과 앱 비밀번호를 사용합니다. `MAIL_TO`를 비우면 보내는 계정으로 받습니다.
`python mailer.py`로 시험 메일을 보낼 수 있습니다.

`spec.txt`에 `이름 = 키워드, 키워드` 형식으로 내 스펙을 적으면, 우대조건에 그 키워드가 많이 나오는 공고부터 보냅니다.

자격사항을 마크다운 표(첫 열 `이름`, 마지막 열 `찾을 단어`)로 관리한다면 `.env`의 `SPEC_FILE`에 파일 경로를 적어 함께 사용할 수 있습니다.

## 노션 지원 추천 (선택)

메일 맨 위에, 노션 지원 현황에서 아직 지원하지 않은 기업을 마감이 빠른 순서로 두 곳 보여 줍니다.

1. 노션에서 읽기 권한만 있는 내부 통합을 만들고, 지원 현황 데이터베이스에 연결합니다.
2. `.env`에 `NOTION_TOKEN=`, `NOTION_DATABASE_ID=`를 넣습니다.
3. GitHub Actions를 쓴다면 `setup_secrets.ps1`을 다시 실행합니다.

데이터베이스에는 `기업명`(제목), `지원상태`(상태), `마감일`(날짜), `URL` 속성이 필요합니다.

## PC 없이 매일 받기 (GitHub Actions)

`.github/workflows/job-mail.yml`이 매일 한국시간 07:17쯤 잡알리오 공고를 읽어 메일을 보냅니다. GitHub 사정에 따라 늦어질 수 있습니다.

1. `.env`를 채운 뒤 `powershell -ExecutionPolicy Bypass -File setup_secrets.ps1`로 Secret을 등록합니다.
2. 저장소의 Actions 탭에서 `채용공고 메일`을 한 번 실행해 확인합니다.

자격사항 파일을 고치면 1번을 다시 실행합니다. 공개 저장소는 60일 동안 활동이 없으면 예약 실행이 꺼집니다.

공고 데이터 출처: 잡알리오(공공기관 채용정보), 사람인.
