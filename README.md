# gonggo-moa (공고모아)

취업 준비생이 함께 쓰려고 만든 채용공고 모음 도구입니다. 공식 API로 전산·IT 공고를 읽어 엑셀 파일로 저장합니다.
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

공고 데이터 출처: 잡알리오(공공기관 채용정보), 사람인.
