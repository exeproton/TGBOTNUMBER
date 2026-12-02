# Gongdata Telegram Bot

## 로컬 실행

1. `@BotFather`에서 받은 토큰을 넣어 `.env.example`을 복사하고 파일 이름을 `.env`로 바꿉니다.
2. `.env`에서 `TELEGRAM_BOT_TOKEN` 값을 실제 토큰으로 바꿉니다.
3. VS Code 터미널(PowerShell)에서 아래 명령을 실행합니다.

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
py bot.py
```

토큰은 `.env`에만 보관하며 코드나 채팅에 올리지 않습니다. `.env`는 Git에 포함되지 않습니다.

그룹방에서 `*5435` 또는 `/lookup 5435`를 보내면 엑셀 각 행의 모든 셀에서 끝 4자리를 검색합니다. 검색된 행의 이름, 번호, 기타 내용을 방에 표시하고 조회자와 시각을 관리자에게 개인 메시지로 남깁니다.

그룹방에서 새 고객을 추가하려면 다음 형식을 사용합니다.

```text
/add 이름 | 번호 | 기타(선택)
```

예: `/add 홍길동 | 01012345678 | 오후 연락 요청`

실시간 추가는 Railway 프로젝트에 PostgreSQL 서비스를 연결하고 봇 서비스의 `DATABASE_URL` 환경변수에 PostgreSQL 연결 문자열을 설정해야 합니다. 추가된 데이터는 DB에 저장되고 바로 `*5678`처럼 검색할 수 있습니다. 엑셀 파일은 기존 고객 조회용으로 함께 사용할 수 있습니다. `ALLOWED_GROUP_ID`도 설정해야 조회와 추가가 허용됩니다.

`CUSTOMERS_FILE`에 엑셀 파일 경로를 지정합니다. 열 제목은 `이름`, `번호`, `기타`를 권장합니다. 관리자 개인 메시지를 받으려면 관리자가 먼저 봇과의 대화에서 `/start`를 눌러야 합니다.

`*5435` 같은 일반 메시지를 그룹에서 받으려면 BotFather에서 `/setprivacy`를 실행하고 해당 봇의 Privacy Mode를 `Disable`로 바꾼 뒤, 봇을 그룹에서 제거하고 다시 추가합니다. 그룹 ID를 확인하면 `.env`의 `ALLOWED_GROUP_ID`에 설정합니다.
