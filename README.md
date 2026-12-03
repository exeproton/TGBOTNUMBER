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

여러 번호를 전체 번호로 한 번에 확인하려면 `*조회`를 첫 줄에 보내고, 아래에 번호를 한 줄씩 입력합니다. 공백과 하이픈은 비교할 때 무시되며, 일치한 모든 행(최대 10건씩)이 표시됩니다.

```text
*조회
01011118888
5921-1545
11118888
010 1111 8888
```

그룹방에서 여러 고객을 한 번에 추가하려면 `+추가`를 첫 줄에 보내고, 아래에 한 줄당 한 명씩 입력합니다. 번호 안에는 공백을 넣지 않고, 번호 뒤의 나머지 문장은 `기타`로 저장합니다.

```text
+추가
홍길동 01012345678 오후 연락 요청
김영희 0212345678 기존 문의 고객
```

각 줄은 `이름 번호 기타` 순서로 읽습니다. 번호는 공백 없이 입력하며, 기타 내용은 비워도 됩니다. 새 고객은 `CUSTOMERS_FILE`에 지정한 엑셀 파일에 직접 추가되며 즉시 검색됩니다. Railway에서는 파일을 서비스의 영구 볼륨에 두고 `CUSTOMERS_FILE=/data/customers.xlsx`로 설정해야 배포 후에도 데이터가 남습니다. `ALLOWED_GROUP_ID`도 설정해야 조회와 추가가 허용됩니다.

`CUSTOMERS_FILE`에 엑셀 파일 경로를 지정합니다. 열 제목은 `이름`, `번호`, `기타`를 권장합니다. 관리자 개인 메시지를 받으려면 관리자가 먼저 봇과의 대화에서 `/start`를 눌러야 합니다. Railway CLI의 `railway volume files download /customers.xlsx ./customers.xlsx` 명령으로 볼륨의 최신 파일을 내려받을 수 있습니다.

`*5435` 같은 일반 메시지를 그룹에서 받으려면 BotFather에서 `/setprivacy`를 실행하고 해당 봇의 Privacy Mode를 `Disable`로 바꾼 뒤, 봇을 그룹에서 제거하고 다시 추가합니다. 그룹 ID를 확인하면 `.env`의 `ALLOWED_GROUP_ID`에 설정합니다.
