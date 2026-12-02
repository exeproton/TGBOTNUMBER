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

현재 `/start`와 `/lookup 끝번호` 명령 처리 뼈대만 있습니다. 다음 단계에서 고객 엑셀의 열 이름과 그룹 ID, 로그를 받을 관리자 Telegram 숫자 ID를 설정하면 조회를 연결할 수 있습니다.
