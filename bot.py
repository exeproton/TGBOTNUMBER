"""Telegram customer lookup by the last four digits found anywhere in a row."""

import logging
import os
import re
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from openpyxl import load_workbook
import psycopg
from telegram import Update
from telegram.ext import Application, CommandHandler, ContextTypes, MessageHandler, filters

load_dotenv()

logging.basicConfig(
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
ALLOWED_GROUP_ID = os.getenv("ALLOWED_GROUP_ID", "").strip()
CUSTOMERS_FILE = Path(os.getenv("CUSTOMERS_FILE", "customers.xlsx").strip())
DATABASE_URL = os.getenv("DATABASE_URL", "").strip()
ADMIN_USER_IDS = {
    int(value.strip())
    for value in os.getenv("ADMIN_USER_IDS", "").split(",")
    if value.strip().isdigit()
}

SUFFIX_PATTERN = re.compile(r"^\*(\d{4})$")
DIGIT_SEQUENCE_PATTERN = re.compile(r"(?<!\d)\d(?:[\s().-]*\d){3,}(?!\d)")
MAX_RESULTS = 10
MAX_FIELD_LENGTH = 280


def cell_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def column_kind(header: str) -> str | None:
    normalized = re.sub(r"[^0-9a-z가-힣]", "", header.casefold())
    if any(word in normalized for word in ("이름", "성명", "name")):
        return "name"
    if any(word in normalized for word in ("전화", "휴대폰", "연락처", "번호", "phone", "mobile", "tel")):
        return "number"
    if any(word in normalized for word in ("기타", "비고", "메모", "note", "memo", "other")):
        return "other"
    return None


def has_suffix(value: object, suffix: str) -> bool:
    text = cell_text(value)
    for match in DIGIT_SEQUENCE_PATTERN.finditer(text):
        digits = re.sub(r"\D", "", match.group(0))
        if digits.endswith(suffix):
            return True
    return False


def find_records(suffix: str) -> list[dict[str, str]]:
    if not CUSTOMERS_FILE.is_file() and not DATABASE_URL:
        raise FileNotFoundError

    matches = []
    if CUSTOMERS_FILE.is_file():
        workbook = load_workbook(CUSTOMERS_FILE, read_only=True, data_only=True)
        try:
            sheet = workbook["고객"] if "고객" in workbook.sheetnames else workbook[workbook.sheetnames[0]]
            rows = sheet.iter_rows(values_only=True)
            headers = next(rows, ())
            kinds = [column_kind(cell_text(value)) for value in headers]
            name_index = next((i for i, kind in enumerate(kinds) if kind == "name"), 0)
            number_index = next((i for i, kind in enumerate(kinds) if kind == "number"), 1)
            other_indexes = [i for i, kind in enumerate(kinds) if kind == "other"]
            if not other_indexes:
                other_indexes = [i for i in range(len(headers)) if i not in {name_index, number_index}]

            for row in rows:
                if not any(has_suffix(value, suffix) for value in row):
                    continue
                values = [cell_text(value) for value in row]
                name = values[name_index] if name_index < len(values) else ""
                number = values[number_index] if number_index < len(values) else ""
                if not number or not has_suffix(number, suffix):
                    number = next((value for value in values if has_suffix(value, suffix)), number)
                other = " / ".join(values[i] for i in other_indexes if i < len(values) and values[i])
                matches.append({"name": name, "number": number, "other": other})
        finally:
            workbook.close()

    if DATABASE_URL:
        with psycopg.connect(DATABASE_URL) as connection:
            with connection.cursor() as cursor:
                cursor.execute(
                    """CREATE TABLE IF NOT EXISTS customers (
                        id BIGSERIAL PRIMARY KEY,
                        name TEXT NOT NULL,
                        phone TEXT NOT NULL,
                        other TEXT NOT NULL DEFAULT '',
                        created_by BIGINT,
                        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                    )"""
                )
                cursor.execute(
                    """SELECT name, phone, other FROM customers
                       WHERE RIGHT(REGEXP_REPLACE(COALESCE(name, ''), '[^0-9]', '', 'g'), 4) = %s
                          OR RIGHT(REGEXP_REPLACE(COALESCE(phone, ''), '[^0-9]', '', 'g'), 4) = %s
                          OR RIGHT(REGEXP_REPLACE(COALESCE(other, ''), '[^0-9]', '', 'g'), 4) = %s
                       ORDER BY created_at DESC""",
                    (suffix, suffix, suffix),
                )
                matches.extend(
                    {"name": name or "", "number": phone or "", "other": other or ""}
                    for name, phone, other in cursor.fetchall()
                )
    return matches


def add_customer(name: str, phone: str, other: str, user_id: int | None) -> None:
    if not DATABASE_URL:
        raise RuntimeError("DATABASE_URL is not configured")
    with psycopg.connect(DATABASE_URL) as connection:
        with connection.cursor() as cursor:
            cursor.execute(
                """CREATE TABLE IF NOT EXISTS customers (
                    id BIGSERIAL PRIMARY KEY,
                    name TEXT NOT NULL,
                    phone TEXT NOT NULL,
                    other TEXT NOT NULL DEFAULT '',
                    created_by BIGINT,
                    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )"""
            )
            cursor.execute(
                "INSERT INTO customers (name, phone, other, created_by) VALUES (%s, %s, %s, %s)",
                (name, phone, other, user_id),
            )


async def audit_lookup(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    suffix: str,
    result_count: int | str,
) -> None:
    if not ADMIN_USER_IDS:
        return
    user = update.effective_user
    chat = update.effective_chat
    user_label = user.full_name if user else "알 수 없음"
    user_id = user.id if user else "알 수 없음"
    chat_label = (chat.title or str(chat.id)) if chat else "알 수 없음"
    timestamp = datetime.now(ZoneInfo("Asia/Seoul")).strftime("%Y-%m-%d %H:%M:%S")
    message = (
        f"고객 조회 기록\n직원: {user_label} ({user_id})\n"
        f"방: {chat_label}\n검색 끝번호: {suffix}\n결과: {result_count}\n시각: {timestamp}"
    )
    for admin_id in ADMIN_USER_IDS:
        try:
            await context.bot.send_message(chat_id=admin_id, text=message)
        except Exception:
            logger.exception("Could not send lookup audit to an admin")


async def run_lookup(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    suffix: str,
) -> None:
    message = update.effective_message
    chat = update.effective_chat
    if message is None or chat is None or chat.type not in {"group", "supergroup"}:
        return
    if not ALLOWED_GROUP_ID or str(chat.id) != ALLOWED_GROUP_ID:
        return

    try:
        matches = find_records(suffix)
    except FileNotFoundError:
        await message.reply_text("고객 엑셀 파일을 찾지 못했습니다. 관리자에게 문의해 주세요.")
        await audit_lookup(update, context, suffix, "파일 없음")
        return
    except Exception:
        logger.exception("Customer workbook lookup failed")
        await message.reply_text("고객 파일을 읽지 못했습니다. 관리자에게 문의해 주세요.")
        await audit_lookup(update, context, suffix, "오류")
        return

    await audit_lookup(update, context, suffix, len(matches))
    if not matches:
        await message.reply_text(f"끝번호 {suffix}로 검색된 고객이 없습니다.")
        return

    lines = [f"끝번호 {suffix} 검색 결과: {len(matches)}건"]
    for index, record in enumerate(matches[:MAX_RESULTS], start=1):
        name = record["name"] or "(이름 없음)"
        number = record["number"] or "(번호 없음)"
        other = record["other"]
        if len(other) > MAX_FIELD_LENGTH:
            other = other[:MAX_FIELD_LENGTH] + "…"
        lines.append(f"\n{index}. {name}\n번호: {number}")
        if other:
            lines.append(f"기타: {other}")
    if len(matches) > MAX_RESULTS:
        lines.append(f"\n상위 {MAX_RESULTS}건만 표시했습니다.")
    await message.reply_text("\n".join(lines))


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.effective_message.reply_text(
        "그룹방에서 * 뒤에 전화번호 끝 4자리를 입력하면 고객을 조회합니다."
    )


async def star_lookup(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    text = update.effective_message.text.strip()
    match = SUFFIX_PATTERN.fullmatch(text)
    if match:
        await run_lookup(update, context, match.group(1))


async def command_lookup(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if len(context.args) != 1 or not re.fullmatch(r"\d{4}", context.args[0]):
        await update.effective_message.reply_text("사용법: /lookup 5435 또는 *5435")
        return
    await run_lookup(update, context, context.args[0])


async def command_add(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    if message is None or chat is None or chat.type not in {"group", "supergroup"}:
        return
    if not ALLOWED_GROUP_ID or str(chat.id) != ALLOWED_GROUP_ID:
        return

    payload = message.text.partition(" ")[2].strip()
    parts = [part.strip() for part in payload.split("|", maxsplit=2)]
    if len(parts) < 2 or not parts[0] or not parts[1]:
        await message.reply_text("사용법: /add 이름 | 번호 | 기타(선택)")
        return

    name, phone = parts[0], parts[1]
    other = parts[2] if len(parts) == 3 else ""
    digits = re.sub(r"\D", "", phone)
    if len(digits) < 8:
        await message.reply_text("번호를 확인해 주세요. 010 또는 숫자 8자리 이상이어야 합니다.")
        return
    try:
        add_customer(name, phone, other, update.effective_user.id if update.effective_user else None)
    except RuntimeError:
        await message.reply_text("실시간 추가용 데이터베이스가 아직 연결되지 않았습니다.")
        return
    except Exception:
        logger.exception("Customer insert failed")
        await message.reply_text("고객 정보를 저장하지 못했습니다. 관리자에게 문의해 주세요.")
        return

    await message.reply_text(f"추가 완료. *{digits[-4:]}로 바로 조회할 수 있습니다.")


def main() -> None:
    if not TOKEN or TOKEN == "put-your-token-here":
        raise RuntimeError("TELEGRAM_BOT_TOKEN을 .env 파일에 설정해 주세요.")

    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("lookup", command_lookup))
    app.add_handler(CommandHandler("add", command_add))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, star_lookup))
    logger.info("Bot is starting")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
