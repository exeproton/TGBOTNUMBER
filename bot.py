"""Telegram customer lookup by the last four digits found anywhere in a row."""

import logging
import os
import re
from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from openpyxl import load_workbook
from openpyxl import Workbook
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


def has_full_number(value: object, number: str) -> bool:
    text = cell_text(value)
    return any(
        (digits := re.sub(r"\D", "", match.group(0))) == number
        or digits.endswith(number[-4:])
        for match in DIGIT_SEQUENCE_PATTERN.finditer(text)
    )


def find_records_matching(matcher: Callable[[object], bool]) -> list[dict[str, str]]:
    if not CUSTOMERS_FILE.is_file():
        raise FileNotFoundError

    matches = []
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
            if not any(matcher(value) for value in row):
                continue
            values = [cell_text(value) for value in row]
            name = values[name_index] if name_index < len(values) else ""
            number = values[number_index] if number_index < len(values) else ""
            if not number or not matcher(number):
                number = next((value for value in values if matcher(value)), number)
            other = " / ".join(values[i] for i in other_indexes if i < len(values) and values[i])
            matches.append({"name": name, "number": number, "other": other})
    finally:
        workbook.close()
    return matches


def find_records(suffix: str) -> list[dict[str, str]]:
    return find_records_matching(lambda value: has_suffix(value, suffix))


def find_records_by_full_number(number: str) -> list[dict[str, str]]:
    return find_records_matching(lambda value: has_full_number(value, number))


def add_customers(records: list[tuple[str, str, str]]) -> None:
    CUSTOMERS_FILE.parent.mkdir(parents=True, exist_ok=True)
    if CUSTOMERS_FILE.is_file():
        workbook = load_workbook(CUSTOMERS_FILE)
        sheet = workbook["고객"] if "고객" in workbook.sheetnames else workbook[workbook.sheetnames[0]]
        headers = [cell_text(sheet.cell(row=1, column=i).value) for i in range(1, max(sheet.max_column, 3) + 1)]
        kinds = [column_kind(value) for value in headers]
        name_index = next((i for i, kind in enumerate(kinds) if kind == "name"), 0)
        number_index = next((i for i, kind in enumerate(kinds) if kind == "number"), 1)
        other_index = next((i for i, kind in enumerate(kinds) if kind == "other"), 2)
        if not any(headers):
            sheet.cell(row=1, column=1, value="이름")
            sheet.cell(row=1, column=2, value="번호")
            sheet.cell(row=1, column=3, value="기타")
    else:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "고객"
        sheet.append(["이름", "번호", "기타"])
        name_index, number_index, other_index = 0, 1, 2

    for name, phone, other in records:
        row_index = sheet.max_row + 1
        sheet.cell(row=row_index, column=name_index + 1, value=name)
        phone_cell = sheet.cell(row=row_index, column=number_index + 1, value=phone)
        phone_cell.number_format = "@"
        sheet.cell(row=row_index, column=other_index + 1, value=other)

    temp_file = CUSTOMERS_FILE.with_name(CUSTOMERS_FILE.name + ".tmp")
    try:
        workbook.save(temp_file)
        workbook.close()
        temp_file.replace(CUSTOMERS_FILE)
    finally:
        if temp_file.exists():
            temp_file.unlink()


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


async def run_full_number_checks(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    queries: list[str],
) -> None:
    message = update.effective_message
    chat = update.effective_chat
    if message is None or chat is None or chat.type not in {"group", "supergroup"}:
        return
    if not ALLOWED_GROUP_ID or str(chat.id) != ALLOWED_GROUP_ID:
        return

    lines: list[str] = []
    for query in queries:
        number = re.sub(r"\D", "", query)
        if not re.fullmatch(r"\d{8,}", number):
            lines.append(f"{query} 번호 형식 확인 필요 (숫자 8자리 이상)")
            continue

        try:
            matches = find_records_by_full_number(number)
        except FileNotFoundError:
            await message.reply_text("고객 엑셀 파일을 찾지 못했습니다. 관리자에게 문의해 주세요.")
            await audit_lookup(update, context, number[-4:], "파일 없음")
            return
        except Exception:
            logger.exception("Customer workbook lookup failed")
            await message.reply_text("고객 파일을 읽지 못했습니다. 관리자에게 문의해 주세요.")
            await audit_lookup(update, context, number[-4:], "오류")
            return

        await audit_lookup(update, context, number[-4:], len(matches))
        if not matches:
            lines.append(f"{query} 검색결과없음")
            continue

        lines.append("------------------------------")
        lines.append(f"X {query} 검색결과있음 ({len(matches)}건)")
        for index, record in enumerate(matches[:MAX_RESULTS], start=1):
            name = record["name"] or "(이름 없음)"
            number = record["number"] or "(번호 없음)"
            lines.append(f"{index}. 이름: {name} ({number})")
            if record["other"]:
                other = record["other"]
                if len(other) > MAX_FIELD_LENGTH:
                    other = other[:MAX_FIELD_LENGTH] + "…"
                lines.append(f"-기타: {other}")
        if len(matches) > MAX_RESULTS:
            lines.append(f"상위 {MAX_RESULTS}건만 표시했습니다.")
        lines.append("------------------------------")

    # Split long batches into Telegram-sized messages while keeping every line intact.
    chunk = ""
    for line in lines:
        candidate = f"{chunk}\n{line}" if chunk else line
        if len(candidate) > 3500 and chunk:
            await message.reply_text(chunk)
            chunk = line
        else:
            chunk = candidate
    if chunk:
        await message.reply_text(chunk)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.effective_message.reply_text(
        "그룹방에서 * 뒤에 전화번호 끝 4자리를 입력하면 고객을 조회합니다."
    )


async def show_ids(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    user = update.effective_user
    if message is None or chat is None:
        return
    user_id = user.id if user else "확인할 수 없음"
    await message.reply_text(f"그룹 ID: {chat.id}\n직원 사용자 ID: {user_id}")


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

    lines = message.text.splitlines()
    first_line = lines[0].strip()
    if not re.match(r"^\+추가(?:\s|$)", first_line):
        return
    inline_record = first_line[len("+추가"):].strip()
    input_lines = ([inline_record] if inline_record else []) + lines[1:]
    records = []
    for line_number, line in enumerate(input_lines, start=2 if not inline_record else 1):
        line = line.strip()
        if not line:
            continue
        parts = line.split(maxsplit=2)
        if len(parts) < 2:
            await message.reply_text(
                f"{line_number}번째 줄 형식을 확인해 주세요. 이름 번호 기타 순서로 입력합니다."
            )
            return
        name, phone = parts[0], parts[1]
        other = parts[2] if len(parts) == 3 else ""
        digits = re.sub(r"\D", "", phone)
        if len(digits) < 8:
            await message.reply_text(
                f"{line_number}번째 줄 번호를 확인해 주세요. 숫자 8자리 이상이어야 합니다."
            )
            return
        records.append((name, phone, other))

    if not records:
        await message.reply_text(
            "사용법:\n+추가\n이름 번호 기타\n이름 번호 기타\n번호는 공백 없이 입력해 주세요."
        )
        return
    try:
        add_customers(records)
    except Exception:
        logger.exception("Customer insert failed")
        await message.reply_text("고객 정보를 저장하지 못했습니다. 관리자에게 문의해 주세요.")
        return

    await message.reply_text(
        f"{len(records)}건 추가 완료. 각 번호 끝 4자리로 바로 조회할 수 있습니다."
    )


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    if message is None or not message.text:
        return
    if message.text.strip().startswith("+추가"):
        await command_add(update, context)
        return
    text = message.text.strip()
    if text == "*조회" or text.startswith("*조회\n"):
        numbers = [line.strip() for line in text.splitlines()[1:] if line.strip()]
        if not numbers:
            await message.reply_text("사용법:\n*조회\n01011118888\n02-1234-5678")
            return
        await run_full_number_checks(update, context, numbers)
        return

    match = SUFFIX_PATTERN.fullmatch(text)
    if match:
        await run_lookup(update, context, match.group(1))


def main() -> None:
    if not TOKEN or TOKEN == "put-your-token-here":
        raise RuntimeError("TELEGRAM_BOT_TOKEN을 .env 파일에 설정해 주세요.")

    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("id", show_ids))
    app.add_handler(CommandHandler("lookup", command_lookup))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
    logger.info("Bot is starting")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
