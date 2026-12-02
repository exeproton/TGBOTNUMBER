"""Starter for the Gongdata customer lookup bot."""

import logging
import os

from dotenv import load_dotenv
from telegram import Update
from telegram.ext import Application, CommandHandler, ContextTypes

load_dotenv()

logging.basicConfig(
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
ALLOWED_GROUP_ID = os.getenv("ALLOWED_GROUP_ID", "").strip()
ADMIN_USER_IDS = {
    int(value.strip())
    for value in os.getenv("ADMIN_USER_IDS", "").split(",")
    if value.strip().isdigit()
}


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.effective_message.reply_text(
        "고객 조회 봇 준비 중입니다. 데이터 파일과 그룹 설정을 연결한 뒤 사용할 수 있습니다."
    )


async def lookup(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Placeholder until the customer workbook/schema is connected."""
    if ALLOWED_GROUP_ID and str(update.effective_chat.id) != ALLOWED_GROUP_ID:
        return
    if not context.args:
        await update.effective_message.reply_text("사용법: /lookup 끝번호")
        return
    await update.effective_message.reply_text(
        "조회 기능은 아직 데이터 파일 연결 전입니다."
    )


def main() -> None:
    if not TOKEN or TOKEN == "put-your-token-here":
        raise RuntimeError("TELEGRAM_BOT_TOKEN을 .env 파일에 설정해 주세요.")

    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("lookup", lookup))
    logger.info("Bot is starting")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
