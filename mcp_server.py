"""Local stdio MCP server exposing Mail.ru email tools."""

import logging
import os
import sys
from email.utils import parseaddr

from mcp.server import MCPServer

from mail_client import MailRuClient, load_local_env

logging.basicConfig(stream=sys.stderr, level=logging.INFO)
logger = logging.getLogger("mail-ru-mcp")

server = MCPServer("Mail.ru Почта")


def get_client() -> MailRuClient:
    load_local_env()
    address = os.environ.get("MAILRU_EMAIL")
    password = os.environ.get("MAILRU_APP_PASSWORD")
    if not address or not password:
        raise RuntimeError(
            "Заполните MAILRU_EMAIL и MAILRU_APP_PASSWORD в локальном .env файле проекта."
        )
    return MailRuClient(address, password)


@server.tool()
def list_emails(limit: int = 10) -> list[dict[str, str]]:
    """Показать последние письма из папки Входящие. Письма не помечаются прочитанными."""
    limit = max(1, min(limit, 50))
    return get_client().list_recent(limit)


@server.tool()
def search_emails(query: str, limit: int = 20) -> list[dict[str, str]]:
    """Искать письма в папке Входящие по теме и тексту сообщения."""
    limit = max(1, min(limit, 50))
    return get_client().search(query, limit)


@server.tool()
def read_email(uid: str) -> dict[str, str]:
    """Прочитать письмо из папки Входящие по UID из результатов поиска или списка."""
    result = get_client().read(uid)
    if len(result["body"]) > 30000:
        result["body"] = result["body"][:30000] + "\n[Текст письма сокращён]"
    return result


@server.tool()
def move_email_to_trash(uid: str, confirmed: bool = False) -> str:
    """Move one message from Inbox to Trash using its IMAP UID. Ask the user to
    confirm the specific message before calling, then set confirmed=true.
    This moves it to Trash, not permanent deletion.
    """
    if not confirmed:
        raise ValueError(
            "Письмо не перемещено. Покажите пользователю письмо и запросите подтверждение "
            "перемещения в Корзину, затем вызовите инструмент с confirmed=true."
        )
    get_client().move_to_trash(uid)
    return f"Письмо с UID {uid} перемещено в Корзину."


@server.tool()
def send_email(to: str, subject: str, body: str, confirmed: bool = False) -> str:
    """Send an email through Mail.ru. First obtain the user's explicit approval
    for this exact recipient, subject, and body. Set confirmed=true only after
    that approval. A request to compose or prepare an email is not approval.
    """
    if not confirmed:
        raise ValueError(
            "Письмо не отправлено. Покажите пользователю точные адрес, тему и текст, "
            "запросите подтверждение отправки, затем вызовите инструмент с confirmed=true."
        )
    if any(char in to for char in "\r\n"):
        raise ValueError("Укажите один корректный адрес получателя.")
    _, address = parseaddr(to)
    if not address or address != to.strip() or any(char in address for char in ",;"):
        raise ValueError("Укажите один адрес электронной почты без списка получателей.")
    if not subject.strip():
        raise ValueError("Тема письма не должна быть пустой.")
    if not body.strip():
        raise ValueError("Текст письма не должен быть пустым.")
    saved = get_client().send(address, subject, body)
    if saved:
        return f"Письмо отправлено на {address} и сохранено в папке Отправленные."
    return (
        f"Письмо отправлено на {address}, но копию не удалось сохранить "
        "в папке Отправленные. Проверьте папку Sent в настройках IMAP."
    )


if __name__ == "__main__":
    # MCP stdio transport reserves stdout for protocol messages.
    server.run(transport="stdio")
