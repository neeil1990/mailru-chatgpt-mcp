"""Small, dependency-free IMAP/SMTP client for Mail.ru."""
from __future__ import annotations
import argparse
import getpass
import imaplib
import os
import re
import smtplib
import ssl
import sys
import time
import certifi
from email import message_from_bytes
from email.header import decode_header, make_header
from email.message import EmailMessage
from email.policy import SMTP as SMTP_POLICY
from email.utils import formatdate, make_msgid, parseaddr

IMAP_HOST, IMAP_PORT = "imap.mail.ru", 993
SMTP_HOST, SMTP_PORT = "smtp.mail.ru", 465

def load_local_env():
    """Load simple KEY=VALUE pairs from .env without an extra dependency."""
    env_path = os.environ.get("MAILRU_ENV_FILE") or os.path.join(
        os.path.dirname(os.path.abspath(__file__)), ".env"
    )
    if not os.path.exists(env_path):
        return
    with open(env_path, encoding="utf-8") as env_file:
        for line in env_file:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key, value = key.strip(), value.strip()
            if len(value) >= 2 and value[0] == value[-1] and value[0] in ("'", '"'):
                value = value[1:-1]
            if key:
                os.environ.setdefault(key, value)

def decode_mime(value):
    if not value:
        return ""
    try:
        return str(make_header(decode_header(value)))
    except (LookupError, UnicodeError, ValueError):
        return value

class MailRuClient:
    def __init__(self, address, password):
        self.address = address
        self.password = password
        self.tls = ssl.create_default_context(cafile=certifi.where())

    def _open_inbox(self):
        inbox = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, ssl_context=self.tls)
        inbox.login(self.address, self.password)
        status, _ = inbox.select("INBOX", readonly=True)
        if status != "OK":
            inbox.logout()
            raise RuntimeError("Не удалось открыть папку Входящие")
        return inbox

    @staticmethod
    def _headers(inbox, uid):
        status, parts = inbox.uid("fetch", uid, "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)])")
        if status != "OK":
            return None
        raw = next((p[1] for p in parts if isinstance(p, tuple)), None)
        if not raw:
            return None
        msg = message_from_bytes(raw)
        return {"uid": uid.decode("ascii"), "from": decode_mime(msg.get("From")),
                "subject": decode_mime(msg.get("Subject")), "date": msg.get("Date", "")}

    def list_recent(self, limit=10):
        with self._open_inbox() as inbox:
            status, data = inbox.uid("search", None, "ALL")
            if status != "OK" or not data or not data[0]:
                return []
            uids = data[0].split()[-limit:][::-1]
            return [item for uid in uids if (item := self._headers(inbox, uid))]

    def search(self, query, limit=20):
        safe = '"' + query.replace("\\", "\\\\").replace('"', '\\"') + '"'
        with self._open_inbox() as inbox:
            status, data = inbox.uid("search", None, "OR", "SUBJECT", safe, "BODY", safe)
            if status != "OK" or not data or not data[0]:
                return []
            uids = data[0].split()[-limit:][::-1]
            return [item for uid in uids if (item := self._headers(inbox, uid))]

    @staticmethod
    def _mailbox_name_for_flag(inbox, flag):
        status, folders = inbox.list()
        if status != "OK" or not folders:
            return None
        flag_bytes = flag.encode("ascii")
        for folder in folders:
            if not folder or flag_bytes.lower() not in folder.lower():
                continue
            match = re.search(rb'"((?:[^"\\]|\\.)*)"\s*$', folder)
            if match:
                return (
                    match.group(1).replace(b'\\"', b'"')
                    .replace(b'\\\\', b'\\').decode("ascii")
                )
        return None

    def move_to_trash(self, uid):
        """Move an INBOX message into the server mailbox marked with \\Trash."""
        with imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, ssl_context=self.tls) as inbox:
            inbox.login(self.address, self.password)
            status, _ = inbox.select("INBOX")
            if status != "OK":
                raise RuntimeError("Не удалось открыть папку Входящие")
            status, data = inbox.uid("fetch", uid, "(UID)")
            if status != "OK" or not data or data[0] is None:
                raise ValueError(f"Письмо с UID {uid} не найдено во Входящих")
            trash_mailbox = self._mailbox_name_for_flag(inbox, r"\Trash")
            if not trash_mailbox:
                raise RuntimeError("Не удалось определить папку Корзина на сервере Mail.ru")
            if "MOVE" not in inbox.capabilities:
                raise RuntimeError("Сервер Mail.ru не объявил поддержку IMAP MOVE")
            status, _ = inbox.uid("MOVE", uid, f'"{trash_mailbox}"')
            if status != "OK":
                raise RuntimeError(f"Не удалось переместить письмо с UID {uid} в Корзину")
            return True

    def read(self, uid):
        with self._open_inbox() as inbox:
            status, parts = inbox.uid("fetch", uid, "(BODY.PEEK[])")
            if status != "OK":
                raise RuntimeError("Не удалось получить письмо с UID " + uid)
            raw = next((p[1] for p in parts if isinstance(p, tuple)), None)
        if not raw:
            raise RuntimeError("Письмо с UID " + uid + " не найдено")
        msg = message_from_bytes(raw)
        body = self._text_body(msg)
        return {"from": decode_mime(msg.get("From")), "to": decode_mime(msg.get("To")),
                "subject": decode_mime(msg.get("Subject")), "date": msg.get("Date", ""), "body": body}

    @staticmethod
    def _text_body(msg):
        if msg.is_multipart():
            for part in msg.walk():
                disposition = str(part.get("Content-Disposition", ""))
                if part.get_content_type() == "text/plain" and "attachment" not in disposition:
                    payload = part.get_payload(decode=True)
                    if payload is not None:
                        return payload.decode(part.get_content_charset() or "utf-8", errors="replace")
            return "[В письме нет текстовой версии]"
        payload = msg.get_payload(decode=True)
        if payload is None:
            return str(msg.get_payload())
        return payload.decode(msg.get_content_charset() or "utf-8", errors="replace")

    def save_sent_copy(self, msg):
        """Append an already-sent message to Mail.ru's server Sent mailbox."""
        with imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, ssl_context=self.tls) as inbox:
            inbox.login(self.address, self.password)
            status, folders = inbox.list()
            if status != "OK" or not folders:
                return False

            sent_mailbox = None
            for folder in folders:
                if not folder or not re.search(rb"\\Sent\b", folder, re.IGNORECASE):
                    continue
                match = re.search(rb'"((?:[^"\\]|\\.)*)"\s*$', folder)
                if match:
                    sent_mailbox = (
                        match.group(1).replace(b'\\"', b'"')
                        .replace(b'\\\\', b'\\').decode("ascii")
                    )
                    break

            if not sent_mailbox:
                return False
            status, _ = inbox.append(
                sent_mailbox,
                r"(\Seen)",
                imaplib.Time2Internaldate(time.time()),
                msg.as_bytes(policy=SMTP_POLICY),
            )
            return status == "OK"

    def send(self, recipient, subject, body):
        msg = EmailMessage()
        msg["From"], msg["To"], msg["Subject"] = self.address, recipient, subject
        msg["Date"] = formatdate(localtime=True)
        msg["Message-ID"] = make_msgid()
        msg.set_content(body)
        with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, context=self.tls, timeout=30) as smtp:
            smtp.login(self.address, self.password)
            smtp.send_message(msg)
        return self.save_sent_copy(msg)

def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    load_local_env()
    parser = argparse.ArgumentParser(description="Минимальный клиент Mail.ru по IMAP/SMTP")
    parser.add_argument("--email", default=os.environ.get("MAILRU_EMAIL"), help="Адрес ящика Mail.ru (или MAILRU_EMAIL в .env)")
    commands = parser.add_subparsers(dest="command", required=True)
    list_cmd = commands.add_parser("list", help="Показать последние письма")
    list_cmd.add_argument("--limit", type=int, default=10)
    search_cmd = commands.add_parser("search", help="Искать по теме и тексту писем")
    search_cmd.add_argument("query")
    search_cmd.add_argument("--limit", type=int, default=20)
    read_cmd = commands.add_parser("read", help="Прочитать письмо по IMAP UID")
    read_cmd.add_argument("uid")
    send_cmd = commands.add_parser("send", help="Отправить текстовое письмо")
    send_cmd.add_argument("--to", required=True)
    send_cmd.add_argument("--subject", required=True)
    send_cmd.add_argument("--body", required=True)
    args = parser.parse_args()
    if not args.email:
        parser.error("Укажите --email или задайте MAILRU_EMAIL в .env")
    password = os.environ.get("MAILRU_APP_PASSWORD") or getpass.getpass("Пароль приложения Mail.ru: ")
    if not password:
        parser.error("Задайте MAILRU_APP_PASSWORD в .env или введите пароль")
    client = MailRuClient(args.email, password)
    if args.command == "list":
        items = client.list_recent(max(1, args.limit))
        if not items:
            print("В папке Входящие нет писем.")
        for item in items:
            print(f"UID: {item['uid']} | {item['date']} | {item['from']} | {item['subject']}")
    elif args.command == "search":
        items = client.search(args.query, max(1, args.limit))
        if not items:
            print("Совпадений не найдено.")
        for item in items:
            print(f"UID: {item['uid']} | {item['date']} | {item['from']} | {item['subject']}")
    elif args.command == "read":
        item = client.read(args.uid)
        print(f"От: {item['from']}\nКому: {item['to']}\nДата: {item['date']}\nТема: {item['subject']}\n\n{item['body']}")
    elif args.command == "send":
        _, recipient = parseaddr(args.to)
        if not recipient:
            parser.error("Укажите корректный адрес получателя в --to")
        saved = client.send(recipient, args.subject, args.body)
        if saved:
            print("Письмо отправлено и сохранено в Отправленных.")
        else:
            print("Письмо отправлено, но копию не удалось сохранить в Отправленных.")

if __name__ == "__main__":
    main()
