#!/usr/bin/env python3
"""
Извлечение платежей ЖКХ из Gmail БЕЗ Google Cloud (через IMAP) и сохранение в Excel.

Требуется:
- Gmail-аккаунт,
- включенная 2FA,
- App Password для почтового клиента (IMAP).
"""

from __future__ import annotations

import argparse
import datetime as dt
import email
import imaplib
import json
import re
from dataclasses import dataclass
from email.header import decode_header, make_header
from email.message import Message
from email.utils import parsedate_to_datetime, parseaddr
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

SERVICE_PATTERNS = {
    "вода": r"\b(вода|водоснабжение|хвс|гвс)\b",
    "электроэнергия": r"\b(электроэнергия|электричество|свет|эл-?энергия)\b",
    "газ": r"\bгаз\b",
    "отопление": r"\b(отопление|теплоснабжение)\b",
    "вывоз мусора": r"\b(мусор|тко|вывоз отходов)\b",
    "капремонт": r"\b(капремонт|капитальный ремонт)\b",
}

AMOUNT_REGEX = re.compile(
    r"(?<!\d)(\d{1,3}(?:[\s\u00A0]\d{3})*(?:[\.,]\d{1,2})?|\d+(?:[\.,]\d{1,2})?)\s*(?:руб(?:\.|лей|ля)?|rur|₽)?",
    re.IGNORECASE,
)

DATE_REGEXES = [
    re.compile(r"\b(\d{2}\.\d{2}\.\d{4})\b"),
    re.compile(r"\b(\d{4}-\d{2}-\d{2})\b"),
]

ORIGINAL_FROM_REGEXES = [
    re.compile(r"^\s*(?:From|От)\s*:\s*(.+)$", re.IGNORECASE | re.MULTILINE),
    re.compile(r"^\s*(?:Reply-To|Ответить)\s*:\s*(.+)$", re.IGNORECASE | re.MULTILINE),
]


@dataclass
class PaymentRecord:
    month: int
    year: int
    service: str
    amount: float
    payment_date: dt.date
    bank: str = ""


def decode_mime(value: str) -> str:
    if not value:
        return ""
    return str(make_header(decode_header(value)))


def extract_email(value: str) -> str:
    return parseaddr(value)[1].strip().lower()


def message_date(msg: Message) -> dt.date:
    raw_date = msg.get("Date", "")
    try:
        return parsedate_to_datetime(raw_date).date()
    except Exception:
        return dt.datetime.utcnow().date()


def extract_plain_text(msg: Message) -> str:
    texts: List[str] = []
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            cdispo = str(part.get("Content-Disposition", ""))
            if ctype == "text/plain" and "attachment" not in cdispo.lower():
                payload = part.get_payload(decode=True)
                charset = part.get_content_charset() or "utf-8"
                if payload:
                    texts.append(payload.decode(charset, errors="ignore"))
    else:
        payload = msg.get_payload(decode=True)
        charset = msg.get_content_charset() or "utf-8"
        if payload:
            texts.append(payload.decode(charset, errors="ignore"))
    return "\n".join(texts)


def detect_original_sender(text: str) -> str:
    for rx in ORIGINAL_FROM_REGEXES:
        m = rx.search(text)
        if m:
            return extract_email(m.group(1))
    return ""


def load_service_senders(config_path: Optional[Path]) -> Dict[str, Set[str]]:
    if not config_path:
        return {}
    raw = json.loads(config_path.read_text(encoding="utf-8"))
    return {service: {s.strip().lower() for s in senders if s.strip()} for service, senders in raw.items()}


def detect_service(text: str, original_sender: str, service_senders: Dict[str, Set[str]]) -> Optional[str]:
    if original_sender and service_senders:
        for service, senders in service_senders.items():
            if original_sender in senders:
                return service
    lowered = text.lower()
    for service, pattern in SERVICE_PATTERNS.items():
        if re.search(pattern, lowered, flags=re.IGNORECASE):
            return service
    return None


def parse_amount(text: str) -> Optional[float]:
    vals = []
    for c in AMOUNT_REGEX.findall(text):
        try:
            vals.append(float(c.replace(" ", "").replace("\u00A0", "").replace(",", ".")))
        except ValueError:
            pass
    return max(vals) if vals else None


def parse_date(text: str, fallback: dt.date) -> dt.date:
    for rx in DATE_REGEXES:
        m = rx.search(text)
        if not m:
            continue
        v = m.group(1)
        try:
            if "." in v:
                return dt.datetime.strptime(v, "%d.%m.%Y").date()
            return dt.datetime.strptime(v, "%Y-%m-%d").date()
        except ValueError:
            continue
    return fallback


def imap_messages(username: str, app_password: str, mailbox: str, imap_query: str) -> Iterable[Message]:
    client = imaplib.IMAP4_SSL("imap.gmail.com")
    client.login(username, app_password)
    client.select(mailbox)
    _, data = client.search(None, imap_query)

    ids = data[0].split() if data and data[0] else []
    for mid in ids:
        _, raw = client.fetch(mid, "(RFC822)")
        if not raw or not raw[0]:
            continue
        yield email.message_from_bytes(raw[0][1])

    client.logout()


def extract_records(
    messages: Iterable[Message],
    service_senders: Dict[str, Set[str]],
    forwarded_from: str,
) -> List[PaymentRecord]:
    records: List[PaymentRecord] = []
    for msg in messages:
        from_email = extract_email(decode_mime(msg.get("From", "")))
        if forwarded_from and from_email != forwarded_from:
            continue

        text = extract_plain_text(msg)
        if not text.strip():
            continue

        orig_sender = detect_original_sender(text)
        service = detect_service(text, orig_sender, service_senders)
        amount = parse_amount(text)
        pdate = parse_date(text, message_date(msg))

        if service and amount is not None:
            records.append(PaymentRecord(pdate.month, pdate.year, service, amount, pdate))

    return records


def prepare_sheet(path: Path) -> Worksheet:
    headers = ["месяц", "год", "услуга", "сумма оплаты за услугу", "дата проведения платежа", "банк"]
    if path.exists():
        wb = load_workbook(path)
        ws = wb.active
        if ws.max_row == 1 and not ws.cell(row=1, column=1).value:
            ws.append(headers)
        return ws
    wb = Workbook()
    ws = wb.active
    ws.title = "ЖКХ платежи"
    ws.append(headers)
    wb.save(path)
    return ws


def append_records_to_excel(records: List[PaymentRecord], excel_path: Path) -> None:
    ws = prepare_sheet(excel_path)
    wb = ws.parent
    for r in records:
        ws.append([r.month, r.year, r.service, r.amount, r.payment_date.strftime("%Y-%m-%d"), r.bank])
    wb.save(excel_path)


def main():
    parser = argparse.ArgumentParser(description="Извлекает платежи ЖКХ из Gmail через IMAP и сохраняет в Excel")
    parser.add_argument("--gmail", required=True, help="Gmail адрес (например, mymail@gmail.com)")
    parser.add_argument("--app-password", required=True, help="App Password Gmail (16 символов)")
    parser.add_argument("--mailbox", default="INBOX", help="Папка IMAP (по умолчанию INBOX)")
    parser.add_argument("--imap-query", default='ALL', help='IMAP query, например: FROM "yourname@yandex.ru"')
    parser.add_argument("--forwarded-from", default="", help="Фильтр по адресу пересылки (обычно yourname@yandex.ru)")
    parser.add_argument("--service-senders", type=Path, default=None)
    parser.add_argument("--output", type=Path, default=Path("housing_payments.xlsx"))

    args = parser.parse_args()
    service_senders = load_service_senders(args.service_senders)

    messages = imap_messages(args.gmail, args.app_password, args.mailbox, args.imap_query)
    records = extract_records(messages, service_senders, args.forwarded_from.strip().lower())
    append_records_to_excel(records, args.output)
    print(f"Готово. Добавлено записей: {len(records)}. Файл: {args.output}")


if __name__ == "__main__":
    main()
