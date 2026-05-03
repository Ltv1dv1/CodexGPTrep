#!/usr/bin/env python3
"""
Извлечение платежей ЖКХ из пересланных писем Gmail и сохранение в Excel.
"""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import json
import re
from dataclasses import dataclass
from email.utils import parseaddr
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]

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


def gmail_service(credentials_file: Path, token_file: Path):
    creds = None
    if token_file.exists():
        creds = Credentials.from_authorized_user_file(str(token_file), SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(str(credentials_file), SCOPES)
            creds = flow.run_local_server(port=0)
        token_file.write_text(creds.to_json(), encoding="utf-8")

    return build("gmail", "v1", credentials=creds)


def decode_message_part(data: str) -> str:
    decoded = base64.urlsafe_b64decode(data.encode("utf-8"))
    return decoded.decode("utf-8", errors="ignore")


def extract_plain_text(payload: dict) -> str:
    if "parts" in payload:
        texts = []
        for part in payload["parts"]:
            mime_type = part.get("mimeType", "")
            body_data = part.get("body", {}).get("data")
            if mime_type == "text/plain" and body_data:
                texts.append(decode_message_part(body_data))
            elif part.get("parts"):
                texts.append(extract_plain_text(part))
        return "\n".join(t for t in texts if t)

    body_data = payload.get("body", {}).get("data")
    if body_data:
        return decode_message_part(body_data)
    return ""


def get_header(headers: List[dict], name: str) -> str:
    for h in headers:
        if h.get("name", "").lower() == name.lower():
            return h.get("value", "")
    return ""


def extract_email(value: str) -> str:
    return parseaddr(value)[1].strip().lower()


def detect_original_sender(text: str) -> str:
    for rx in ORIGINAL_FROM_REGEXES:
        match = rx.search(text)
        if match:
            return extract_email(match.group(1))
    return ""


def load_service_senders(config_path: Optional[Path]) -> Dict[str, Set[str]]:
    if not config_path:
        return {}
    raw = json.loads(config_path.read_text(encoding="utf-8"))
    config: Dict[str, Set[str]] = {}
    for service, senders in raw.items():
        config[service] = {s.strip().lower() for s in senders if s.strip()}
    return config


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
    candidates = AMOUNT_REGEX.findall(text)
    if not candidates:
        return None
    values = []
    for c in candidates:
        normalized = c.replace(" ", "").replace("\u00A0", "").replace(",", ".")
        try:
            values.append(float(normalized))
        except ValueError:
            continue
    return max(values) if values else None


def parse_date(text: str, fallback_ts_ms: int) -> dt.date:
    for rx in DATE_REGEXES:
        m = rx.search(text)
        if not m:
            continue
        value = m.group(1)
        try:
            if "." in value:
                return dt.datetime.strptime(value, "%d.%m.%Y").date()
            return dt.datetime.strptime(value, "%Y-%m-%d").date()
        except ValueError:
            continue
    return dt.datetime.utcfromtimestamp(fallback_ts_ms / 1000).date()


def iter_messages(service, query: str, max_results: int) -> Iterable[dict]:
    response = service.users().messages().list(userId="me", q=query, maxResults=max_results).execute()
    for m in response.get("messages", []):
        yield service.users().messages().get(userId="me", id=m["id"], format="full").execute()


def extract_records(
    messages: Iterable[dict],
    service_senders: Dict[str, Set[str]],
    forwarded_to_gmail_from: str,
) -> List[PaymentRecord]:
    records: List[PaymentRecord] = []
    for msg in messages:
        payload = msg.get("payload", {})
        headers = payload.get("headers", [])
        from_header = extract_email(get_header(headers, "From"))

        if forwarded_to_gmail_from and from_header != forwarded_to_gmail_from:
            continue

        text = extract_plain_text(payload)
        if not text.strip():
            continue

        original_sender = detect_original_sender(text)
        service_name = detect_service(text, original_sender, service_senders)
        amount = parse_amount(text)
        payment_date = parse_date(text, int(msg.get("internalDate", "0") or "0"))

        if service_name and amount is not None:
            records.append(PaymentRecord(payment_date.month, payment_date.year, service_name, amount, payment_date))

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
    parser = argparse.ArgumentParser(description="Извлекает платежи ЖКХ из Gmail и сохраняет в Excel")
    parser.add_argument("--credentials", type=Path, default=Path("credentials.json"))
    parser.add_argument("--token", type=Path, default=Path("token.json"))
    parser.add_argument("--query", type=str, default='(квитанция OR ЖКХ OR коммунальные OR оплата) newer_than:365d')
    parser.add_argument("--max-results", type=int, default=200)
    parser.add_argument("--output", type=Path, default=Path("housing_payments.xlsx"))
    parser.add_argument(
        "--forwarded-from",
        type=str,
        default="",
        help="Email отправителя, от которого приходят пересланные письма в Gmail (например, yourname@yandex.ru)",
    )
    parser.add_argument(
        "--service-senders",
        type=Path,
        default=None,
        help="JSON: {\"вода\": [\"sender@domain\"], \"электроэнергия\": [\"another@domain\"]}",
    )

    args = parser.parse_args()
    service_senders = load_service_senders(args.service_senders)

    g_service = gmail_service(args.credentials, args.token)
    messages = iter_messages(g_service, args.query, args.max_results)
    records = extract_records(messages, service_senders, args.forwarded_from.strip().lower())

    append_records_to_excel(records, args.output)
    print(f"Готово. Добавлено записей: {len(records)}. Файл: {args.output}")


if __name__ == "__main__":
    main()
