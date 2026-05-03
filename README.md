# Gmail → Excel: извлечение платежей ЖКХ **без Google Cloud**

Да, **можно обойтись без Google Cloud**.
Этот вариант работает через **IMAP + App Password Gmail**, поэтому не требует OAuth-клиента Google Cloud, банковской карты или платной подписки.

## Что нужно
1. Gmail-аккаунт.
2. Включенная двухэтапная аутентификация (2FA) в Google-аккаунте.
3. Сгенерированный **App Password** для почты.

## Установка
```bash
pip install -r requirements.txt
```

## Пример запуска
```bash
python gmail_housing_payments_to_excel.py \
  --gmail "yourgmail@gmail.com" \
  --app-password "xxxxxxxxxxxxxxxx" \
  --imap-query 'FROM "yourname@yandex.ru"' \
  --forwarded-from "yourname@yandex.ru" \
  --service-senders supplier_senders.example.json \
  --output housing_payments.xlsx
```

## Пояснения
- `--imap-query` — фильтр на стороне Gmail IMAP (например, только письма от вашего yandex-адреса).
- `--forwarded-from` — дополнительный фильтр внутри скрипта по `From:` заголовку.
- `--service-senders` — JSON-сопоставление услуг и email поставщиков (опционально).
- Столбец `банк` в Excel оставляется пустым для ручного заполнения.

## Формат Excel
1. месяц
2. год
3. услуга
4. сумма оплаты за услугу
5. дата проведения платежа
6. банк
