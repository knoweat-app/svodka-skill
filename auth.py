#!/usr/bin/env python3
"""
Одноразовая авторизация Telethon через QR-код.
Запускать интерактивно через SSH: python auth.py

Результат: файл tg_session.session рядом со скриптом.
После успешной авторизации этот файл больше не нужен — сессия сохранена.
"""
import asyncio, io, json
from pathlib import Path

import qrcode
from telethon import TelegramClient
from telethon.errors import SessionPasswordNeededError

BASE_DIR = Path(__file__).parent
CONFIG   = BASE_DIR / "config.json"


def load_config():
    if not CONFIG.exists():
        print(f"Ошибка: файл {CONFIG} не найден.")
        print("Сначала создай config.json из config.example.json и заполни tg_api_id, tg_api_hash.")
        raise SystemExit(1)
    cfg = json.loads(CONFIG.read_text(encoding="utf-8"))
    return cfg["tg_api_id"], cfg["tg_api_hash"], cfg.get("tg_session", str(BASE_DIR / "tg_session"))


def print_qr(url):
    qr = qrcode.QRCode(border=1)
    qr.add_data(url)
    f = io.StringIO()
    qr.print_ascii(out=f, invert=True)
    print(f.getvalue())


async def main():
    api_id, api_hash, session = load_config()
    client = TelegramClient(session, api_id, api_hash)
    await client.connect()

    print("Запускаем QR-логин...")
    qr_login = await client.qr_login()

    print_qr(qr_login.url)
    print("Открой Telegram на телефоне:")
    print("  Настройки → Устройства → Привязать устройство → сканируй QR\n")
    print("Жди 30–60 секунд после сканирования...\n")

    try:
        await qr_login.wait(timeout=120)
    except SessionPasswordNeededError:
        pwd = input("Включён 2FA. Введи пароль Telegram: ").strip()
        await client.sign_in(password=pwd)

    me = await client.get_me()
    print(f"\n✅ Авторизация успешна: @{me.username} (id={me.id})")
    print(f"Сессия сохранена: {session}.session")
    print("\nТеперь можно запускать скрипты — они будут читать каналы от твоего имени.")
    await client.disconnect()


asyncio.run(main())
