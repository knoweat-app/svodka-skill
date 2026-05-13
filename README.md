# Svodka — автоматические аналитические отчёты из Telegram

Система для ежедневного мониторинга Telegram-каналов (и опционально VK) с автоматической суммаризацией через LLM и доставкой `.docx`-отчёта нужным людям.

## Как это работает

```
Telegram-каналы / VK-страницы
         │
         ▼
  Telethon — читает посты
  от имени твоего аккаунта
         │
         ▼
  Groq (Llama 3.3 70B) —
  заголовок + саммари на каждый пост
         │
         ▼
  python-docx → готовый .docx
         │
         ▼
  Telegram-бот → доставляет получателям
```

## Два варианта

| Вариант | Файл | Когда использовать |
|---|---|---|
| **TG-only** | `scripts/monitor_tg.py` | Мониторинг списка публичных Telegram-каналов |
| **Multi** | `scripts/monitor_multi.py` | Мониторинг персон/организаций с TG + VK |

## Быстрый старт

### Через Claude Code

```bash
git clone https://github.com/knoweat-app/svodka-skill
cd svodka-skill
bash install.sh
claude    # или: открыть Claude Code в этой папке
```

В Claude Code:
```
/svodka-setup
```

Skill проведёт тебя через всю настройку с объяснениями на каждом шаге.

### Через Codex CLI

```bash
git clone https://github.com/knoweat-app/svodka-skill
cd svodka-skill
codex    # или: codex "помоги настроить систему отчётов"
```

Codex читает `AGENTS.md` автоматически и проведёт через те же шаги настройки.

## Ручная установка (без AI-ассистента)

```bash
git clone https://github.com/YOUR_USERNAME/svodka-skill
cd svodka-skill

# Создать виртуальное окружение
python3 -m venv venv
venv/bin/pip install -r requirements.txt

# Настроить конфиг
cp config.example.json config.json
# Заполнить config.json (см. ниже)

# Авторизоваться в Telegram (один раз)
venv/bin/python auth.py

# Настроить каналы
cp channels.example.txt channels.txt
# Отредактировать channels.txt

# Тестовый запуск
venv/bin/python scripts/monitor_tg.py --no-send
```

## Что нужно получить перед настройкой

| Что | Где получить | Зачем |
|---|---|---|
| `tg_api_id` + `tg_api_hash` | [my.telegram.org](https://my.telegram.org) → API development tools | Читать каналы через Telethon |
| `groq_api_key` | [console.groq.com](https://console.groq.com) → API Keys | Суммаризация через LLM |
| `bot_token` | @BotFather → `/newbot` | Отправлять готовые отчёты |
| `vk_token` | vk.com → Создать приложение → Сервисный ключ | Только для monitor_multi.py |

## Структура проекта

```
svodka-skill/
├── skill.md               # Skill для Claude Code (/svodka-setup)
├── install.sh             # Установка skill
├── auth.py                # Однократная авторизация Telethon
├── requirements.txt       # Python-зависимости
├── config.example.json    # Шаблон конфига
├── channels.example.txt   # Пример списка каналов (для monitor_tg.py)
├── subjects.example.json  # Пример объектов мониторинга (для monitor_multi.py)
└── scripts/
    ├── monitor_tg.py      # TG-only мониторинг
    └── monitor_multi.py   # TG + VK мониторинг
```

## Флаги скриптов

```bash
# Сформировать отчёт, но не отправлять
venv/bin/python scripts/monitor_tg.py --no-send

# Weekend-режим: период пт 17:00 → вс 18:00
venv/bin/python scripts/monitor_tg.py --weekend

# Комбо
venv/bin/python scripts/monitor_tg.py --weekend --no-send
```

## Пример cron (Москва, UTC+3)

```cron
# Будни: отчёт в 16:00 МСК (13:00 UTC)
0 13 * * 1-5 /путь/к/venv/bin/python /путь/к/scripts/monitor_tg.py >> /var/log/svodka.log 2>&1

# Понедельник: weekend-отчёт в 11:00 МСК (08:00 UTC)
0 8 * * 1 /путь/к/venv/bin/python /путь/к/scripts/monitor_tg.py --weekend >> /var/log/svodka.log 2>&1
```

## Модели Groq

| Модель | Использование | Лимит (free tier) |
|---|---|---|
| `llama-3.3-70b-versatile` | Будни (качество) | 100k token/day |
| `llama-3.1-8b-instant` | Выходные (скорость) | 500k token/day |

## Частые проблемы

**`AuthKeyDuplicated` или `SessionRevoked`** — сессия устарела:
```bash
rm tg_session.session && venv/bin/python auth.py
```

**Groq 429 (rate limit)** — превышен лимит токенов/минуту. Подожди 1–2 мин и повтори.

**`database is locked`** — два скрипта запустились одновременно. Не запускай их параллельно.

**cron не работает** — проверь абсолютные пути. `which python3` внутри cron не работает.

## Лицензия

MIT
