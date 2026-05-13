#!/usr/bin/env python3
"""
monitor_tg.py — ежедневный дайджест публичных Telegram-каналов.

Как это работает:
  1. Telethon (библиотека) заходит в Telegram от имени ТВОЕГО аккаунта
     и читает публичные каналы — как если бы ты открыл их руками.
  2. Groq (LLM API) получает список постов и пишет заголовок + краткое саммари
     для каждого — быстро и бесплатно.
  3. python-docx собирает итоговый .docx-файл.
  4. Telegram-бот (@BotFather) отправляет файл нужным людям.

Флаги:
  --no-send   сформировать docx, но не отправлять
  --weekend   период с пятницы 17:00 до воскресенья 18:00 (вместо «вчера 17:00»)
"""

import asyncio, json, os, re, sys, time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import urlparse

import requests
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import docx.opc.constants
from groq import Groq
from telethon import TelegramClient

BASE_DIR = Path(__file__).parent.parent


# ── Загрузка конфига ─────────────────────────────────────────────────────────
def load_config():
    path = BASE_DIR / "config.json"
    if not path.exists():
        print("Ошибка: config.json не найден. Создай его из config.example.json.")
        raise SystemExit(1)
    return json.loads(path.read_text(encoding="utf-8"))


CFG = load_config()

TG_API_ID   = CFG["tg_api_id"]
TG_API_HASH = CFG["tg_api_hash"]
TG_SESSION  = str(BASE_DIR / CFG.get("tg_session", "./tg_session").lstrip("./"))
GROQ_KEY    = CFG["groq_api_key"]
BOT_TOKEN   = CFG["bot_token"]
ADMIN_ID    = CFG.get("admin_chat_id")
RECIPIENTS  = CFG["recipients"]
REPORT_TITLE = CFG.get("report_title", "Анализ публикаций")
REPORT_PREFIX = CFG.get("report_prefix", "Дайджест")
MAX_POSTS   = CFG.get("max_posts_weekday", 25)
MAX_WEEKEND = CFG.get("max_posts_weekend", 60)
MIN_LEN     = CFG.get("min_post_length", 30)
TZ_OFFSET   = CFG.get("timezone_offset_hours", 3)

CHANNELS_FILE = BASE_DIR / "channels.txt"

_groq = Groq(api_key=GROQ_KEY)


# ── Прокси ────────────────────────────────────────────────────────────────────
def _setup_proxy():
    """Настраивает прокси из конфига или env vars. Возвращает tuple для Telethon."""
    proxy_url = CFG.get("proxy", {}).get("url", "")
    env_proxy  = os.environ.get("HTTPS_PROXY") or os.environ.get("ALL_PROXY") or ""
    active_url = env_proxy or proxy_url
    if not active_url:
        return None
    if proxy_url and not env_proxy:
        os.environ["HTTPS_PROXY"] = proxy_url
        os.environ["HTTP_PROXY"]  = proxy_url
    try:
        import socks
        p = urlparse(active_url)
        if "socks5" in p.scheme:
            ptype = socks.SOCKS5
        elif "socks4" in p.scheme:
            ptype = socks.SOCKS4
        else:
            ptype = socks.HTTP
        port = p.port or (1080 if ptype != socks.HTTP else 8080)
        if p.username:
            return (ptype, p.hostname, port, True, p.username, p.password or "")
        return (ptype, p.hostname, port)
    except ImportError:
        print("Предупреждение: PySocks не установлен — прокси для Telethon не работает.")
        return None

TG_PROXY = _setup_proxy()


# ── Список каналов ────────────────────────────────────────────────────────────
def load_channels():
    if not CHANNELS_FILE.exists():
        print(f"Ошибка: файл {CHANNELS_FILE} не найден.")
        raise SystemExit(1)
    handles = []
    for line in CHANNELS_FILE.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        m = re.match(r'https?://t\.me/(\w+)', line)
        if m:
            handles.append(m.group(1))
        elif line.startswith("@"):
            handles.append(line[1:])
        else:
            handles.append(line)
    return handles


# ── Telegram: сбор постов ─────────────────────────────────────────────────────
async def fetch_channel_posts(client, handle, since_ts, until_ts=None, max_posts=25):
    """Возвращает (название_канала, список_постов). Посты — от старых к новым."""
    try:
        entity = await client.get_entity(handle)
        title = getattr(entity, "title", handle)
    except Exception as e:
        print(f"  TG error {handle}: {e}")
        return handle, []

    posts = []
    try:
        async for msg in client.iter_messages(entity, limit=200):
            if msg.date.timestamp() < since_ts:
                break
            if until_ts and msg.date.timestamp() > until_ts:
                continue
            text = (msg.text or "").strip()
            if not text or len(text) < MIN_LEN:
                continue
            posts.append({
                "text":     text,
                "url":      f"https://t.me/{handle}/{msg.id}",
                "ts":       int(msg.date.timestamp()),
                "views":    msg.views or 0,
                "headline": "",
                "summary":  "",
            })
            if len(posts) >= max_posts:
                break
    except Exception as e:
        print(f"  TG iter error {handle}: {e}")

    posts.sort(key=lambda p: p["ts"])
    return title, posts


# ── Очистка текста ────────────────────────────────────────────────────────────
def _clean_text(text):
    """Убирает markdown, эмодзи, хэштеги, ссылки — для чистого docx."""
    text = re.sub(r'\*+|__?|~~|#{1,6}\s*', '', text)
    text = re.sub(r'https?://\S+', '', text)
    text = re.sub(r'#\w+', '', text)
    text = re.sub(r'[→•▪►▸◾✅❌⚡️⚠️‼️❗️☎️🧐©]', '', text)
    text = re.sub(
        r'[\U0001F600-\U0001F64F\U0001F300-\U0001F5FF'
        r'\U0001F680-\U0001F6FF\U0001F1E0-\U0001F1FF'
        r'\U00002702-\U000027B0\U0000FE00-\U0000FE0F'
        r'\U0001F900-\U0001F9FF\U0001FA00-\U0001FA6F'
        r'\U0001FA70-\U0001FAFF\U00002600-\U000026FF'
        r'\U0000200D\U00002B50\U00002B55\U000023F0-\U000023FA]+', '', text)
    return re.sub(r'\s+', ' ', text).strip()


def _fallback(text, max_words=60):
    words = _clean_text(text).split()
    return " ".join(words[:max_words]) + ("..." if len(words) > max_words else "")


# ── Groq: саммаризация ────────────────────────────────────────────────────────
def batch_summarize(posts, model):
    """Один Groq-запрос на чанк постов: заголовок + саммари 60–80 слов."""
    if not posts:
        return []

    blocks = [f"[{i+1}] {_clean_text(p['text'])[:2500]}" for i, p in enumerate(posts)]
    prompt = (
        f"Проанализируй {len(posts)} постов из Telegram-каналов.\n"
        "Для каждого поста:\n"
        "1. ЗАГОЛОВОК — до 12 слов, точно отражает суть, сохраняй тональность оригинала.\n"
        "2. САММАРИ — строго 60–80 слов. Перескажи суть своими словами, включай факты, "
        "цифры, имена, географию. Начинай с глагола или существительного.\n\n"
        "ЗАПРЕЩЕНО: смайлики, хэштеги, ссылки, markdown (**, __, ##, списки).\n"
        "Формат ответа — одна строка на пост:\n"
        "[N] ЗАГОЛОВОК: <текст> | САММАРИ: <текст>\n\n"
        + "\n\n".join(blocks)
    )

    results = [{"headline": "", "summary": ""} for _ in posts]
    try:
        raw = _groq.chat.completions.create(
            model=model,
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3,
        ).choices[0].message.content.strip()

        pattern = re.compile(
            r'^\[?(\d+)\]?\.?\s*ЗАГОЛОВОК:\s*(.+?)\s*\|\s*САММАРИ:\s*(.+?)$', re.M)
        for m in pattern.finditer(raw):
            idx = int(m.group(1)) - 1
            if 0 <= idx < len(posts):
                results[idx]["headline"] = _clean_text(m.group(2)).strip('"\'«»')
                results[idx]["summary"]  = _clean_text(m.group(3))
    except Exception as e:
        print(f"  Groq error: {e}")

    for i, r in enumerate(results):
        if not r["headline"]:
            first = _clean_text(posts[i]["text"].split("\n")[0])
            r["headline"] = first[:120] if len(first) <= 120 else first[:117] + "..."
        if not r["summary"]:
            r["summary"] = _fallback(posts[i]["text"])

    return results


# ── DOCX: утилиты ─────────────────────────────────────────────────────────────
def add_hyperlink(para, url, text, size_pt=14):
    part = para.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl   = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    run  = OxmlElement("w:r")
    rPr  = OxmlElement("w:rPr")
    for tag, attr, val in [("w:color", "w:val", "0563C1"), ("w:u", "w:val", "single"),
                            ("w:sz", "w:val", str(size_pt * 2))]:
        el = OxmlElement(tag)
        el.set(qn(attr), val)
        rPr.append(el)
    run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    run.append(t)
    hl.append(run)
    para._p.append(hl)


def add_run(para, text, size_pt=14, grey=False, bold=False):
    run = para.add_run(text)
    run.font.size = Pt(size_pt)
    if grey:
        run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)
    if bold:
        run.bold = True
    return run


def write_post_para(doc, post):
    """Абзац: [саммари]  [URL-гиперссылка]  [дата серым]"""
    local_tz = timezone(timedelta(hours=TZ_OFFSET))
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if post.get("summary"):
        add_run(para, post["summary"])
    if post.get("url"):
        add_run(para, "  ")
        add_hyperlink(para, post["url"], post["url"], size_pt=12)
    if post.get("ts"):
        dt = datetime.fromtimestamp(post["ts"], tz=local_tz)
        add_run(para, "  " + dt.strftime("%d.%m %H:%M"), size_pt=12, grey=True)


# ── Генерация DOCX ────────────────────────────────────────────────────────────
def generate_docx(channel_data, date_str, period_label=""):
    doc = Document()
    section = doc.sections[0]
    section.page_width    = Mm(210)
    section.page_height   = Mm(297)
    section.left_margin   = Mm(30)
    section.right_margin  = Mm(15)
    section.top_margin    = Mm(13)
    section.bottom_margin = Mm(10)

    title_text = f"{REPORT_TITLE}{' ' + period_label if period_label else ''} от {date_str}"
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    add_run(p, title_text, size_pt=14)
    doc.add_paragraph()

    for channel_title, posts in channel_data:
        p_ch = doc.add_paragraph()
        p_ch.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_run(p_ch, f"«{channel_title}»", bold=True)

        if not posts:
            p_e = doc.add_paragraph()
            p_e.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            add_run(p_e, "Публикаций за период не найдено")
        else:
            for i, post in enumerate(posts, 1):
                p_h = doc.add_paragraph()
                p_h.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                add_run(p_h, f"{i}. {post['headline']}")
                write_post_para(doc, post)

        doc.add_paragraph()

    filename = f"{REPORT_PREFIX}{' ' + period_label if period_label else ''} {date_str}.docx"
    out = BASE_DIR / filename
    doc.save(out)
    return out


# ── Main ──────────────────────────────────────────────────────────────────────
async def main():
    no_send = "--no-send" in sys.argv
    weekend = "--weekend" in sys.argv

    local_tz  = timezone(timedelta(hours=TZ_OFFSET))
    now_local = datetime.now(local_tz)
    today     = now_local.replace(hour=0, minute=0, second=0, microsecond=0)

    if weekend:
        since_local = today - timedelta(days=3) + timedelta(hours=17)  # пт 17:00
        until_local = today - timedelta(days=1) + timedelta(hours=18)  # вс 18:00
        until_ts    = int(until_local.timestamp())
        period_label = "(выходные)"
    else:
        since_local = today - timedelta(days=1) + timedelta(hours=17)  # вчера 17:00
        until_ts    = None
        period_label = ""

    since_ts = int(since_local.timestamp())
    date_str = today.strftime("%d.%m.%Y")

    print(f"Период: с {since_local.strftime('%d.%m %H:%M')} (UTC+{TZ_OFFSET})")

    handles = load_channels()
    print(f"Каналов: {len(handles)}")

    # Шаг 1: сбор постов через Telethon
    tg = TelegramClient(TG_SESSION, TG_API_ID, TG_API_HASH, proxy=TG_PROXY)
    await tg.connect()

    channel_data = []
    limit = MAX_WEEKEND if weekend else MAX_POSTS
    for handle in handles:
        print(f"\n▶ {handle}")
        title, posts = await fetch_channel_posts(tg, handle, since_ts, until_ts, limit)
        print(f"  {title!r}: {len(posts)} постов")
        channel_data.append((title, posts))
        time.sleep(0.5)

    # Отключаемся ДО Groq — долгий LLM-вызов разрывает idle-соединение
    await tg.disconnect()
    print("\nTelethon отключён.")

    # Шаг 2: саммаризация через Groq
    groq_model = CFG.get("groq_model_weekend" if weekend else "groq_model_weekday",
                          "llama-3.3-70b-versatile")
    all_posts = [p for _, posts in channel_data for p in posts]

    if all_posts:
        chunks = [all_posts[i:i+8] for i in range(0, len(all_posts), 8)]
        print(f"\nGroq ({groq_model}): {len(all_posts)} постов, {len(chunks)} чанков...")
        all_results = []
        for ci, chunk in enumerate(chunks):
            if ci > 0:
                time.sleep(3)  # пауза между чанками — не перегружаем Groq
            print(f"  чанк {ci+1}/{len(chunks)}...")
            all_results.extend(batch_summarize(chunk, groq_model))
        for post, result in zip(all_posts, all_results):
            post["headline"] = result["headline"]
            post["summary"]  = result["summary"]

    # Шаг 3: генерация docx
    out = generate_docx(channel_data, date_str, period_label)
    print(f"\n✅ Сохранено: {out}")

    # Шаг 4: рассылка через бота
    if no_send:
        print("⏭ Рассылка пропущена (--no-send)")
        return

    # Переподключаемся только для отправки файла
    tg = TelegramClient(TG_SESSION, TG_API_ID, TG_API_HASH, proxy=TG_PROXY)
    await tg.connect()

    caption = f"{REPORT_TITLE} от {date_str}"
    sent_ok, sent_fail = [], []
    for recipient in RECIPIENTS:
        try:
            await tg.send_file(recipient, str(out), caption=caption)
            print(f"  ✅ Отправлено: {recipient}")
            sent_ok.append(recipient)
        except Exception as e:
            print(f"  ❌ Ошибка {recipient}: {e}")
            sent_fail.append(f"{recipient}: {e}")

    await tg.disconnect()

    # Уведомление администратора
    if ADMIN_ID:
        lines = [f"✅ {REPORT_TITLE} {date_str} сформирован"]
        if sent_ok:
            lines.append("Отправлен: " + ", ".join(sent_ok))
        if sent_fail:
            lines.append("Ошибки: " + "; ".join(sent_fail))
        try:
            requests.post(
                f"https://api.telegram.org/bot{BOT_TOKEN}/sendMessage",
                json={"chat_id": ADMIN_ID, "text": "\n".join(lines)},
                timeout=10,
            )
        except Exception:
            pass


if __name__ == "__main__":
    asyncio.run(main())
