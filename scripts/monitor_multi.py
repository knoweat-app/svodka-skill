#!/usr/bin/env python3
"""
monitor_multi.py — ежедневный дайджест по списку персон/организаций.
Источники: Telegram + VK (опционально) + MAX (опционально).

Принцип:
  Для каждого объекта мониторинга (из subjects.json) собираем посты
  из его TG-канала и VK-страницы за последние сутки, суммаризируем через
  Groq и выгружаем в единый docx — по одному разделу на объект.
  В шапке каждого раздела — число подписчиков по платформам и дельта за сутки.

Флаги:
  --no-send   сформировать docx, не отправлять
  --weekend   период пт 17:00 → вс 18:00 (вместо «вчера 17:00»)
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

BASE_DIR   = Path(__file__).parent.parent
SUBS_FILE  = BASE_DIR / "subscribers.json"
HEADERS_UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}


# ── Конфиг ───────────────────────────────────────────────────────────────────
def load_config():
    p = BASE_DIR / "config.json"
    if not p.exists():
        print("Ошибка: config.json не найден.")
        raise SystemExit(1)
    return json.loads(p.read_text(encoding="utf-8"))


def load_subjects():
    p = BASE_DIR / "subjects.json"
    if not p.exists():
        print("Ошибка: subjects.json не найден.")
        raise SystemExit(1)
    return json.loads(p.read_text(encoding="utf-8"))


CFG      = load_config()
SUBJECTS = load_subjects()

TG_API_ID   = CFG["tg_api_id"]
TG_API_HASH = CFG["tg_api_hash"]
TG_SESSION  = str(BASE_DIR / CFG.get("tg_session", "./tg_session").lstrip("./"))
GROQ_KEY    = CFG["groq_api_key"]
BOT_TOKEN   = CFG["bot_token"]
ADMIN_ID    = CFG.get("admin_chat_id")
RECIPIENTS  = CFG["recipients"]
VK_TOKEN    = CFG.get("vk_token", "")
REPORT_TITLE  = CFG.get("report_title", "Мониторинг")
REPORT_PREFIX = CFG.get("report_prefix", "Отчёт")
MAX_POSTS     = CFG.get("max_posts_weekday", 25)
MAX_WEEKEND   = CFG.get("max_posts_weekend", 60)
MIN_LEN       = CFG.get("min_post_length", 30)
TZ_OFFSET     = CFG.get("timezone_offset_hours", 3)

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


# ── Подписчики: хранение дельты ───────────────────────────────────────────────
def load_subs():
    return json.loads(SUBS_FILE.read_text(encoding="utf-8")) if SUBS_FILE.exists() else {}


def save_subs(data):
    SUBS_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def delta_str(old, new):
    if old is None or new is None or old == new:
        return "без изм."
    d = new - old
    return f"+{d:,}".replace(",", "\xa0") if d > 0 else f"{d:,}".replace(",", "\xa0")


def fmt_n(n):
    if n is None:
        return "—"
    return f"{n:,}".replace(",", "\xa0")


# ── VK API ────────────────────────────────────────────────────────────────────
def vk_call(method, **params):
    if not VK_TOKEN:
        return {}
    params.update({"access_token": VK_TOKEN, "v": "5.199"})
    for attempt in range(3):
        try:
            return requests.get(f"https://api.vk.com/method/{method}",
                                params=params, timeout=15).json()
        except Exception as e:
            if attempt < 2:
                time.sleep(2 * (attempt + 1))
            else:
                print(f"  VK error {method}: {e}")
    return {}


def vk_resolve(handle):
    """Возвращает (owner_id, subscriber_count) по VK-username."""
    if not handle or not VK_TOKEN:
        return None, None
    data = vk_call("utils.resolveScreenName", screen_name=handle).get("response")
    if not data:
        return None, None
    obj_type, obj_id = data.get("type"), data.get("object_id")
    if obj_type == "user":
        users = vk_call("users.get", user_ids=obj_id,
                        fields="followers_count").get("response", [])
        count = users[0].get("followers_count") if users else None
        return obj_id, count
    if obj_type in ("group", "page", "event"):
        groups = vk_call("groups.getById", group_id=obj_id,
                         fields="members_count").get("response", {}).get("groups", [])
        count = groups[0].get("members_count") if groups else None
        return -obj_id, count
    return None, None


def vk_fetch_posts(owner_id, since_ts, count=10):
    items = vk_call("wall.get", owner_id=owner_id, count=100, filter="owner") \
                .get("response", {}).get("items", [])
    result = []
    for p in items:
        if p.get("date", 0) < since_ts:
            continue
        text = p.get("text", "").strip()
        if not text or len(text) < MIN_LEN:
            continue
        pid = p.get("id")
        result.append({
            "text":     text,
            "url":      f"https://vk.com/wall{owner_id}_{pid}",
            "ts":       p.get("date", 0),
            "views":    p.get("views", {}).get("count", 0),
            "source":   "VK",
            "headline": "",
            "summary":  "",
        })
        if len(result) >= count:
            break
    return result


# ── TG: подписчики (через Bot API, без Telethon) ──────────────────────────────
def tg_subs(handle):
    """Число подписчиков TG-канала через Bot API getChatMemberCount."""
    if not handle:
        return None
    try:
        r = requests.get(
            f"https://api.telegram.org/bot{BOT_TOKEN}/getChatMemberCount",
            params={"chat_id": f"@{handle}"}, timeout=10,
        )
        result = r.json().get("result")
        return int(result) if result is not None else None
    except Exception as e:
        print(f"  TG subs error @{handle}: {e}")
        return None


# ── MAX: подписчики (скрапинг страницы профиля) ───────────────────────────────
def max_subs(handle):
    """Число подписчиков MAX-канала через regex в HTML страницы профиля."""
    if not handle:
        return None
    try:
        r = requests.get(f"https://max.ru/{handle}", headers=HEADERS_UA, timeout=20)
        m = re.search(r'participantsCount:(\d+)', r.text)
        return int(m.group(1)) if m else None
    except Exception as e:
        print(f"  MAX error {handle}: {e}")
        return None


# ── Telegram: сбор постов ─────────────────────────────────────────────────────
async def fetch_tg_posts(client, handle, since_ts, until_ts=None, max_posts=25):
    if not handle:
        return []
    try:
        entity = await client.get_entity(handle)
    except Exception as e:
        print(f"  TG error @{handle}: {e}")
        return []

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
                "source":   "TG",
                "headline": "",
                "summary":  "",
            })
            if len(posts) >= max_posts:
                break
    except Exception as e:
        print(f"  TG iter error @{handle}: {e}")

    posts.sort(key=lambda p: p["ts"])
    return posts


# ── Очистка текста ────────────────────────────────────────────────────────────
def _clean_text(text):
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
    if not posts:
        return []

    blocks = [f"[{i+1}] ({p.get('source','?')}) {_clean_text(p['text'])[:2500]}"
              for i, p in enumerate(posts)]
    prompt = (
        f"Проанализируй {len(posts)} публикаций.\n"
        "Для каждой:\n"
        "1. ЗАГОЛОВОК — до 12 слов, точно отражает суть.\n"
        "2. САММАРИ — 60–80 слов. Факты, цифры, имена. Начинай с глагола или существительного.\n\n"
        "ЗАПРЕЩЕНО: смайлики, хэштеги, ссылки, markdown.\n"
        "Формат — одна строка:\n"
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

        for m in re.finditer(
                r'^\[?(\d+)\]?\.?\s*ЗАГОЛОВОК:\s*(.+?)\s*\|\s*САММАРИ:\s*(.+?)$', raw, re.M):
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


def write_subs_para(doc, subject, subs):
    """Строка с числом подписчиков и дельтой: ВК: 45 230 (+247)  |  ТГ: 123 450  |  МАХ: 67 890"""
    if not subs:
        return
    platform_cfg = [
        ("vk",  "ВК",  f"https://vk.com/{subject.get('vk', '')}"),
        ("tg",  "ТГ",  f"https://t.me/{subject.get('tg', '')}"),
        ("max", "МАХ", f"https://max.ru/{subject.get('max', '')}"),
    ]
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    first = True
    for key, label, url in platform_cfg:
        count  = subs.get(key)
        handle = subject.get(key, "")
        if count is None or not handle:
            continue
        if not first:
            add_run(para, "   |   ", size_pt=11, grey=True)
        first = False
        add_run(para, f"{label}: ", size_pt=11, grey=True)
        add_hyperlink(para, url, fmt_n(count), size_pt=11)
        d = subs.get(f"{key}_d", "")
        add_run(para, f" ({d})" if d else "", size_pt=10, grey=True)


def write_post_para(doc, post):
    local_tz = timezone(timedelta(hours=TZ_OFFSET))
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    add_run(para, f"[{post.get('source','?')}] ", size_pt=11, grey=True)
    if post.get("summary"):
        add_run(para, post["summary"])
    if post.get("url"):
        add_run(para, "  ")
        add_hyperlink(para, post["url"], post["url"], size_pt=12)
    if post.get("ts"):
        dt = datetime.fromtimestamp(post["ts"], tz=local_tz)
        add_run(para, "  " + dt.strftime("%d.%m %H:%M"), size_pt=12, grey=True)


# ── Генерация DOCX ────────────────────────────────────────────────────────────
def generate_docx(subject_data, subs_data, date_str, period_label=""):
    doc = Document()
    section = doc.sections[0]
    section.page_width    = Mm(297)   # A4 ландшафт
    section.page_height   = Mm(210)
    section.left_margin   = Mm(20)
    section.right_margin  = Mm(15)
    section.top_margin    = Mm(13)
    section.bottom_margin = Mm(10)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    title_text = f"{REPORT_TITLE}{' ' + period_label if period_label else ''} от {date_str}"
    add_run(p, title_text, size_pt=14)
    doc.add_paragraph()

    for subject, posts in subject_data:
        name  = subject.get("name", "—")
        label = subject.get("label", "")

        p_h = doc.add_paragraph()
        p_h.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_run(p_h, name + (f" — {label}" if label else ""), bold=True)

        # Строка с подписчиками (если есть данные)
        write_subs_para(doc, subject, subs_data.get(name))

        if not posts:
            p_e = doc.add_paragraph()
            p_e.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            add_run(p_e, "Публикаций за период не найдено")
        else:
            for i, post in enumerate(posts, 1):
                p_i = doc.add_paragraph()
                p_i.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                add_run(p_i, f"{i}. {post['headline']}")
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
        since_local  = today - timedelta(days=3) + timedelta(hours=17)
        until_local  = today - timedelta(days=1) + timedelta(hours=18)
        until_ts     = int(until_local.timestamp())
        period_label = "(выходные)"
    else:
        since_local  = today - timedelta(days=1) + timedelta(hours=17)
        until_ts     = None
        period_label = ""

    since_ts = int(since_local.timestamp())
    date_str = today.strftime("%d.%m.%Y")

    print(f"Период: с {since_local.strftime('%d.%m %H:%M')} (UTC+{TZ_OFFSET})")
    print(f"Объектов мониторинга: {len(SUBJECTS)}")

    limit    = MAX_WEEKEND if weekend else MAX_POSTS
    old_subs = load_subs()
    new_subs = {}   # накапливаем свежие значения для сохранения

    # ── Шаг 1а: VK — посты + подписчики ─────────────────────────────────────
    vk_results = {}
    if VK_TOKEN:
        print("\nVK: сбор постов и подписчиков...")
        for s in SUBJECTS:
            handle = s.get("vk", "")
            name   = s["name"]
            if not handle:
                vk_results[name] = []
                continue
            owner_id, vk_count = vk_resolve(handle)
            if owner_id is None:
                print(f"  Не найден VK: {handle}")
                vk_results[name] = []
                continue
            posts = vk_fetch_posts(owner_id, since_ts, count=limit // 2)
            print(f"  {name}: {len(posts)} постов VK, подписчиков: {fmt_n(vk_count)}")
            vk_results[name] = posts
            new_subs.setdefault(name, {})["vk"] = vk_count
            time.sleep(0.3)
    else:
        print("\nVK: пропущен (vk_token не задан в config.json)")
        vk_results = {s["name"]: [] for s in SUBJECTS}

    # ── Шаг 1б: TG — посты (Telethon) ────────────────────────────────────────
    print("\nTelegram: сбор постов...")
    tg = TelegramClient(TG_SESSION, TG_API_ID, TG_API_HASH, proxy=TG_PROXY)
    await tg.connect()

    tg_results = {}
    for s in SUBJECTS:
        handle = s.get("tg", "")
        name   = s["name"]
        if not handle:
            tg_results[name] = []
            continue
        posts = await fetch_tg_posts(tg, handle, since_ts, until_ts, limit)
        print(f"  {name}: {len(posts)} постов TG")
        tg_results[name] = posts
        time.sleep(0.5)

    await tg.disconnect()
    print("Telethon отключён.")

    # ── Шаг 1в: TG + MAX подписчики (Bot API + HTTP, без Telethon) ───────────
    print("\nПодписчики TG и MAX...")
    for s in SUBJECTS:
        name = s["name"]
        new_subs.setdefault(name, {})

        tg_handle  = s.get("tg", "")
        max_handle = s.get("max", "")

        tg_count  = tg_subs(tg_handle)
        max_count = max_subs(max_handle)

        if tg_count is not None:
            print(f"  {name} TG: {fmt_n(tg_count)}")
        if max_count is not None:
            print(f"  {name} MAX: {fmt_n(max_count)}")

        new_subs[name]["tg"]  = tg_count
        new_subs[name]["max"] = max_count
        time.sleep(0.3)

    # ── Шаг 2: собираем subs_data с дельтами ─────────────────────────────────
    subs_data = {}
    for s in SUBJECTS:
        name    = s["name"]
        fresh   = new_subs.get(name, {})
        old     = old_subs.get(name, {})
        entry   = {}
        for key in ("vk", "tg", "max"):
            curr = fresh.get(key)
            prev = old.get(key)
            # Кешируем если свежее значение недоступно
            if curr is None and prev is not None:
                curr = prev
            entry[key]         = curr
            entry[f"{key}_d"]  = delta_str(prev, curr) if curr is not None else ""
        subs_data[name] = entry

    # ── Шаг 3: объединяем TG + VK посты ──────────────────────────────────────
    subject_data   = []
    all_posts_flat = []
    for s in SUBJECTS:
        merged = sorted(
            tg_results.get(s["name"], []) + vk_results.get(s["name"], []),
            key=lambda p: p["ts"],
        )
        subject_data.append((s, merged))
        all_posts_flat.extend(merged)

    # ── Шаг 4: саммаризация через Groq ───────────────────────────────────────
    groq_model = CFG.get("groq_model_weekend" if weekend else "groq_model_weekday",
                          "llama-3.3-70b-versatile")

    if all_posts_flat:
        chunks = [all_posts_flat[i:i+8] for i in range(0, len(all_posts_flat), 8)]
        print(f"\nGroq ({groq_model}): {len(all_posts_flat)} постов, {len(chunks)} чанков...")
        all_results = []
        for ci, chunk in enumerate(chunks):
            if ci > 0:
                time.sleep(3)
            print(f"  чанк {ci+1}/{len(chunks)}...")
            all_results.extend(batch_summarize(chunk, groq_model))
        for post, result in zip(all_posts_flat, all_results):
            post["headline"] = result["headline"]
            post["summary"]  = result["summary"]

    # ── Шаг 5: docx ──────────────────────────────────────────────────────────
    out = generate_docx(subject_data, subs_data, date_str, period_label)
    print(f"\n✅ Сохранено: {out}")

    # Сохраняем свежие значения подписчиков для следующего запуска
    save_subs({name: {k: v for k, v in entry.items() if not k.endswith("_d")}
               for name, entry in subs_data.items()})

    if no_send:
        print("⏭ Рассылка пропущена (--no-send)")
        return

    # ── Шаг 6: рассылка ──────────────────────────────────────────────────────
    tg = TelegramClient(TG_SESSION, TG_API_ID, TG_API_HASH, proxy=TG_PROXY)
    await tg.connect()

    caption = f"{REPORT_TITLE} от {date_str}"
    sent_ok, sent_fail = [], []
    for recipient in RECIPIENTS:
        try:
            await tg.send_file(recipient, str(out), caption=caption)
            print(f"  ✅ {recipient}")
            sent_ok.append(recipient)
        except Exception as e:
            print(f"  ❌ {recipient}: {e}")
            sent_fail.append(f"{recipient}: {e}")

    await tg.disconnect()

    if ADMIN_ID:
        lines = [f"✅ {REPORT_TITLE} {date_str} готов"]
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
