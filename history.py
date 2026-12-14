"""
История прайсов apicore: SQLite-база + обнаружение изменений (этап 1).

База хранится как файл-вложение релиза "db" в ПРИВАТНОМ репозитории
(секреты HISTORY_GH_TOKEN и HISTORY_REPO). В публичный репозиторий и в лог
никакие цены не попадают -- в лог идут только счётчики.

Что хранится:
  products -- текущее состояние каждой позиции (цена, остаток, ключи, даты, активна ли)
  events   -- журнал событий: new (новая позиция), price (изменение цены),
              gone (пропала), back (вернулась). История остатков НЕ хранится --
              остаток только текущий.
  runs     -- журнал загрузок по дистрибьюторам

Правила:
  * Первая загрузка дистрибьютора "тихая": позиции записываются, событий new нет
    (иначе первый запуск породил бы ~20 тысяч "новинок").
  * Позиция считается пропавшей (gone) только после MISSING_LIMIT подряд
    успешных загрузок без неё.
  * Если в загрузке позиций резко меньше обычного (падение больше DROP_ALARM),
    загрузка считается подозрительной: новые позиции и цены обновляются,
    но счётчики "пропала" не трогаются.
  * Цена None/0 не считается ценой: старая цена сохраняется, событий нет.
  * Порог значимости изменения цены здесь НЕ применяется -- в журнал пишутся все
    изменения, порог (по умолчанию 10%) применяется на этапе уведомлений.
"""

import os
import re
import sqlite3
import time
from datetime import datetime, timedelta

import requests

RELEASE_TAG = "db"
DB_ASSET = "history.sqlite"
TMP_ASSET = "history_new.sqlite"
MISSING_LIMIT = 3
DROP_ALARM = 0.30

SCHEMA = """
CREATE TABLE IF NOT EXISTS products (
    dist_id TEXT NOT NULL,
    pid INTEGER NOT NULL,
    name TEXT, vendor TEXT, vendor_norm TEXT,
    part TEXT, part_norm TEXT,
    barcode TEXT, barcode_norm TEXT,
    ntin TEXT, ntin_norm TEXT,
    price REAL, qty INTEGER,
    first_seen TEXT, last_seen TEXT,
    missing_runs INTEGER NOT NULL DEFAULT 0,
    active INTEGER NOT NULL DEFAULT 1,
    PRIMARY KEY (dist_id, pid)
);
CREATE INDEX IF NOT EXISTS ix_products_part ON products(part_norm);
CREATE INDEX IF NOT EXISTS ix_products_barcode ON products(barcode_norm);
CREATE TABLE IF NOT EXISTS events (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    ts TEXT NOT NULL,
    dist_id TEXT NOT NULL,
    pid INTEGER NOT NULL,
    kind TEXT NOT NULL,            -- new / price / gone / back
    old_price REAL, new_price REAL,
    sent INTEGER NOT NULL DEFAULT 0  -- для этапа 2 (уведомления)
);
CREATE INDEX IF NOT EXISTS ix_events_sent ON events(sent);
CREATE TABLE IF NOT EXISTS runs (
    ts TEXT NOT NULL,
    dist_id TEXT NOT NULL,
    status TEXT NOT NULL,          -- ok / first_load / suspicious
    n_items INTEGER, n_new INTEGER, n_price INTEGER, n_gone INTEGER, n_back INTEGER
);
"""


# ---------- нормализация ключей (те же правила, что в stage0_coverage.py) ----------
def norm_part(value):
    s = re.sub(r"[^0-9A-ZА-Я]", "", str(value or "").upper())
    if len(s) < 4 or s in {"NONE", "NULL", "NA", "NOCODE", "БЕЗКОДА"} or set(s) == {"0"}:
        return None
    return s


def norm_digits(value, min_len=8, max_len=14):
    s = re.sub(r"\D", "", str(value or ""))
    if not (min_len <= len(s) <= max_len) or set(s) == {"0"}:
        return None
    return s


def norm_vendor(value):
    v = str(value or "").strip().lower()
    if v in ("", "-"):
        return None
    return re.sub(r"[^0-9a-zа-я]", "", v) or None


# ---------- обмен базой с приватным репозиторием ----------
def _gh_headers(token, accept="application/vnd.github+json"):
    return {
        "Authorization": f"Bearer {token}",
        "Accept": accept,
        "X-GitHub-Api-Version": "2022-11-28",
    }


def _get_release(repo, token):
    r = requests.get(f"https://api.github.com/repos/{repo}/releases/tags/{RELEASE_TAG}",
                     headers=_gh_headers(token), timeout=60)
    if r.status_code == 404:
        raise RuntimeError(f"В репозитории {repo} нет релиза с тегом '{RELEASE_TAG}' "
                           f"(или у токена нет доступа к репозиторию).")
    r.raise_for_status()
    return r.json()


def download_db(path, repo, token):
    """Скачивает базу в path. Возвращает False, если базы ещё нет (первый запуск)."""
    rel = _get_release(repo, token)
    assets = {a["name"]: a for a in rel.get("assets", [])}
    # history_new.sqlite бывает, только если прошлая выгрузка оборвалась между шагами
    asset = assets.get(DB_ASSET) or assets.get(TMP_ASSET)
    if not asset:
        return False
    r = requests.get(f"https://api.github.com/repos/{repo}/releases/assets/{asset['id']}",
                     headers=_gh_headers(token, "application/octet-stream"), timeout=300, stream=True)
    r.raise_for_status()
    with open(path, "wb") as f:
        for chunk in r.iter_content(1024 * 1024):
            f.write(chunk)
    return True


def upload_db(path, repo, token):
    """Безопасная замена: сначала грузим под временным именем, потом удаляем старый
    файл и переименовываем новый -- обрыв посередине не теряет базу."""
    rel = _get_release(repo, token)
    assets = {a["name"]: a for a in rel.get("assets", [])}
    if TMP_ASSET in assets:
        requests.delete(f"https://api.github.com/repos/{repo}/releases/assets/{assets[TMP_ASSET]['id']}",
                        headers=_gh_headers(token), timeout=60).raise_for_status()
    with open(path, "rb") as f:
        r = requests.post(
            f"https://uploads.github.com/repos/{repo}/releases/{rel['id']}/assets",
            params={"name": TMP_ASSET},
            headers={**_gh_headers(token), "Content-Type": "application/octet-stream"},
            data=f, timeout=600,
        )
    r.raise_for_status()
    new_id = r.json()["id"]
    if DB_ASSET in assets:
        requests.delete(f"https://api.github.com/repos/{repo}/releases/assets/{assets[DB_ASSET]['id']}",
                        headers=_gh_headers(token), timeout=60).raise_for_status()
    requests.patch(f"https://api.github.com/repos/{repo}/releases/assets/{new_id}",
                   headers=_gh_headers(token), json={"name": DB_ASSET}, timeout=60).raise_for_status()


# ---------- обработка одного дистрибьютора ----------
def _num(v):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    return f if f == f and f > 0 else None  # NaN и <=0 -- не цена


def _txt(v):
    if v is None or v != v:  # None / NaN
        return ""
    return str(v).strip()


def apply_distributor(conn, dist_id, df, ts):
    """Сравнивает загрузку df с базой и записывает изменения. Возвращает словарь счётчиков."""
    existing = {
        pid: (price, active, missing)
        for pid, price, active, missing in conn.execute(
            "SELECT pid, price, active, missing_runs FROM products WHERE dist_id=?", (dist_id,))
    }
    first_load = not existing
    prev_active = sum(1 for v in existing.values() if v[1])

    inserts, updates, events = [], [], []
    seen = set()
    n_new = n_price = n_back = 0

    for r in df.to_dict("records"):
        pid = int(r["ID"])
        if pid in seen:
            continue
        seen.add(pid)
        name = _txt(r.get("Наименование"))
        vendor = _txt(r.get("Производитель"))
        part = _txt(r.get("Артикул"))
        barcode = _txt(r.get("Штрихкод"))
        ntin = _txt(r.get("NTIN"))
        price = _num(r.get("Цена, KZT"))
        try:
            qty = int(float(r.get("Наличие, шт") or 0))
        except (TypeError, ValueError):
            qty = 0
        keys = (name, vendor, norm_vendor(vendor), part, norm_part(part),
                barcode, norm_digits(barcode), ntin, norm_digits(ntin))

        if pid not in existing:
            inserts.append((dist_id, pid, *keys, price, qty, ts, ts))
            if not first_load:
                events.append((ts, dist_id, pid, "new", None, price))
                n_new += 1
            continue

        old_price, active, _missing = existing[pid]
        if not active:
            events.append((ts, dist_id, pid, "back", old_price, price or old_price))
            n_back += 1
        if price and old_price and abs(price - old_price) > 1e-9:
            events.append((ts, dist_id, pid, "price", old_price, price))
            n_price += 1
        new_price = price if price else old_price  # пустую цену не затираем
        updates.append((*keys, new_price, qty, ts, dist_id, pid))

    n_now = len(seen)
    suspicious = (not first_load and prev_active > 0
                  and n_now < prev_active * (1 - DROP_ALARM))

    n_gone = 0
    gone_updates, miss_updates = [], []
    if not first_load and not suspicious:
        for pid, (old_price, active, missing) in existing.items():
            if pid in seen or not active:
                continue
            missing += 1
            if missing >= MISSING_LIMIT:
                gone_updates.append((dist_id, pid))
                events.append((ts, dist_id, pid, "gone", old_price, None))
                n_gone += 1
            else:
                miss_updates.append((missing, dist_id, pid))

    conn.executemany(
        "INSERT INTO products (dist_id,pid,name,vendor,vendor_norm,part,part_norm,barcode,barcode_norm,"
        "ntin,ntin_norm,price,qty,first_seen,last_seen) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", inserts)
    conn.executemany(
        "UPDATE products SET name=?,vendor=?,vendor_norm=?,part=?,part_norm=?,barcode=?,barcode_norm=?,"
        "ntin=?,ntin_norm=?,price=?,qty=?,last_seen=?,missing_runs=0,active=1 WHERE dist_id=? AND pid=?",
        updates)
    conn.executemany("UPDATE products SET missing_runs=? WHERE dist_id=? AND pid=?", miss_updates)
    conn.executemany("UPDATE products SET active=0, missing_runs=? WHERE dist_id=? AND pid=?",
                     [(MISSING_LIMIT, d, p) for d, p in gone_updates])
    conn.executemany(
        "INSERT INTO events (ts,dist_id,pid,kind,old_price,new_price) VALUES (?,?,?,?,?,?)", events)

    status = "first_load" if first_load else ("suspicious" if suspicious else "ok")
    conn.execute("INSERT INTO runs VALUES (?,?,?,?,?,?,?,?)",
                 (ts, dist_id, status, n_now, n_new, n_price, n_gone, n_back))
    return {"status": status, "items": n_now, "new": n_new, "price": n_price,
            "gone": n_gone, "back": n_back}


# ---------- точка входа для основного скрипта ----------
LOCAL_DB = "history.sqlite"


def sync_in(dfs_by_id, names_by_id, ts, local_path=None):
    """Скачивает базу, применяет текущую загрузку. Возвращает путь к локальной базе
    (или None, если история не настроена). Выгрузка обратно -- отдельно, publish_db(),
    чтобы между ними успели отправиться уведомления и помечены как отправленные.
    dfs_by_id -- только успешно загруженные в этом запуске дистрибьюторы
    (остальных не трогаем: сбой загрузки не считается пропажей товаров).
    local_path -- для тестов: работать с локальным файлом, без GitHub."""
    repo = os.environ.get("HISTORY_REPO")
    token = os.environ.get("HISTORY_GH_TOKEN")
    path = local_path or LOCAL_DB
    if local_path is None:
        if not (repo and token):
            print("  История: HISTORY_REPO / HISTORY_GH_TOKEN не заданы -- шаг пропущен.")
            return None
        if download_db(path, repo, token):
            print(f"  История: база скачана ({os.path.getsize(path) / 1e6:.1f} МБ)")
        else:
            print("  История: базы ещё нет -- создаю новую")

    conn = sqlite3.connect(path)
    conn.executescript(SCHEMA)
    try:
        for dist_id, df in dfs_by_id.items():
            name = names_by_id.get(dist_id, dist_id)
            try:
                with conn:  # транзакция на дистрибьютора: при ошибке откатывается целиком
                    res = apply_distributor(conn, dist_id, df, ts)
                print(f"  История [{name}]: {res['status']}, позиций {res['items']}, "
                      f"новых {res['new']}, цен изменено {res['price']}, "
                      f"пропало {res['gone']}, вернулось {res['back']}")
                if res["status"] == "suspicious":
                    print(f"    ВНИМАНИЕ: у {name} позиций резко меньше, чем раньше -- "
                          f"счётчики 'пропала' не обновлялись")
            except Exception as e:
                print(f"  История [{name}]: ОШИБКА {e}")
    finally:
        conn.close()
    return path


def publish_db(path):
    """Выгружает базу в приватный репозиторий (3 попытки)."""
    repo, token = os.environ["HISTORY_REPO"], os.environ["HISTORY_GH_TOKEN"]
    for attempt in range(1, 4):
        try:
            upload_db(path, repo, token)
            print("  История: база выгружена в приватный репозиторий")
            return
        except Exception as e:
            print(f"  История: выгрузка не удалась ({attempt}/3): {e}")
            time.sleep(attempt * 5)
    raise RuntimeError("Не удалось выгрузить базу истории")


# ---------- лист "Изменения" и сводка в Telegram ----------
KIND_RU = {"new": "Новая позиция", "price": "Изменение цены", "gone": "Пропала", "back": "Вернулась"}


def recent_changes(path, names_by_id, ts, days=7):
    """События за последние days дней -- таблица для листа "Изменения"."""
    import pandas as pd
    since = (datetime.strptime(ts, "%Y-%m-%d %H:%M:%S") - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
    conn = sqlite3.connect(path)
    try:
        df = pd.read_sql_query(
            "SELECT e.ts, e.dist_id, e.kind, p.vendor, p.part, p.name, e.old_price, e.new_price "
            "FROM events e LEFT JOIN products p ON p.dist_id=e.dist_id AND p.pid=e.pid "
            "WHERE e.ts >= ? ORDER BY e.ts DESC, e.dist_id, p.name", conn, params=(since,))
    finally:
        conn.close()
    out = pd.DataFrame({
        "Дата": pd.to_datetime(df["ts"]),
        "Дистрибьютор": df["dist_id"].map(lambda d: names_by_id.get(d, d)),
        "Событие": df["kind"].map(KIND_RU),
        "Производитель": df["vendor"].fillna("").replace("-", ""),
        "Артикул": df["part"].fillna(""),
        "Наименование": df["name"].fillna(""),
        "Было, KZT": df["old_price"],
        "Стало, KZT": df["new_price"],
    })
    out["Изменение, %"] = (df["new_price"] / df["old_price"] - 1).round(4)  # доля: -0.3 = -30%
    return out


def _fmt_money(x):
    return f"{x:,.0f}".replace(",", " ")


def _telegram_send(token, chat_id, text):
    """Отправляет текст, разбивая на сообщения до 4000 символов по границам строк."""
    chunks, cur = [], ""
    for line in text.split("\n"):
        if len(cur) + len(line) + 1 > 4000:
            chunks.append(cur)
            cur = ""
        cur += line + "\n"
    if cur.strip():
        chunks.append(cur)
    for chunk in chunks:
        r = requests.post(f"https://api.telegram.org/bot{token}/sendMessage",
                          json={"chat_id": chat_id, "text": chunk, "disable_web_page_preview": True},
                          timeout=30)
        r.raise_for_status()
        time.sleep(1)


def build_digest_text(conn, names_by_id, ts, threshold_pct):
    """Собирает текст сводки по неотправленным событиям. None, если событий нет."""
    rows = conn.execute(
        "SELECT e.id, e.ts, e.dist_id, e.kind, e.old_price, e.new_price, p.name, p.part "
        "FROM events e LEFT JOIN products p ON p.dist_id=e.dist_id AND p.pid=e.pid "
        "WHERE e.sent=0 ORDER BY e.id").fetchall()
    suspicious = conn.execute(
        "SELECT DISTINCT dist_id FROM runs WHERE status='suspicious' AND ts >= ?",
        ((datetime.strptime(ts, "%Y-%m-%d %H:%M:%S") - timedelta(hours=24)).strftime("%Y-%m-%d %H:%M:%S"),)
    ).fetchall()
    if not rows and not suspicious:
        return None, []
    nm = lambda d: names_by_id.get(d, d)
    short = lambda s, n=60: (s or "")[:n] + ("…" if s and len(s) > n else "")

    big, small = [], 0
    new_by, gone_by, back_by = {}, {}, {}
    new_examples = []
    for _id, _ts, d, kind, old, new, name, part in rows:
        if kind == "price" and old and new:
            pct = (new / old - 1) * 100
            if abs(pct) >= threshold_pct:
                big.append((pct, d, name, part, old, new))
            else:
                small += 1
        elif kind == "new":
            new_by[d] = new_by.get(d, 0) + 1
            if len(new_examples) < 15:
                new_examples.append((d, name, part, new))
        elif kind == "gone":
            gone_by[d] = gone_by.get(d, 0) + 1
        elif kind == "back":
            back_by[d] = back_by.get(d, 0) + 1

    first_ts = rows[0][1] if rows else ts
    lines = [f"📊 Сводка изменений: {first_ts[:16]} → {ts[:16]}", ""]
    down = sum(1 for b in big if b[0] < 0)
    lines.append(f"Цены ≥{threshold_pct:g}%: {len(big)} (↓{down}, ↑{len(big) - down}); "
                 f"остальные изменения цен: {small}")
    lines.append(f"Новых позиций: {sum(new_by.values())}; пропало: {sum(gone_by.values())}; "
                 f"вернулось: {sum(back_by.values())}")
    if suspicious:
        lines.append("⚠️ Резкое падение числа позиций за сутки (проверьте): "
                     + ", ".join(nm(d) for (d,) in suspicious))

    if big:
        big.sort(key=lambda b: -abs(b[0]))
        lines += ["", f"Крупные изменения цен (топ {min(len(big), 25)} из {len(big)}):"]
        for pct, d, name, part, old, new in big[:25]:
            arrow = "↓" if pct < 0 else "↑"
            lines.append(f"{arrow}{abs(pct):.0f}% {nm(d)} | {short(part, 20)} | {short(name)} | "
                         f"{_fmt_money(old)} → {_fmt_money(new)}")
    if new_by:
        lines += ["", "Новые позиции по дистрибьюторам: "
                  + ", ".join(f"{nm(d)} {n}" for d, n in sorted(new_by.items(), key=lambda x: -x[1]))]
        lines.append(f"Примеры (первые {len(new_examples)}):")
        for d, name, part, price in new_examples:
            lines.append(f"• {nm(d)} | {short(part, 20)} | {short(name)}"
                         + (f" | {_fmt_money(price)}" if price else ""))
    if gone_by:
        lines += ["", "Пропали: " + ", ".join(f"{nm(d)} {n}" for d, n in sorted(gone_by.items()))]
    if back_by:
        lines += ["Вернулись: " + ", ".join(f"{nm(d)} {n}" for d, n in sorted(back_by.items()))]
    lines += ["", "Полный список за 7 дней -- лист «Изменения» в файле закупщиков."]
    return "\n".join(lines), [r[0] for r in rows]


def send_digest(path, names_by_id, ts):
    """Раз в сутки (после DIGEST_HOUR по Алматы, по умолчанию 9) отправляет в Telegram сводку
    по ещё не отправленным событиям и помечает их отправленными.
    Нужны TELEGRAM_BOT_TOKEN и TELEGRAM_CHAT_ID. Порог цены -- PRICE_ALERT_PCT (по умолчанию 10).
    Возвращает True, если база изменилась (нужно выгрузить её заново)."""
    token = os.environ.get("TELEGRAM_BOT_TOKEN")
    chat_id = os.environ.get("TELEGRAM_CHAT_ID")
    if not (token and chat_id):
        print("  Telegram: TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID не заданы -- сводка пропущена.")
        return False
    digest_hour = int(os.environ.get("DIGEST_HOUR", "9"))
    threshold = float(os.environ.get("PRICE_ALERT_PCT", "10"))
    today, hour = ts[:10], int(ts[11:13])

    conn = sqlite3.connect(path)
    try:
        conn.execute("CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)")
        row = conn.execute("SELECT value FROM meta WHERE key='digest_date'").fetchone()
        if hour < digest_hour or (row and row[0] == today):
            print(f"  Telegram: сводка не требуется (отправляется раз в сутки после {digest_hour}:00)")
            return False
        text, ids = build_digest_text(conn, names_by_id, ts, threshold)
        if text:
            _telegram_send(token, chat_id, text)  # при ошибке исключение: события останутся неотправленными
            print(f"  Telegram: сводка отправлена ({len(ids)} событий)")
        else:
            print("  Telegram: новых событий нет, сводка не отправлялась")
        with conn:
            if ids:
                conn.executemany("UPDATE events SET sent=1 WHERE id=?", [(i,) for i in ids])
            conn.execute("INSERT OR REPLACE INTO meta VALUES ('digest_date', ?)", (today,))
        return True
    finally:
        conn.close()


def update_history(dfs_by_id, names_by_id, ts, local_path=None):
    """Совместимая обёртка: sync_in + publish_db (без сводки). Для тестов и ручных запусков."""
    path = sync_in(dfs_by_id, names_by_id, ts, local_path)
    if path and local_path is None:
        publish_db(path)
    return path
