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
  * Позиция считается пропавшей (gone), если её нет в выгрузке GONE_HOURS часов
    подряд (по умолчанию 24). Короткие "мигания" (alstyle) событий не порождают.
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
GONE_HOURS = float(os.environ.get("GONE_HOURS", "24"))
# Аномальная выгрузка цен: за один запуск у дистрибьютора изменились на ANOMALY_PCT% и больше
# не меньше ANOMALY_MIN позиций и не меньше ANOMALY_SHARE от всех позиций.
ANOMALY_PCT = float(os.environ.get("ANOMALY_PCT", "30"))
ANOMALY_MIN = int(os.environ.get("ANOMALY_MIN", "20"))
ANOMALY_SHARE = float(os.environ.get("ANOMALY_SHARE", "0.02"))
ANOMALY_HOURS = float(os.environ.get("ANOMALY_HOURS", "24"))  # сколько часов держать пометку в прайсе
LAST_RESULTS = {}  # итоги последнего sync_in по дистрибьюторам (для основного скрипта)
DROP_ALARM = 0.30

SCHEMA = """
CREATE TABLE IF NOT EXISTS products (
    dist_id TEXT NOT NULL,
    pid INTEGER NOT NULL,
    name TEXT, vendor TEXT, vendor_norm TEXT,
    part TEXT, part_norm TEXT,
    barcode TEXT, barcode_norm TEXT,
    ntin TEXT, ntin_norm TEXT,
    category TEXT,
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
    status TEXT NOT NULL,          -- ok / first_load / suspicious / anomaly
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


def category_path(r, cat_cols):
    """Полный путь категории из колонок листа: 'Комплектующие > Видеокарты'.
    Уровни глубже 3-го уже склеены через ' > ' в последней колонке -- путь получается полным."""
    parts = [_txt(r.get(c)) for c in cat_cols]
    return " > ".join(p for p in parts if p)


def apply_distributor(conn, dist_id, df, ts):
    """Сравнивает загрузку df с базой и записывает изменения. Возвращает словарь счётчиков."""
    existing = {
        pid: (price, active, missing, last_seen)
        for pid, price, active, missing, last_seen in conn.execute(
            "SELECT pid, price, active, missing_runs, last_seen FROM products WHERE dist_id=?", (dist_id,))
    }
    first_load = not existing
    prev_active = sum(1 for v in existing.values() if v[1])
    cat_cols = [c for c in df.columns if str(c).startswith("Категория")]
    now = datetime.strptime(ts, "%Y-%m-%d %H:%M:%S")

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
                barcode, norm_digits(barcode), ntin, norm_digits(ntin), category_path(r, cat_cols))

        if pid not in existing:
            inserts.append((dist_id, pid, *keys, price, qty, ts, ts))
            if not first_load:
                events.append((ts, dist_id, pid, "new", None, price))
                n_new += 1
            continue

        old_price, active, _missing, _last = existing[pid]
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

    # Пропажа -- по ВРЕМЕНИ: позиции нет в выгрузке GONE_HOURS часов подряд.
    # (у alstyle позиции массово мигают и возвращаются в течение нескольких часов)
    n_gone = 0
    gone_updates, miss_updates = [], []
    if not first_load and not suspicious:
        for pid, (old_price, active, missing, last_seen) in existing.items():
            if pid in seen or not active:
                continue
            hours_away = (now - datetime.strptime(last_seen, "%Y-%m-%d %H:%M:%S")).total_seconds() / 3600
            if hours_away >= GONE_HOURS:
                gone_updates.append((missing + 1, dist_id, pid))
                events.append((ts, dist_id, pid, "gone", old_price, None))
                n_gone += 1
            else:
                miss_updates.append((missing + 1, dist_id, pid))

    conn.executemany(
        "INSERT INTO products (dist_id,pid,name,vendor,vendor_norm,part,part_norm,barcode,barcode_norm,"
        "ntin,ntin_norm,category,price,qty,first_seen,last_seen) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        inserts)
    conn.executemany(
        "UPDATE products SET name=?,vendor=?,vendor_norm=?,part=?,part_norm=?,barcode=?,barcode_norm=?,"
        "ntin=?,ntin_norm=?,category=?,price=?,qty=?,last_seen=?,missing_runs=0,active=1 "
        "WHERE dist_id=? AND pid=?", updates)
    conn.executemany("UPDATE products SET missing_runs=? WHERE dist_id=? AND pid=?", miss_updates)
    conn.executemany("UPDATE products SET active=0, missing_runs=? WHERE dist_id=? AND pid=?", gone_updates)
    conn.executemany(
        "INSERT INTO events (ts,dist_id,pid,kind,old_price,new_price) VALUES (?,?,?,?,?,?)", events)

    # --- проверка на аномальную выгрузку цен ---
    big = [(new / old - 1) * 100 for (_t, _d, _p, kind, old, new) in events
           if kind == "price" and abs((new / old - 1) * 100) >= ANOMALY_PCT]
    up, down = sum(1 for x in big if x > 0), sum(1 for x in big if x < 0)
    anomaly = (not first_load and len(big) >= ANOMALY_MIN and len(big) >= ANOMALY_SHARE * max(n_now, 1))
    if anomaly:
        # изменения цен этой загрузки в журнале остаются (видны на листе "Изменения"),
        # но в сводки и срочные сообщения не идут: sent=2
        conn.execute("UPDATE events SET sent=2 WHERE ts=? AND dist_id=? AND kind='price'", (ts, dist_id))
        conn.execute("INSERT OR REPLACE INTO meta VALUES (?, ?)", (f"anomaly:{dist_id}", ts))

    status = ("first_load" if first_load else "suspicious" if suspicious
              else "anomaly" if anomaly else "ok")
    conn.execute("INSERT INTO runs VALUES (?,?,?,?,?,?,?,?)",
                 (ts, dist_id, status, n_now, n_new, n_price, n_gone, n_back))
    return {"status": status, "items": n_now, "new": n_new, "price": n_price,
            "gone": n_gone, "back": n_back, "anomaly": (up, down) if anomaly else None}


def migrate(conn):
    """Добавляет в старую базу колонки, появившиеся в новых версиях."""
    cols = {row[1] for row in conn.execute("PRAGMA table_info(products)")}
    if "category" not in cols:
        conn.execute("ALTER TABLE products ADD COLUMN category TEXT")
    conn.execute("CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)")
    conn.commit()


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

    LAST_RESULTS.clear()
    conn = sqlite3.connect(path)
    conn.executescript(SCHEMA)
    migrate(conn)
    try:
        for dist_id, df in dfs_by_id.items():
            name = names_by_id.get(dist_id, dist_id)
            try:
                with conn:  # транзакция на дистрибьютора: при ошибке откатывается целиком
                    res = apply_distributor(conn, dist_id, df, ts)
                LAST_RESULTS[dist_id] = res
                print(f"  История [{name}]: {res['status']}, позиций {res['items']}, "
                      f"новых {res['new']}, цен изменено {res['price']}, "
                      f"пропало {res['gone']}, вернулось {res['back']}")
                if res["anomaly"]:
                    print(f"    ВНИМАНИЕ: аномальная выгрузка цен у {name}: на {ANOMALY_PCT:g}%+ "
                          f"изменились {sum(res['anomaly'])} позиций (вверх {res['anomaly'][0]}, "
                          f"вниз {res['anomaly'][1]})")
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


def recent_changes(path, names_by_id, ts, days=7, watch=None):
    """События за последние days дней -- таблица для листа "Изменения"."""
    import pandas as pd
    since = (datetime.strptime(ts, "%Y-%m-%d %H:%M:%S") - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
    conn = sqlite3.connect(path)
    try:
        df = pd.read_sql_query(
            "SELECT e.ts, e.dist_id, e.kind, e.sent, p.vendor, p.part, p.name, p.category, e.old_price, e.new_price "
            "FROM events e LEFT JOIN products p ON p.dist_id=e.dist_id AND p.pid=e.pid "
            "WHERE e.ts >= ? ORDER BY e.ts DESC, e.dist_id, p.name", conn, params=(since,))
    finally:
        conn.close()
    out = pd.DataFrame({
        "Дата": pd.to_datetime(df["ts"]),
        "Дистрибьютор": df["dist_id"].map(lambda d: names_by_id.get(d, d)),
        "Событие": [KIND_RU.get(k, k) + (" (аномальная выгрузка)" if k == "price" and sent == 2 else "")
                    for k, sent in zip(df["kind"], df["sent"])],
        "Производитель": df["vendor"].fillna("").replace("-", ""),
        "Артикул": df["part"].fillna(""),
        "Наименование": df["name"].fillna(""),
        "Было, KZT": df["old_price"],
        "Стало, KZT": df["new_price"],
    })
    out["Изменение, %"] = (df["new_price"] / df["old_price"] - 1).round(4)  # доля: -0.3 = -30%
    out["Категория"] = df["category"].fillna("")
    out["Белый список"] = [
        "да" if in_watch(watch, n, c) else "" for n, c in zip(out["Дистрибьютор"], out["Категория"])
    ] if watch is not None else ""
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


# ---------- белый список категорий ----------
WATCH_FILE = "watch_categories.json"


def load_watchlist(path=WATCH_FILE):
    """{имя дистрибьютора (нижний регистр): [список путей категорий как списков сегментов]}.
    Нет файла -- None (тогда белый список не применяется, следим за всем)."""
    import json
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        raw = json.load(f)
    return {name.strip().lower(): [_segments(p) for p in paths] for name, paths in raw.items()}


def _segments(path):
    return [p.strip().lower() for p in str(path or "").split(" > ") if p.strip()]


def in_watch(watch, dist_name, category):
    """True, если категория товара совпадает с отмеченной или лежит внутри неё."""
    if watch is None:
        return True
    seg = _segments(category)
    return any(seg[:len(w)] == w for w in watch.get(str(dist_name).strip().lower(), []))


def _price_moves(conn, where, params, watch, names_by_id):
    """Изменения цен по позициям: первая старая цена -> последняя новая
    (несколько мелких шагов за период складываются в одно изменение).
    Возвращает два списка (в белом списке / прочие) кортежей (pct, dist, name, old, new)."""
    rows = conn.execute(
        "SELECT e.dist_id, e.pid, e.old_price, e.new_price, p.name, p.category FROM events e "
        "LEFT JOIN products p ON p.dist_id=e.dist_id AND p.pid=e.pid "
        f"WHERE e.kind='price' AND {where} ORDER BY e.id", params).fetchall()
    moves = {}
    for d, pid, old, new, name, cat in rows:
        if (d, pid) in moves:
            moves[(d, pid)][3] = new
        else:
            moves[(d, pid)] = [d, name, old, new, cat]
    watched, other = [], []
    for d, name, old, new, cat in moves.values():
        if not old or not new:
            continue
        item = ((new / old - 1) * 100, d, name, old, new)
        (watched if in_watch(watch, names_by_id.get(d, d), cat) else other).append(item)
    return watched, other


def build_digest_text(conn, names_by_id, ts, threshold_pct, watch):
    """Короткая сводка по неотправленным событиям. (None, []), если сообщать нечего."""
    ids = [r[0] for r in conn.execute("SELECT id FROM events WHERE sent=0")]
    since = (datetime.strptime(ts, "%Y-%m-%d %H:%M:%S") - timedelta(hours=24)).strftime("%Y-%m-%d %H:%M:%S")
    suspicious = [d for (d,) in conn.execute(
        "SELECT DISTINCT dist_id FROM runs WHERE status='suspicious' AND ts >= ?", (since,))]
    if not ids and not suspicious and not conn.execute(
            "SELECT 1 FROM runs WHERE status='anomaly' AND ts >= ?", (since,)).fetchone():
        return None, []
    nm = lambda d: names_by_id.get(d, d)
    short = lambda s, n=55: (s or "")[:n] + ("…" if s and len(s) > n else "")

    watched, other = _price_moves(conn, "e.sent=0", (), watch, names_by_id)
    big = sorted((m for m in watched if abs(m[0]) >= threshold_pct), key=lambda m: -abs(m[0]))
    big_other = sum(1 for m in other if abs(m[0]) >= threshold_pct)

    counts = {"new": {}, "gone": {}, "back": {}}
    new_examples, other_new = [], 0
    for d, pid, kind, price, name, cat in conn.execute(
            "SELECT e.dist_id, e.pid, e.kind, e.new_price, p.name, p.category FROM events e "
            "LEFT JOIN products p ON p.dist_id=e.dist_id AND p.pid=e.pid "
            "WHERE e.sent=0 AND e.kind IN ('new','gone','back') ORDER BY e.id"):
        if not in_watch(watch, nm(d), cat):
            other_new += kind == "new"
            continue
        counts[kind][d] = counts[kind].get(d, 0) + 1
        if kind == "new":
            new_examples.append((d, name, price))

    first = conn.execute("SELECT MIN(ts) FROM events WHERE sent=0").fetchone()[0] or ts
    scope = "по белому списку категорий" if watch is not None else "по всем категориям"
    lines = [f"📊 Сводка {first[:16]} → {ts[11:16]}, {scope}"]
    if big:
        down = sum(1 for m in big if m[0] < 0)
        lines += ["", f"Цены ≥{threshold_pct:g}%: {len(big)} (↓{down} ↑{len(big) - down})"]
        for pct, d, name, old, new in big[:15]:
            lines.append(f"{'↓' if pct < 0 else '↑'}{abs(pct):.0f}% {nm(d)} · {_fmt_money(new)} "
                         f"(было {_fmt_money(old)}) · {short(name)}")
        if len(big) > 15:
            lines.append(f"…и ещё {len(big) - 15}")
    n_new = sum(counts["new"].values())
    if n_new:
        lines += ["", f"Новые: {n_new} — " + ", ".join(
            f"{nm(d)} {n}" for d, n in sorted(counts["new"].items(), key=lambda x: -x[1]))]
        for d, name, price in sorted(new_examples, key=lambda x: -(x[2] or 0))[:10]:
            lines.append(f"• {nm(d)} · {_fmt_money(price) if price else '-'} · {short(name)}")
    for kind, title in (("gone", "Пропали (нет 24 ч+)"), ("back", "Вернулись")):
        if counts[kind]:
            lines.append(f"{title}: " + ", ".join(f"{nm(d)} {n}" for d, n in sorted(counts[kind].items())))
    if not big and not n_new and not counts["gone"] and not counts["back"]:
        lines += ["", "По белому списку существенных изменений нет."]
    if watch is not None and (big_other or other_new):
        lines += ["", f"Прочие категории: цен ≥{threshold_pct:g}% — {big_other}, новых — {other_new}"]
    if suspicious:
        lines += ["", "⚠️ Резкое падение числа позиций за сутки: " + ", ".join(nm(d) for d in suspicious)]
    anomalies = [d for (d,) in conn.execute(
        "SELECT DISTINCT dist_id FROM runs WHERE status='anomaly' AND ts >= ?", (since,))]
    if anomalies:
        lines += ["", "🚨 Аномальные выгрузки цен за сутки (их изменения в сводку не вошли): "
                  + ", ".join(nm(d) for d in anomalies)]
    lines += ["", "Подробно — лист «Изменения» в файле закупщиков."]
    return "\n".join(lines), ids


def _tg_config():
    token, chat_id = os.environ.get("TELEGRAM_BOT_TOKEN"), os.environ.get("TELEGRAM_CHAT_ID")
    return (token, chat_id) if token and chat_id else None


def send_digest(path, names_by_id, ts, watch=None):
    """Раз в сутки (первый запуск после DIGEST_HOUR по Алматы, по умолчанию 9) -- короткая сводка
    по неотправленным событиям; события помечаются отправленными.
    Порог цены -- PRICE_ALERT_PCT (по умолчанию 10)."""
    cfg = _tg_config()
    if not cfg:
        print("  Telegram: TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID не заданы -- сводка пропущена.")
        return False
    digest_hour = int(os.environ.get("DIGEST_HOUR", "9"))
    threshold = float(os.environ.get("PRICE_ALERT_PCT", "10"))
    today, hour = ts[:10], int(ts[11:13])
    conn = sqlite3.connect(path)
    try:
        migrate(conn)
        row = conn.execute("SELECT value FROM meta WHERE key='digest_date'").fetchone()
        if hour < digest_hour or (row and row[0] == today):
            print(f"  Telegram: сводка не требуется (раз в сутки после {digest_hour}:00)")
            return False
        text, ids = build_digest_text(conn, names_by_id, ts, threshold, watch)
        if text:
            _telegram_send(*cfg, text)  # при ошибке исключение: события останутся неотправленными
            print(f"  Telegram: сводка отправлена ({len(ids)} событий)")
        with conn:
            conn.executemany("UPDATE events SET sent=1 WHERE id=?", [(i,) for i in ids])
            conn.execute("INSERT OR REPLACE INTO meta VALUES ('digest_date', ?)", (today,))
        return True
    finally:
        conn.close()


def send_urgent(path, names_by_id, ts, watch=None):
    """Сразу после загрузки: резкие изменения цен ЭТОГО запуска по белому списку
    (порог URGENT_PCT, по умолчанию 20%). В ежедневную сводку они тоже попадут."""
    cfg = _tg_config()
    if not cfg or watch is None:
        return
    limit = float(os.environ.get("URGENT_PCT", "20"))
    conn = sqlite3.connect(path)
    try:
        watched, _ = _price_moves(conn, "e.ts=? AND e.sent=0", (ts,), watch, names_by_id)
    finally:
        conn.close()
    hits = sorted((m for m in watched if abs(m[0]) >= limit), key=lambda m: -abs(m[0]))
    if not hits:
        return
    lines = [f"⚡ Резкие изменения цен (≥{limit:g}%), {ts[11:16]}:"]
    for pct, d, name, old, new in hits[:15]:
        lines.append(f"{'↓' if pct < 0 else '↑'}{abs(pct):.0f}% {names_by_id.get(d, d)} · "
                     f"{_fmt_money(new)} (было {_fmt_money(old)}) · {(name or '')[:55]}")
    if len(hits) > 15:
        lines.append(f"…и ещё {len(hits) - 15}")
    _telegram_send(*cfg, "\n".join(lines))
    print(f"  Telegram: срочное сообщение ({len(hits)} позиций)")


def notify_failures(path, names_by_id, ts, failed_ids, ok_ids):
    """Telegram: один раз при начале сбоя дистрибьютора и один раз при восстановлении
    (а не каждые 30 минут). Состояние хранится в таблице meta базы."""
    cfg = _tg_config()
    conn = sqlite3.connect(path)
    try:
        migrate(conn)
        state = {k[5:]: v for k, v in conn.execute("SELECT key, value FROM meta WHERE key LIKE 'fail:%'")}
        msgs = []
        with conn:
            for d in failed_ids:
                if d not in state:
                    conn.execute("INSERT OR REPLACE INTO meta VALUES (?, ?)", (f"fail:{d}", ts))
                    msgs.append(f"⚠️ {names_by_id.get(d, d)}: данные не получены ({ts[11:16]}). "
                                f"Лист в прайсе не обновлялся (остался прежним, если был).")
            for d, since in state.items():
                if d in ok_ids:
                    conn.execute("DELETE FROM meta WHERE key=?", (f"fail:{d}",))
                    msgs.append(f"✅ {names_by_id.get(d, d)}: данные снова получены "
                                f"(сбой с {since[8:10]}.{since[5:7]} {since[11:16]}).")
        if msgs and cfg:
            _telegram_send(*cfg, "\n".join(msgs))
    finally:
        conn.close()


def notify_anomalies(names_by_id):
    """Telegram сразу после загрузки: у кого в этом запуске аномальная выгрузка цен."""
    cfg = _tg_config()
    msgs = []
    for d, res in LAST_RESULTS.items():
        if res.get("anomaly"):
            up, down = res["anomaly"]
            msgs.append(f"🚨 {names_by_id.get(d, d)}: похоже на ошибочную выгрузку цен — {up + down} позиций "
                        f"изменились на {ANOMALY_PCT:g}% и больше (↑{up} ↓{down}). Изменения не включены "
                        f"в сводки, лист в прайсе помечен красным на {ANOMALY_HOURS:g} ч.")
    if msgs and cfg:
        _telegram_send(*cfg, "\n".join(msgs))


def active_anomalies(path, ts):
    """{dist_id: время аномалии} -- у кого аномалия была за последние ANOMALY_HOURS часов."""
    conn = sqlite3.connect(path)
    try:
        migrate(conn)
        now = datetime.strptime(ts, "%Y-%m-%d %H:%M:%S")
        out = {}
        for key, when in conn.execute("SELECT key, value FROM meta WHERE key LIKE 'anomaly:%'"):
            if (now - datetime.strptime(when, "%Y-%m-%d %H:%M:%S")).total_seconds() / 3600 < ANOMALY_HOURS:
                out[key[8:]] = when
        return out
    finally:
        conn.close()


# ---------- аналоги: минимальная цена у других дистрибьюторов ----------
def model_tokens(name):
    """Похожие на модель/артикул куски названия: буквы+цифры, от 6 знаков."""
    out = set()
    for t in re.findall(r"[0-9A-Za-zА-Яа-я][0-9A-Za-zА-Яа-я\-/.]{4,}", name or ""):
        n = norm_part(t)
        if n and len(n) >= 6 and re.search(r"\d", n) and re.search(r"[A-ZА-Я]", n):
            out.add(n)
    return sorted(out, key=len, reverse=True)


def find_analogs(path, target_id, names_by_id):
    """Для каждой активной позиции target_id -- самая дешёвая активная позиция других
    дистрибьюторов с тем же артикулом (или с моделью из названия, если артикул не совпал).
    Возвращает {pid: {колонка: значение}}."""
    conn = sqlite3.connect(path)
    try:
        rows = conn.execute(
            "SELECT dist_id, pid, name, vendor_norm, part_norm, price, qty FROM products WHERE active=1").fetchall()
    finally:
        conn.close()
    index = {}
    for d, pid, name, vnorm, pnorm, price, qty in rows:
        if d != target_id and pnorm and price and price > 0:
            index.setdefault(pnorm, []).append((price, d, name, vnorm, qty))
    for lst in index.values():
        lst.sort(key=lambda x: x[0])

    out = {}
    for d, pid, name, vnorm, pnorm, price, qty in rows:
        if d != target_id:
            continue
        cand, how = None, None
        if pnorm and pnorm in index:
            cand, how = index[pnorm], "артикул"
        else:
            for tok in model_tokens(name):
                if tok in index:
                    cand, how = index[tok], "модель в названии"
                    break
        if not cand:
            continue
        best_price, best_d, best_name, best_vnorm, best_qty = cand[0]
        name_norm = re.sub(r"[^0-9a-zа-я]", "", (name or "").lower())
        if best_vnorm and vnorm is None and best_vnorm not in name_norm:
            how += ", бренд?"  # бренд аналога не встречается в нашем названии -- проверить
        if (name or "").lower().startswith("уц"):
            how += ", уценка"
        diff = (price - best_price) if price else None
        out[pid] = {
            "Мин. цена у": names_by_id.get(best_d, best_d),
            "Мин. цена": best_price,
            "Разница, KZT": diff,
            "Разница, %": (diff / best_price) if diff is not None else None,
            "Кол-во там": best_qty,
            "Аналог": f"{how}: {(best_name or '')[:80]}",
        }
    return out


def update_history(dfs_by_id, names_by_id, ts, local_path=None):
    """Совместимая обёртка: sync_in + publish_db (без сводки). Для тестов и ручных запусков."""
    path = sync_in(dfs_by_id, names_by_id, ts, local_path)
    if path and local_path is None:
        publish_db(path)
    return path
