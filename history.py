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
def update_history(dfs_by_id, names_by_id, ts, local_path=None):
    """Обновляет базу данными текущей загрузки.
    dfs_by_id -- только успешно загруженные в этом запуске дистрибьюторы
    (остальных не трогаем: сбой загрузки не считается пропажей товаров).
    local_path -- для тестов: работать с локальным файлом, без GitHub."""
    repo = os.environ.get("HISTORY_REPO")
    token = os.environ.get("HISTORY_GH_TOKEN")
    remote = local_path is None
    path = local_path or "history.sqlite"
    if remote:
        if not (repo and token):
            print("  История: HISTORY_REPO / HISTORY_GH_TOKEN не заданы -- шаг пропущен.")
            return None
        if download_db(path, repo, token):
            print(f"  История: база скачана ({os.path.getsize(path) / 1e6:.1f} МБ)")
        else:
            print("  История: базы ещё нет -- создаю новую")

    conn = sqlite3.connect(path)
    conn.executescript(SCHEMA)
    summary = {}
    try:
        for dist_id, df in dfs_by_id.items():
            name = names_by_id.get(dist_id, dist_id)
            try:
                with conn:  # транзакция на дистрибьютора: при ошибке откатывается целиком
                    res = apply_distributor(conn, dist_id, df, ts)
                summary[dist_id] = res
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

    if remote:
        for attempt in range(1, 4):
            try:
                upload_db(path, repo, token)
                print("  История: база выгружена в приватный репозиторий")
                break
            except Exception as e:
                print(f"  История: выгрузка не удалась ({attempt}/3): {e}")
                time.sleep(attempt * 5)
        else:
            raise RuntimeError("Не удалось выгрузить базу истории")
    return summary
