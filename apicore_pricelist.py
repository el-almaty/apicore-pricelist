"""
Скрипт собирает прайс-листы от нескольких дистрибьюторов apicore.kz и заливает
на Диск Bitrix24 ДВА разных Excel-файла:

1) "Прайс-лист.xlsx" -- полный, для закупщиков. Все дистрибьюторы из
   APICORE_DISTRIBUTORS, каждый на отдельном листе, плюс лист "Сводка".
   Заливается в папку BITRIX_FOLDER_ID_BUYERS (доступ ограничен).

2) "Прайс-лист (для отдела продаж).xlsx" -- сокращённый, для менеджеров
   по продажам. Только дистрибьюторы из APICORE_DISTRIBUTORS_MANAGERS,
   без листа "Сводка". Заливается в BITRIX_FOLDER_ID_MANAGERS (общий доступ).

Данные по каждому дистрибьютору запрашиваются у apicore только ОДИН раз,
даже если он присутствует в обоих списках.

Все секреты (ключи, ID) берутся из переменных окружения:
- APICORE_API_KEY
- APICORE_CATALOG_CODE           (необязательно, по умолчанию "main")
- APICORE_DISTRIBUTORS           -- JSON-список для файла закупщиков
- APICORE_DISTRIBUTORS_MANAGERS  -- JSON-список для файла отдела продаж
    (формат обоих одинаковый):
    [{"id": "3abb4152", "name": "Дистрибьютор А"}]
- BITRIX_WEBHOOK
- BITRIX_FOLDER_ID_BUYERS
- BITRIX_FOLDER_ID_MANAGERS

Для GitHub Actions эти переменные передаются через Secrets репозитория
(см. .github/workflows/update-pricelist.yml).
"""

import os
import re
import json
import base64
import requests
import pandas as pd
import time
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule

API_KEY = os.environ["APICORE_API_KEY"]
CATALOG_CODE = os.environ.get("APICORE_CATALOG_CODE", "main")
DISTRIBUTORS = json.loads(os.environ["APICORE_DISTRIBUTORS"])
DISTRIBUTORS_MANAGERS = json.loads(os.environ["APICORE_DISTRIBUTORS_MANAGERS"])

BASE_URL = "https://api.apicore.one/dealer"
HEADERS = {
    "Api-Key": API_KEY,
    "Content-Type": "application/json",
    "Accept": "application/json",
}

# --- Bitrix24 ---
BITRIX_WEBHOOK = os.environ["BITRIX_WEBHOOK"]  # напр. https://xxx.bitrix24.kz/rest/xx/xxxxxxxx/
BITRIX_FOLDER_ID_BUYERS = os.environ["BITRIX_FOLDER_ID_BUYERS"]
BITRIX_FOLDER_ID_MANAGERS = os.environ["BITRIX_FOLDER_ID_MANAGERS"]


ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")


def clean_str(value):
    """Убирает управляющие символы, которые Excel-формат (.xlsx) физически
    не может хранить в ячейке -- иначе openpyxl падает с IllegalCharacterError."""
    if isinstance(value, str):
        return ILLEGAL_XLSX_CHARS.sub("", value)
    return value


def call(version, method, body, max_retries=3):
    """Делает POST-запрос к apicore и возвращает JSON-ответ.
    При сбое (таймаут, временная перегрузка сервера и т.п.) повторяет попытку
    с нарастающей паузой, прежде чем сдаться."""
    url = f"{BASE_URL}/{version}/{method}"
    last_exc = None
    for attempt in range(1, max_retries + 1):
        try:
            resp = requests.post(url, headers=HEADERS, json=body, timeout=60)
            resp.raise_for_status()
            return resp.json()
        except requests.exceptions.RequestException as e:
            last_exc = e
            wait = attempt * 5  # 5, 10, 15 секунд
            print(f"    Попытка {attempt}/{max_retries} для {method} не удалась ({e}), жду {wait} сек...")
            time.sleep(wait)
    raise last_exc


def category_chain(cat_id, categories_by_id):
    """Возвращает список названий категорий от корня до текущей (полный путь).
    Идёт вверх по parent_id, пока не дойдёт до корня (parent_id == 0).
    Для товара без категории возвращает ["Без категории"]."""
    if cat_id not in categories_by_id or cat_id == 0:
        return ["Без категории"]

    chain = []
    node = categories_by_id.get(cat_id)
    seen = set()
    while node is not None and node["id"] not in seen:
        seen.add(node["id"])
        chain.append(clean_str(node["name"]))
        parent_id = node.get("parent_id", 0)
        if not parent_id:
            break
        node = categories_by_id.get(parent_id)

    chain.reverse()  # теперь от корня к текущей категории
    return chain


def fetch_all_pages(version, method, body, items_key):
    """Собирает ВСЕ элементы метода, даже если ответ приходит по частям
    (постранично, через offset/next_offset/total). Для небольших дистрибьюторов,
    у которых всё влезает в один ответ, отработает как обычный одиночный запрос."""
    all_items = []
    offset = 0
    while True:
        page_body = dict(body)
        page_body["offset"] = offset
        resp = call(version, method, page_body)
        items = resp.get(items_key, [])
        all_items.extend(items)

        total = resp.get("total")
        next_offset = resp.get("next_offset")
        count = resp.get("count", len(items))

        if total is not None and total > len(items) and (len(all_items) < total or next_offset is not None):
            print(f"    страница: получено {len(all_items)} из {total}")

        # условия остановки: нет информации о постраничности, следующей
        # страницы нет, страница пустая, или offset не продвигается (защита от зацикливания)
        if total is None or next_offset is None or not items or next_offset <= offset:
            break
        offset = next_offset
        time.sleep(0.7)  # лимит apicore -- не больше 2 запросов в секунду

    return all_items


def fetch_distributor_df(distributor_id, run_started_at):
    """Собирает полный прайс-лист (категории + товары + цены + остатки)
    для одного дистрибьютора. Возвращает (DataFrame, stats), где stats -- словарь
    с итогами для листа "Сводка" (число SKU, брендов, сумма стока и т.д.)."""
    body = {"distributor_id": distributor_id, "catalog_code": CATALOG_CODE}

    print("  Получаю список категорий...")
    categories = fetch_all_pages("v1", "distrib.category.list", body, "categories")
    categories_by_id = {c["id"]: c for c in categories}
    print(f"    категорий получено: {len(categories_by_id)}")
    time.sleep(0.7)

    print("  Получаю список товаров...")
    products = fetch_all_pages("v1", "distrib.product.list", body, "products")
    print(f"    товаров получено: {len(products)}")
    time.sleep(0.7)

    print("  Получаю цены...")
    prices_list = fetch_all_pages("v2", "distrib.product.prices", body, "products")
    prices_by_id = {}
    price_updated_by_id = {}
    for p in prices_list:
        prices_by_id[p["product_id"]] = p["purchase"]["price"]
        if "date_update" in p:
            price_updated_by_id[p["product_id"]] = p["date_update"]
    time.sleep(0.7)

    print("  Получаю остатки...")
    qty_list = fetch_all_pages("v1", "distrib.product.quantities", body, "products")
    qty_by_id = {}
    qty_updated_by_id = {}
    for p in qty_list:
        qty_by_id[p["product_id"]] = p["quantity"]
        raw_date = p.get("date_update")
        if raw_date:
            try:
                qty_updated_by_id[p["product_id"]] = datetime.strptime(raw_date, "%d.%m.%Y").date()
            except ValueError:
                qty_updated_by_id[p["product_id"]] = clean_str(raw_date)  # не распознали формат -- оставляем как текст
    time.sleep(0.7)

    # Сначала считаем цепочку категорий для каждого товара и находим
    # максимальную глубину вложенности именно у ЭТОГО дистрибьютора --
    # число колонок категорий подстраивается под неё, но не больше 3:
    # если уровней 4 и больше, всё, что глубже 2-го, склеивается в 3-ю колонку через " > "
    MAX_CAT_COLS = 3
    chains_by_pid = {p["id"]: category_chain(p.get("category_id", 0), categories_by_id) for p in products}
    max_depth = max((len(c) for c in chains_by_pid.values()), default=1)
    col_count = max(min(max_depth, MAX_CAT_COLS), 1)

    if col_count == 1:
        cat_col_names = ["Категория"]
    else:
        cat_col_names = [f"Категория {i} ур." for i in range(1, col_count + 1)]

    def to_display_chain(chain):
        if len(chain) <= col_count:
            return chain + [""] * (col_count - len(chain))
        # уровней больше, чем колонок -- последняя колонка вбирает всё, что глубже
        return chain[: col_count - 1] + [" > ".join(chain[col_count - 1:])]

    rows = []
    for p in products:
        pid = p["id"]
        chain = chains_by_pid[pid]
        display_chain = to_display_chain(chain)
        row = {}
        for col_name, value in zip(cat_col_names, display_chain):
            row[col_name] = value
        row.update({
            "ID": pid,
            "Наименование": clean_str(p["name"]),
            "Производитель": clean_str(p.get("vendor")) or "-",
            "Артикул": clean_str(p.get("vendor_code", "")),
            "Цена, KZT": prices_by_id.get(pid),
            "Наличие, шт": qty_by_id.get(pid, 0),
            "Штрихкод": clean_str(p.get("barcode", "")),
            "NTIN": clean_str(p.get("ntin", "")),
            # это дата, когда КОЛИЧЕСТВО последний раз ИЗМЕНИЛОСЬ у поставщика
            # (не дата подтверждения/выгрузки данных дистрибьютором)
            "Дата изм. стока": clean_str(qty_updated_by_id.get(pid, "")),
            "Данные получены": run_started_at,
        })
        rows.append(row)

    df = pd.DataFrame(rows)
    sort_cols = cat_col_names + ["Наименование"]
    df = df.sort_values(by=sort_cols, key=lambda col: col.str.lower())

    # --- итоги по дистрибьютору для листа "Сводка" ---
    # считаем здесь, пока колонки ещё не удалены и доступны полные цепочки
    # категорий (в самих листах колонок категорий максимум 3, а в сводке нужно до 4 уровней)
    prices_num = pd.to_numeric(df["Цена, KZT"], errors="coerce")
    qty_num = pd.to_numeric(df["Наличие, шт"], errors="coerce").fillna(0)
    has_vendor = df["Производитель"] != "-"
    brands = df.loc[has_vendor, "Производитель"].str.strip().str.lower().nunique() if has_vendor.any() else None
    # только товары с реальной категорией ("Без категории" в подсчёт групп не входит)
    real_chains = [
        chains_by_pid[p["id"]] for p in products
        if p.get("category_id", 0) in categories_by_id and p.get("category_id", 0) != 0
    ]
    stats = {
        "sku": len(df),
        "in_stock": int((qty_num > 0).sum()),
        "brands": brands,
        "stock_value": float((prices_num.fillna(0) * qty_num.clip(lower=0)).sum()),
        # число РАЗЛИЧНЫХ категорий на каждом уровне (по полному пути, чтобы
        # одинаковые названия под разными родителями не склеивались)
        "cat_levels": [len({tuple(c[:lvl]) for c in real_chains if len(c) >= lvl}) for lvl in range(1, 5)],
        "no_price": int((prices_num.isna() | (prices_num <= 0)).sum()),
    }

    # если у ЭТОГО дистрибьютора производитель не указан вообще ни у одного
    # товара -- колонка только мешает (только прочерки), убираем её
    if (df["Производитель"] == "-").all():
        df = df.drop(columns=["Производитель"])

    # то же самое для штрихкода, NTIN и даты изменения остатка -- если пусто у всех товаров, колонка не нужна
    for col in ["Штрихкод", "NTIN", "Дата изм. стока"]:
        if (df[col].astype(str).str.strip() == "").all():
            df = df.drop(columns=[col])

    return df, stats


def sanitize_sheet_name(name):
    """Названия листов Excel не могут содержать [ ] : * ? / \\ и длиннее 31 символа."""
    clean = re.sub(r"[\[\]:*?/\\]", "", name).strip()
    return clean[:31] if clean else "Лист"


def format_worksheet(ws, df):
    """Оформляет один лист как Excel-таблицу (Table): фильтры, жирная шапка,
    полосатая заливка, подходит как источник для сводных таблиц.
    Плюс подбирает ширину столбцов по содержимому и формат чисел."""
    n_rows = ws.max_row
    n_cols = ws.max_column
    last_col_letter = get_column_letter(n_cols)

    table_name = re.sub(r"[^A-Za-z0-9_]", "_", ws.title) or "Table"
    table = Table(displayName=f"T_{table_name}"[:255], ref=f"A1:{last_col_letter}{n_rows}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9", showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(table)

    for cell in ws[1]:
        cell.font = Font(bold=True)

    ws.freeze_panes = "A2"

    # По умолчанию ширина колонки = длина самого длинного значения (+запас),
    # но для колонок категорий задан свой потолок -- иначе они растягивают лист
    header_by_col_idx = {c: cell.value for c, cell in enumerate(ws[1], start=1)}

    for col_idx in range(1, n_cols + 1):
        letter = get_column_letter(col_idx)
        max_len = max(
            len(str(cell.value)) if cell.value is not None else 0
            for cell in ws[letter]
        )
        header = header_by_col_idx.get(col_idx) or ""
        if header.startswith("Категория"):
            cap = 35
        elif header == "Артикул":
            cap = 40
        else:
            cap = 60
        ws.column_dimensions[letter].width = min(max_len + 2, cap)

    price_col = df.columns.get_loc("Цена, KZT") + 1
    qty_col = df.columns.get_loc("Наличие, шт") + 1
    date_col = df.columns.get_loc("Дата изм. стока") + 1 if "Дата изм. стока" in df.columns else None
    for row in range(2, n_rows + 1):
        ws.cell(row=row, column=price_col).number_format = "#,##0"
        ws.cell(row=row, column=qty_col).number_format = "#,##0"
        if date_col:
            ws.cell(row=row, column=date_col).number_format = "dd.mm.yyyy"

    # колонки аналогов (есть только на листах из ANALOGS_FOR)
    extra_formats = {"Мин. цена": "#,##0", "Разница, KZT": "#,##0", "Разница, %": "0.0%", "Кол-во там": "#,##0"}
    for header, fmt in extra_formats.items():
        if header in df.columns:
            col = df.columns.get_loc(header) + 1
            for row in range(2, n_rows + 1):
                ws.cell(row=row, column=col).number_format = fmt


def build_summary_sheet(wb, distributors_and_sheets, run_started_dt):
    """Создаёт первый лист 'Сводка': по каждому дистрибьютору -- когда получены
    данные и сколько часов назад, с цветовой индикацией:
    зелёный -- обновлено < 1 часа назад
    жёлтый  -- от 1 до 24 часов назад
    красный -- сутки и более назад (вероятно, автообновление сломалось)"""
    ws = wb.create_sheet("Сводка", 0)

    headers = [
        "Дистрибьютор", "Данные получены", "Обновлено, часов назад",
        "SKU", "В наличии", "Бренды", "~Сток",
        "Кат1", "Кат2", "Кат3", "Кат4", "Без цены",
    ]
    for col_idx, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=header).font = Font(bold=True)

    row = 2
    for name, sheet_name, stats in distributors_and_sheets:
        ws.cell(row=row, column=1, value=name)
        cell_b = ws.cell(row=row, column=2, value=run_started_dt.replace(tzinfo=None))
        cell_b.number_format = "dd.mm.yyyy hh:mm:ss"
        cell_c = ws.cell(row=row, column=3, value=f"=NOW()-B{row}")
        cell_c.number_format = "[h]:mm"
        # кликабельная ссылка на лист этого дистрибьютора
        ws.cell(row=row, column=1).hyperlink = f"#'{sheet_name}'!A1"
        ws.cell(row=row, column=1).font = Font(color="0563C1", underline="single")

        # итоги по дистрибьютору (статические значения, посчитаны при сборке файла);
        # "-" там, где данных нет (нет колонки производителя / такого уровня категорий)
        if stats:
            values = (
                [stats["sku"], stats["in_stock"], stats["brands"] or "-", round(stats["stock_value"])]
                + [n or "-" for n in stats["cat_levels"]]
                + [stats["no_price"]]
            )
            for offset, value in enumerate(values):
                cell = ws.cell(row=row, column=4 + offset, value=value)
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
        row += 1

    last_row = row - 1
    if last_row >= 2:
        rng = f"C2:C{last_row}"
        red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        yellow = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        # порядок важен: правила проверяются по очереди, stopIfTrue прерывает
        # проверку на первом совпавшем условии
        rule_red = CellIsRule(operator="greaterThan", formula=["1"], fill=red, stopIfTrue=True)
        rule_yellow = CellIsRule(operator="greaterThan", formula=["1/24"], fill=yellow, stopIfTrue=True)
        rule_green = CellIsRule(operator="lessThanOrEqual", formula=["1/24"], fill=green, stopIfTrue=True)
        ws.conditional_formatting.add(rng, rule_red)
        ws.conditional_formatting.add(rng, rule_yellow)
        ws.conditional_formatting.add(rng, rule_green)

    widths = [32, 22, 24, 9, 11, 9, 18, 7, 7, 7, 7, 11]
    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.freeze_panes = "A2"


def find_existing_file_id(folder_id, filename):
    """Ищет в папке файл с указанным именем. Возвращает его ID или None, если не найден."""
    url = f"{BITRIX_WEBHOOK}disk.folder.getchildren"
    resp = requests.post(url, data={"id": folder_id}, timeout=60)
    resp.raise_for_status()
    result = resp.json()
    for item in result.get("result", []):
        if item.get("TYPE") == "file" and item.get("NAME") == filename:
            return item["ID"]
    return None


def upload_to_bitrix_disk(local_file_path, folder_id, filename):
    """Загружает файл в указанную папку на Диске Bitrix24.
    Если файл с таким именем уже существует -- обновляет его СОДЕРЖИМОЕ
    через disk.file.uploadversion (передаётся сразу base64, одним запросом),
    благодаря чему ID файла и ссылка на него не меняются от запуска к запуску.
    Если файла ещё нет -- создаёт его через disk.folder.uploadfile
    (двухшаговая схема с uploadUrl, только в самый первый раз)."""
    existing_file_id = find_existing_file_id(folder_id, filename)

    if existing_file_id:
        print(f"Файл '{filename}' уже существует (ID {existing_file_id}) -- обновляю версию.")
        with open(local_file_path, "rb") as f:
            content_b64 = base64.b64encode(f.read()).decode("ascii")

        data = {
            "id": existing_file_id,
            "fileContent[0]": filename,
            "fileContent[1]": content_b64,
        }
        resp = requests.post(f"{BITRIX_WEBHOOK}disk.file.uploadversion", data=data, timeout=120)
        if not resp.ok:
            print("Bitrix24 вернул ошибку, тело ответа:", resp.text)
        resp.raise_for_status()
        result = resp.json()
        print("Ответ Bitrix24:", result)
        if "result" not in result:
            raise RuntimeError(f"Bitrix24 вернул ошибку при обновлении версии: {result}")
        print("Файл на Диске Bitrix24 обновлён.")
        return result["result"]

    print(f"Файла '{filename}' ещё нет -- создаю новый.")
    step1_url = f"{BITRIX_WEBHOOK}disk.folder.uploadfile"
    data = {
        "id": folder_id,
        "data[NAME]": filename,
    }
    resp1 = requests.post(step1_url, data=data, timeout=60)
    if not resp1.ok:
        print("Bitrix24 (шаг 1) вернул ошибку, тело ответа:", resp1.text)
    resp1.raise_for_status()
    step1_result = resp1.json()
    print("Шаг 1 (получение uploadUrl):", step1_result)

    if "result" not in step1_result or "uploadUrl" not in step1_result["result"]:
        raise RuntimeError(f"Не удалось получить uploadUrl: {step1_result}")

    upload_url = step1_result["result"]["uploadUrl"]

    with open(local_file_path, "rb") as f:
        files = {"file": (filename, f)}
        resp2 = requests.post(upload_url, files=files, timeout=120)
    if not resp2.ok:
        print("Bitrix24 (шаг 2) вернул ошибку, тело ответа:", resp2.text)
    resp2.raise_for_status()
    step2_result = resp2.json()
    print("Шаг 2 (загрузка содержимого):", step2_result)

    if "result" not in step2_result:
        raise RuntimeError(f"Bitrix24 вернул ошибку при загрузке файла: {step2_result}")

    print("Файл загружен на Диск Bitrix24.")
    return step2_result["result"]


def build_changes_sheet(wb, changes_df, position):
    """Лист 'Изменения': события из базы истории за последние дни (новые позиции,
    изменения цен, пропажи). Данные -- готовые значения; лист обновляется при каждом запуске."""
    ws = wb.create_sheet("Изменения", position)
    headers = list(changes_df.columns)
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h).font = Font(bold=True)
    for r, rec in enumerate(changes_df.itertuples(index=False), start=2):
        for c, v in enumerate(rec, start=1):
            if v is None or (isinstance(v, float) and v != v) or v is pd.NaT:
                continue
            if hasattr(v, "to_pydatetime"):
                v = v.to_pydatetime()
            ws.cell(row=r, column=c, value=clean_str(v) if isinstance(v, str) else v)
    n_rows = len(changes_df) + 1
    fmt = {"Дата": "dd.mm.yyyy hh:mm", "Было, KZT": "#,##0", "Стало, KZT": "#,##0", "Изменение, %": "0.0%"}
    for c, h in enumerate(headers, start=1):
        letter = get_column_letter(c)
        if h in fmt:
            for r in range(2, n_rows + 1):
                ws.cell(row=r, column=c).number_format = fmt[h]
        longest = max([len(str(h))] + [len(str(ws.cell(row=r, column=c).value or "")) for r in range(2, min(n_rows, 300) + 1)])
        ws.column_dimensions[letter].width = min(longest + 2, 60)
    if n_rows >= 2:  # Excel-таблица (фильтры) только если есть хотя бы одна строка данных
        table = Table(displayName="T_Changes", ref=f"A1:{get_column_letter(len(headers))}{n_rows}")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
        ws.add_table(table)
    ws.freeze_panes = "A2"


def build_excel_file(out_file, distributor_entries, dfs_by_id, run_started_dt, include_summary,
                     exclude_columns=None, stats_by_id=None, changes_df=None):
    """Собирает один Excel-файл из уже полученных данных.
    distributor_entries -- список (id, name) в нужном порядке для этого файла.
    dfs_by_id -- общий кэш {distributor_id: df} для ВСЕХ когда-либо запрошенных дистрибьюторов.
    exclude_columns -- колонки, которые не нужны именно в этом файле (напр. для менеджеров).
    Возвращает (dfs_by_sheet, succeeded_names) для лога, либо None, если нечего сохранять."""
    dfs_by_sheet = {}
    succeeded_names = []
    for dist_id, name in distributor_entries:
        if dist_id not in dfs_by_id:
            continue  # не получилось при сборе (см. failed в main) -- пропускаем молча
        df = dfs_by_id[dist_id]
        if exclude_columns:
            cols_to_drop = [c for c in exclude_columns if c in df.columns]
            if cols_to_drop:
                df = df.drop(columns=cols_to_drop)
        sheet_name = sanitize_sheet_name(name)
        base_name, i = sheet_name, 2
        while sheet_name in dfs_by_sheet:
            suffix = f" ({i})"
            sheet_name = base_name[: 31 - len(suffix)] + suffix
            i += 1
        dfs_by_sheet[sheet_name] = df
        succeeded_names.append((name, sheet_name, (stats_by_id or {}).get(dist_id)))

    if not dfs_by_sheet:
        print(f"  Пропускаю {out_file}: нет ни одного успешно обработанного дистрибьютора для этого файла.")
        return None

    with pd.ExcelWriter(out_file, engine="openpyxl") as writer:
        for sheet_name, df in dfs_by_sheet.items():
            df.to_excel(writer, index=False, sheet_name=sheet_name)

    wb = load_workbook(out_file)
    for sheet_name, df in dfs_by_sheet.items():
        format_worksheet(wb[sheet_name], df)
    if include_summary:
        build_summary_sheet(wb, succeeded_names, run_started_dt)
    if changes_df is not None:
        build_changes_sheet(wb, changes_df, position=1 if include_summary else 0)
    wb.save(out_file)

    total_rows = sum(len(df) for df in dfs_by_sheet.values())
    print(f"  Готово: {out_file} ({len(dfs_by_sheet)} листов, {total_rows} строк всего)")
    return dfs_by_sheet


def main():
    run_started_dt = datetime.now(ZoneInfo("Asia/Almaty"))
    run_started_at = run_started_dt.strftime("%d.%m.%Y %H:%M:%S")

    # объединяем оба списка -- каждого дистрибьютора запрашиваем у apicore ОДИН раз,
    # даже если он присутствует в обоих файлах (напр. elco.kz -- и у закупщиков, и у продаж)
    combined_by_id = {}
    for d in DISTRIBUTORS + DISTRIBUTORS_MANAGERS:
        combined_by_id.setdefault(d["id"], d)

    dfs_by_id = {}
    stats_by_id = {}
    failed = []
    for d in combined_by_id.values():
        print(f"=== Дистрибьютор: {d['name']} ({d['id']}) ===")
        try:
            df, stats = fetch_distributor_df(d["id"], run_started_at)
            dfs_by_id[d["id"]] = df
            stats_by_id[d["id"]] = stats
            print(f"  готово: {len(df)} строк")
        except Exception as e:
            print(f"  ОШИБКА при обработке {d['name']} ({d['id']}): {e}")
            failed.append(d["name"])

    if not dfs_by_id:
        raise RuntimeError("Ни один дистрибьютор не обработан успешно -- файлы не созданы.")

    # --- история цен (SQLite в приватном репозитории) ---
    # Любой сбой истории не должен ломать выпуск прайс-листов: ловим всё здесь.
    print("--- История ---")
    history_failed = False
    history_path = None
    changes_df = None
    names_by_id = {d["id"]: d["name"] for d in combined_by_id.values()}
    history_ts = run_started_dt.strftime("%Y-%m-%d %H:%M:%S")
    watch = None
    buyers_dfs = dict(dfs_by_id)  # для файла закупщиков: сюда добавятся колонки аналогов
    try:
        import history
        watch = history.load_watchlist()
        print(f"  Белый список категорий: {'нет файла, следим за всем' if watch is None else f'{len(watch)} дистрибьюторов'}")
        history_path = history.sync_in(dfs_by_id, names_by_id, history_ts)
        if history_path:
            changes_df = history.recent_changes(history_path, names_by_id, history_ts, days=7, watch=watch)
            # аналоги: минимальная цена у других дистрибьюторов (ANALOGS_FOR -- имена через запятую)
            targets = {n.strip().lower() for n in os.environ.get("ANALOGS_FOR", "pulser").split(",") if n.strip()}
            for dist_id, name in names_by_id.items():
                if name.strip().lower() in targets and dist_id in dfs_by_id:
                    analogs = history.find_analogs(history_path, dist_id, names_by_id)
                    df = dfs_by_id[dist_id].copy()
                    for col in ["Мин. цена у", "Мин. цена", "Разница, KZT", "Разница, %", "Кол-во там", "Аналог"]:
                        df[col] = [analogs.get(int(pid), {}).get(col) for pid in df["ID"]]
                    buyers_dfs[dist_id] = df
                    print(f"  Аналоги для {name}: найдено {len(analogs)} из {len(df)}")
    except Exception as e:
        history_failed = True
        print(f"ВНИМАНИЕ: история не обновлена: {e}")

    print("--- Файл для закупщиков (полный) ---")
    buyers_entries = [(d["id"], d["name"]) for d in DISTRIBUTORS]
    buyers_sheets = build_excel_file(
        "pricelist_buyers.xlsx", buyers_entries, buyers_dfs, run_started_dt,
        include_summary=True, stats_by_id=stats_by_id, changes_df=changes_df
    )
    if buyers_sheets:
        upload_to_bitrix_disk("pricelist_buyers.xlsx", BITRIX_FOLDER_ID_BUYERS, "Прайс-лист.xlsx")

    print("--- Файл для отдела продаж (сокращённый) ---")
    managers_entries = [(d["id"], d["name"]) for d in DISTRIBUTORS_MANAGERS]
    managers_sheets = build_excel_file(
        "pricelist_managers.xlsx", managers_entries, dfs_by_id, run_started_dt,
        include_summary=False, exclude_columns=["Дата изм. стока"]
    )
    if managers_sheets:
        upload_to_bitrix_disk(
            "pricelist_managers.xlsx", BITRIX_FOLDER_ID_MANAGERS, "Прайс-лист (для отдела продаж).xlsx"
        )

    # --- история: выгрузка базы обратно и сводка в Telegram ---
    if history_path:
        try:
            history.send_urgent(history_path, names_by_id, history_ts, watch)
            history.send_digest(history_path, names_by_id, history_ts, watch)  # помечает отправленные события в базе
        except Exception as e:
            print(f"ВНИМАНИЕ: сводка в Telegram не отправлена: {e}")
        try:
            history.publish_db(history_path)
        except Exception as e:
            history_failed = True
            print(f"ВНИМАНИЕ: база истории не выгружена: {e}")

    if failed:
        print(f"ВНИМАНИЕ: не удалось обработать {len(failed)} дистрибьютор(ов): {', '.join(failed)}")
    if failed or history_failed:
        raise SystemExit(1)  # файлы всё равно загружены (что успело собраться), но запуск помечается проблемным


if __name__ == "__main__":
    main()
