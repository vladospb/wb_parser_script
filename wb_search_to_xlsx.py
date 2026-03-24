"""
Простой сбор каталога Wildberries по поисковому запросу в XLSX.

Источники (как у витрины WB):
- поиск: u-search.wb.ru .../v18/search
- цены/размеры/остатки/продавец: card.wb.ru/cards/v4/detail
- описание и группы характеристик: basket-XX.wbbasket.ru/.../info/ru/card.json
"""

from __future__ import annotations

import json
import sys
import time
from typing import Any

import pandas as pd
import requests
from tqdm import tqdm

# --- настройки под себя ---
QUERY = "пальто из натуральной шерсти"
OUTPUT_FILE = "wb_catalog.xlsx"
OUTPUT_FILE_SUB = "wb_sub_catalog.xlsx"
DEST = -1257786  # регион доставки (как у сайта; при необходимости поменяйте)
REQUEST_PAUSE_SEC = 0.6  # пауза между запросами; при 429 увеличьте (например, 1.0–2.0)
MAX_PAGES: int | None = None  # None = все страницы; иначе ограничение (например, 5)
# Сохранять Excel каждые N успешно добавленных строк (0 — только при завершении / сбое)
CHECKPOINT_EVERY = 25

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json",
    "Accept-Language": "ru-RU,ru;q=0.9",
    "Referer": "https://www.wildberries.ru/",
}


def basket_for_vol(vol: int) -> str:
    """Номер корзины CDN по vol (артикул // 100_000), как в типовых парсерах WB."""
    if vol <= 143:
        return "01"
    if vol <= 287:
        return "02"
    if vol <= 431:
        return "03"
    if vol <= 719:
        return "04"
    if vol <= 1007:
        return "05"
    if vol <= 1061:
        return "06"
    if vol <= 1115:
        return "07"
    if vol <= 1169:
        return "08"
    if vol <= 1313:
        return "09"
    if vol <= 1601:
        return "10"
    if vol <= 1655:
        return "11"
    if vol <= 1919:
        return "12"
    if vol <= 2045:
        return "13"
    if vol <= 2189:
        return "14"
    if vol <= 2405:
        return "15"
    if vol <= 2621:
        return "16"
    if vol <= 2837:
        return "17"
    if vol <= 3053:
        return "18"
    if vol <= 3269:
        return "19"
    if vol <= 3485:
        return "20"
    if vol <= 3701:
        return "21"
    if vol <= 3917:
        return "22"
    if vol <= 4133:
        return "23"
    if vol <= 4349:
        return "24"
    if vol <= 4565:
        return "25"
    if vol <= 4877:
        return "26"
    if vol <= 5189:
        return "27"
    if vol <= 5236:
        return "28"
    return "29"


def get_json(session: requests.Session, url: str, params: dict | None = None) -> Any:
    last: requests.Response | None = None
    for attempt in range(20):
        r = session.get(url, params=params, headers=HEADERS, timeout=30)
        last = r
        if r.status_code == 429:
            wait = min(60.0, 5.0 + 2.5 * attempt)
            ra = r.headers.get("Retry-After")
            if ra and ra.isdigit():
                wait = max(wait, float(ra))
            time.sleep(wait)
            continue
        r.raise_for_status()
        return r.json()
    if last is not None and last.status_code == 429:
        raise RuntimeError(
            "Слишком много запросов"
        )
    if last is not None:
        last.raise_for_status()
    raise RuntimeError("get_json: нет ответа")


def _search_total(data: dict) -> int | None:
    t = data.get("total")
    if isinstance(t, int):
        return t
    inner = data.get("data")
    if isinstance(inner, dict):
        t2 = inner.get("total")
        if isinstance(t2, int):
            return t2
    return None


def fetch_search_page(
    session: requests.Session, query: str, page: int
) -> tuple[list[dict], int | None]:
    """Список товаров со страницы и total из ответа — для прогресс-бара."""
    params = {
        "appType": 1,
        "curr": "rub",
        "dest": DEST,
        "query": query,
        "page": page,
        "resultset": "catalog",
        "sort": "popular",
        "spp": 30,
    }
    urls = [
        "https://u-search.wb.ru/exactmatch/ru/common/v18/search",
        "https://search.wb.ru/exactmatch/ru/common/v5/search",
    ]
    last_err = None
    for url in urls:
        p = dict(params)
        if "v5" in url:
            p["suppressSpellcheck"] = "false"
        try:
            data = get_json(session, url, params=p)
        except Exception as e:
            last_err = e
            continue
        total = _search_total(data)
        if "products" in data:
            return data.get("products") or [], total
        if isinstance(data.get("data"), dict):
            return (data["data"].get("products") or []), total
    if last_err:
        raise last_err
    return [], None


def fetch_card_detail(session: requests.Session, nm: int) -> dict | None:
    url = "https://card.wb.ru/cards/v4/detail"
    params = {"appType": 1, "curr": "rub", "dest": DEST, "nm": nm}
    data = get_json(session, url, params=params)
    products = data.get("products") or []
    return products[0] if products else None


def fetch_card_json(session: requests.Session, nm: int) -> dict | None:
    vol, part = nm // 100_000, nm // 1000
    primary = basket_for_vol(vol)
    order = [primary] + [f"{i:02d}" for i in range(1, 30) if f"{i:02d}" != primary]

    for basket in order:
        url = (
            f"https://basket-{basket}.wbbasket.ru/"
            f"vol{vol}/part{part}/{nm}/info/ru/card.json"
        )
        try:
            r = session.get(url, headers=HEADERS, timeout=30)
        except requests.RequestException:
            time.sleep(REQUEST_PAUSE_SEC)
            continue
        if r.status_code == 404:
            continue
        if r.status_code == 429:
            time.sleep(1.5)
            continue
        if not r.ok:
            continue
        try:
            return r.json()
        except json.JSONDecodeError:
            return None
    return None


def price_from_card_product(p: dict) -> float | None:
    best: int | None = None
    for s in p.get("sizes") or []:
        price = (s.get("price") or {}).get("product")
        if isinstance(price, int):
            best = price if best is None else min(best, price)
    return (best / 100.0) if best is not None else None


def sizes_line_from_card(p: dict) -> str:
    parts: list[str] = []
    for s in p.get("sizes") or []:
        name = (s.get("name") or "").strip()
        if not name:
            name = str(s.get("origName") or "").strip()
        if name:
            parts.append(name)
    return ", ".join(parts)


def stock_total_from_card(p: dict) -> int:
    if isinstance(p.get("totalQuantity"), int):
        return int(p["totalQuantity"])
    total = 0
    for s in p.get("sizes") or []:
        for st in s.get("stocks") or []:
            q = st.get("qty")
            if isinstance(q, int):
                total += q
    return total


def image_urls(nm: int, count: int) -> str:
    if count <= 0:
        return ""
    vol, part = nm // 100_000, nm // 1000
    basket = basket_for_vol(vol)
    base = f"https://basket-{basket}.wbbasket.ru/vol{vol}/part{part}/{nm}/images/big"
    return ", ".join(f"{base}/{i}.webp" for i in range(1, count + 1))


def format_characteristics(grouped: Any) -> str:
    """Сохраняем структуру как JSON в одной ячейке."""
    if not grouped:
        return ""
    return json.dumps(grouped, ensure_ascii=False, indent=2)


def seller_url(supplier_id: int | None) -> str:
    if not supplier_id:
        return ""
    return f"https://www.wildberries.ru/seller/{supplier_id}"


def save_rows_xlsx(rows: list[dict[str, Any]], path: str, subpath: str) -> None:

    def made_in_russia(char_json):
        if char_json is None or (isinstance(char_json, float) and pd.isna(char_json)):
            return False
        if isinstance(char_json, str):
            s = char_json.strip()
            if not s:
                return False
            try:
                data = json.loads(s)
            except json.JSONDecodeError:
                return False
        elif isinstance(char_json, list):
            data = char_json
        else:
            return False
        for group in data:
            for opt in group.get("options") or []:
                if opt.get("name") == "Страна производства":
                    v = (opt.get("value") or "").lower()
                    return "россия" in v
        return False

    if not rows:
        return
    df = pd.DataFrame(rows)
    df.to_excel(path, index=False, engine="openpyxl")
    df.loc[
        (df["Рейтинг"] >= 4.5)&
        (df["Цена"] < 10**4)&
        (df["Характеристики (JSON)"].apply(made_in_russia))].to_excel(subpath, index=False, engine="openpyxl")


def main() -> None:
    session = requests.Session()
    rows: list[dict[str, Any]] = []
    page = 1
    api_total: int | None = None
    pbar: tqdm | None = None
    stop: str | None = None
    pending_exc: BaseException | None = None

    try:
        while True:
            if MAX_PAGES is not None and page > MAX_PAGES:
                break
            time.sleep(REQUEST_PAUSE_SEC)
            products, page_total = fetch_search_page(session, QUERY, page)
            if not products:
                break

            if api_total is None and page_total is not None:
                api_total = page_total
            cap = MAX_PAGES * 100 if MAX_PAGES is not None else None
            if pbar is None:
                bar_total: int | None = None
                if api_total is not None and cap is not None:
                    bar_total = min(api_total, cap)
                elif api_total is not None:
                    bar_total = api_total
                elif cap is not None:
                    bar_total = cap
                pbar = tqdm(
                    total=bar_total,
                    desc="Товары",
                    unit="шт",
                    dynamic_ncols=True,
                )

            for brief in products:
                nm = int(brief["id"])
                time.sleep(REQUEST_PAUSE_SEC)
                detail = fetch_card_detail(session, nm)
                if not detail:
                    pbar.update(1)
                    continue
                time.sleep(REQUEST_PAUSE_SEC)
                extra = fetch_card_json(session, nm)

                description = (extra or {}).get("description") or ""
                grouped = (extra or {}).get("grouped_options")
                pics = int(detail.get("pics") or 0)
                if pics <= 0 and extra:
                    pc = (extra.get("media") or {}).get("photo_count")
                    if isinstance(pc, int):
                        pics = pc

                price = price_from_card_product(detail)
                rows.append(
                    {
                        "Ссылка на товар": f"https://www.wildberries.ru/catalog/{nm}/detail.aspx",
                        "Артикул": nm,
                        "Название": detail.get("name", ""),
                        "Цена": price,
                        "Описание": description,
                        "Ссылки на изображения": image_urls(nm, pics),
                        "Характеристики (JSON)": format_characteristics(grouped),
                        "Название селлера": detail.get("supplier", ""),
                        "Ссылка на селлера": seller_url(detail.get("supplierId")),
                        "Размеры": sizes_line_from_card(detail),
                        "Остаток (шт.)": stock_total_from_card(detail),
                        "Рейтинг": detail.get("nmReviewRating", detail.get("reviewRating")),
                        "Количество отзывов": detail.get(
                            "nmFeedbacks", detail.get("feedbacks")
                        ),
                    }
                )
                pbar.set_postfix_str(f"стр.{page} | в файл: {len(rows)}", refresh=False)
                pbar.update(1)

                if CHECKPOINT_EVERY and len(rows) % CHECKPOINT_EVERY == 0:
                    try:
                        save_rows_xlsx(rows, OUTPUT_FILE, OUTPUT_FILE_SUB)
                    except OSError as e:
                        tqdm.write(f"Чекпоинт не записан: {e}")

            if len(products) < 100:
                break
            page += 1
    except KeyboardInterrupt:
        stop = "interrupt"
    except BaseException as e:
        stop = "error"
        pending_exc = e
    finally:
        if pbar is not None:
            pbar.close()
        if rows:
            try:
                save_rows_xlsx(rows, OUTPUT_FILE, OUTPUT_FILE_SUB)
            except OSError as e:
                print(f"Не удалось сохранить файл: {e}", file=sys.stderr)

    if stop == "interrupt":
        print(f"Остановлено (Ctrl+C). Сохранено строк: {len(rows)}")
    elif stop == "error":
        print(
            f"Сбой при запросе. Сохранено строк: {len(rows)}",
            file=sys.stderr,
        )
        if pending_exc is not None:
            raise pending_exc
    elif rows:
        print(f"Готово: {len(rows)} строк")
    else:
        print("Нет строк для сохранения.")

if __name__ == "__main__":
    # Пример: python wb_search_to_xlsx.py 3  — только первые 3 страницы поиска
    if len(sys.argv) > 1:
        MAX_PAGES = int(sys.argv[1])
    main()
