#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Парсер для mnogotehniki.by
- Запрос = первое слово минус одну букву
- Собирает товары из .search-page (только <a> с <b> и соседним .text)
- Тянет цену и артикул из карточки
- result_*.xlsx: первый и последний товар (с учётом фильтра по слову в кавычках)
- all_results_*.csv: все найденные товары (Название, Ссылка, Цена, Артикул)
- article_map_*.csv: сопоставление (Мой артикул, Наименование из файла, Артикул с сайта, Наименование с сайта, Ссылка, Цена)
- В консоли: только прогресс в процентах
- Логи: только в файл parser_log_*.txt
"""

import os
import pandas as pd
import requests
from bs4 import BeautifulSoup
from datetime import datetime
from urllib.parse import urljoin, urlparse, urlunparse, unquote
import logging, re

# --- Настройки ---
INPUT_FILE = 'second.xls'
OUTPUT_FILE = f'result_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
ALL_FILE = f'all_results_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv'
MAP_FILE = f'article_map_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv'
LOG_FILE = f'parser_log_{datetime.now().strftime("%Y%m%d_%H%M%S")}.txt'

SEARCH_URL = "https://mnogotehniki.by/search/?q={query}&how=r"
BASE = "https://mnogotehniki.by"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
TIMEOUT = 10
MAX_CANDIDATES = 50

# --- Логирование (только файл) ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s %(levelname)s: %(message)s',
    handlers=[logging.FileHandler(LOG_FILE, encoding='utf-8')]
)
log = logging.getLogger(__name__)

# --- Генерация запроса ---
def gen_query(original: str):
    words = str(original).strip().split()
    if not words:
        return ""
    first = words[0]
    return first[:-1] if len(first) > 1 else first

# --- Нормализация URL ---
def normalize_url(href: str):
    abs_url = urljoin(BASE, href)
    p = urlparse(abs_url)
    clean = urlunparse((p.scheme, p.netloc, p.path, '', '', ''))
    return unquote(clean)

# --- Карточка: цена и артикул ---
def fetch_card_info(url: str):
    try:
        resp = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
        if resp.status_code != 200:
            return "Не найдено", "Не найдено"
        soup = BeautifulSoup(resp.text, "html.parser")

        price = "Не найдено"
        tag = soup.find("span", class_="price__new-val")
        if tag:
            if tag.get_text(strip=True):
                price = tag.get_text(strip=True)
            else:
                price = "Не найдено"
        else:
            price = "Не найдено"
        meta_price = soup.find("meta", itemprop="price")
        if price == "Не найдено" and meta_price and meta_price.get("content"):
            price = meta_price.get("content").strip()

        article = "Не найдено"
        art_tag = soup.select_one("span.article span.js-replace-article")
        if art_tag:
            article = art_tag.get_text(strip=True)

        return price, article
    except Exception as e:
        log.info(f"Ошибка карточки {url}: {e}")
        return "Не найдено", "Не найдено"
# --- Поиск: только товары в .search-page ---
def parse_search_results(query: str, max_count=MAX_CANDIDATES):
    url = SEARCH_URL.format(query=requests.utils.quote(query))
    resp = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
    if resp.status_code != 200:
        log.info(f"Статус поиска {resp.status_code} для {url}")
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    container = soup.select_one(".search-page")
    if not container:
        log.info("Блок .search-page не найден")
        return []

    results = []
    anchors = container.find_all("a", href=True)

    for a in anchors:
        href = a["href"]
        if not href.startswith("/category/"):
            continue
        if not a.find("b"):
            continue
        desc_block = a.find_next_sibling("div", class_="text")
        if not desc_block:
            continue

        name = a.get_text(" ", strip=True)
        norm_url = normalize_url(href)
        price, article = fetch_card_info(norm_url)

        results.append({
            "name": name,
            "url": norm_url,
            "price": price,
            "article": article
        })

        log.info(f"{name} | {norm_url} | {price} | {article}")

        if len(results) >= max_count:
            break

    return results

# --- Чтение Excel ---
def read_excel_data(file_path):
    try:
        try:
            df = pd.read_excel(file_path, engine='xlrd')
        except:
            df = pd.read_excel(file_path, engine='openpyxl')
        if 'Наименование' not in df.columns:
            raise ValueError("Нет колонки 'Наименование'")
        if 'Артикул' not in df.columns:
            df['Артикул'] = ''
        if 'Цена' not in df.columns:
            df['Цена'] = ''
        return df
    except Exception as e:
        log.info(f"Ошибка при чтении файла: {e}")
        return None

# --- Запись результатов ---
def write_results(input_data, xlsx_file, all_file, map_file):
    rows = []
    all_rows = []
    map_rows = []
    total = len(input_data)

    for idx, row in enumerate(input_data.itertuples(), start=1):
        orig_name = str(getattr(row, 'Наименование', '')).strip()
        orig_article = str(getattr(row, 'Артикул', '')).strip()
        price_in = getattr(row, 'Цена', '')
        query = gen_query(orig_name)

        # извлекаем слово в кавычках
        match = re.findall(r'"([^"]+)"', orig_name)
        extra_filter = match[0] if match else None

        candidates = parse_search_results(query, max_count=MAX_CANDIDATES)

        # CSV: все товары
        for cand in candidates:
            all_rows.append({
                'Название': cand['name'],
                'Ссылка': cand['url'],
                'Цена': cand['price'],
                'Артикул': cand['article']
            })

        # CSV сопоставления
        for cand in candidates:
            map_rows.append({
                'Мой артикул': orig_article,
                'Наименование из файла': orig_name,
                'Артикул с сайта': cand['article'],
                'Наименование с сайта': cand['name'],
                'Ссылка': cand['url'],
                'Цена': cand['price']
            })

        # фильтрация по слову в кавычках для Excel
        filtered_candidates = candidates
        if extra_filter:
            filtered_candidates = [c for c in candidates if extra_filter.lower() in c['name'].lower()]
            if not filtered_candidates:
                filtered_candidates = candidates
            log.info(f'Фильтр по слову "{extra_filter}" применён')

        var1 = filtered_candidates[0] if len(filtered_candidates) >= 1 else {"name":"Не найдено","url":"Не найдено","price":"Не найдено","article":"Не найдено"}
        var2 = filtered_candidates[-1] if len(filtered_candidates) >= 2 else {"name":"Не найдено","url":"Не найдено","price":"Не найдено","article":"Не найдено"}

        rows.append({
            'Наименование из файла': orig_name,
            'Цена из файла': price_in,
            'Запрос': query,
            'Вариант 1 с сайта': var1['name'],
            'Ссылка варианта 1': var1['url'],
            'Цена варианта 1': var1['price'],
            'Артикул варианта 1': var1['article'],
            'Вариант 2 с сайта': var2['name'],
            'Ссылка варианта 2': var2['url'],
            'Цена варианта 2': var2['price'],
            'Артикул варианта 2': var2['article']
        })

        # прогресс только в процентах
        percent = int((idx / total) * 100)
        print(f"Обработано {percent}% ({idx}/{total})")

    # основной Excel
    pd.DataFrame(rows).to_excel(xlsx_file, index=False, engine='openpyxl')
    log.info(f"XLSX: {xlsx_file}")

    # все товары
    pd.DataFrame(all_rows).to_csv(all_file, index=False, encoding='utf-8-sig')
    log.info(f"ALL CSV: {all_file}")

    # сопоставление артикулов
    # Проверка существования файла перед записью
    file_exists = os.path.exists(map_file)
    pd.DataFrame(map_rows).to_csv(
    map_file,
    mode='a',              # дописываем, а не перезаписываем
    header=not file_exists,  # заголовки только если файл новый
    index=False,
    encoding='utf-8-sig'
)
    log.info(f"MAP CSV: {map_file}")

def main():
    df = read_excel_data(INPUT_FILE)
    if df is None:
        return
    write_results(df, OUTPUT_FILE, ALL_FILE, MAP_FILE)

if __name__ == '__main__':
    main()
