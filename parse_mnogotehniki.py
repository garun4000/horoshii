#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Асинхронный скрипт parse_mnogotehniki
Парсит сайт mnogotehniki.by и сохраняет два файла:
1) article_map_YYYYMMDD.csv — полный результат (все кандидаты)
2) article_map_ranked_YYYYMMDD.csv — ранжированный результат (топ‑3 кандидата по сходству названий)
"""

import pandas as pd
import aiohttp
import asyncio
from bs4 import BeautifulSoup
from datetime import datetime
from urllib.parse import urljoin, urlparse, urlunparse, unquote, quote_plus
import logging
from difflib import SequenceMatcher
from tqdm.asyncio import tqdm

# --- Настройки ---
INPUT_FILE = 'second.xls'
SEARCH_URL = "https://mnogotehniki.by/search/?q={query}&how=r"
BASE = "https://mnogotehniki.by"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
TIMEOUT = 10
MAX_CANDIDATES = 120  # ЯВНО увеличиваем лимит результатов
SIMILARITY_THRESHOLD = 0.4
CONCURRENCY = 8

logging.basicConfig(level=logging.CRITICAL, handlers=[])
log = logging.getLogger(__name__)
_sema = asyncio.Semaphore(CONCURRENCY)

# --- Вспомогательные функции ---
def gen_query(original: str):
    # Сохранено намеренное подрезание первого слова
    words = str(original).strip().split()
    if words and len(words[0]) > 1:
        if len(words[0]) < 5:
            return words[0]
        else:
            return words[0][:-1]
    else:
        return words[0] if words else ""

def build_query(name: str) -> str:
    """
    Формирует поисковый запрос:
    - Первое слово: если длина > 4 → подрезаем на одну букву
    - Если после подрезания длина = 4 и есть второе слово → добавляем его
    - Второе слово: очищаем от кавычек, точек, дефисов, скобок
      и если длина > 6 → подрезаем на одну букву
    - fallback: старая логика gen_query
    """
    words = name.strip().split()
    if not words:
        return ""

    # обработка первого слова
    first = words[0]
    if len(first) > 4:
        first = first[:-1]

    # если после подрезания длина = 4 и есть второе слово
    if len(first) == 4 and len(words) > 1:
        second = words[1]
        # чистим лишние символы
        for ch in ['"', "'", '.', '-', '(', ')']:
            second = second.replace(ch, "")
        # подрезаем если длинное
        if len(second) > 6:
            second = second[:-1]
        return f"{first} {second}"

    # fallback на старую логику
    return gen_query(name)



def normalize_url(href: str):
    abs_url = urljoin(BASE, href)
    p = urlparse(abs_url)
    clean = urlunparse((p.scheme, p.netloc, p.path, '', '', ''))
    return unquote(clean)

async def fetch(session, url):
    try:
        async with _sema:
            async with session.get(url, headers=HEADERS, timeout=TIMEOUT) as resp:
                if resp.status != 200:
                    return None
                return await resp.text()
    except Exception as e:
        log.info(f"Ошибка запроса {url}: {e}")
        return None

async def fetch_card_info(session, url: str):
    html = await fetch(session, url)
    if not html:
        return "Не найдено", "Не найдено"
    soup = BeautifulSoup(html, "html.parser")

    price_tag = soup.find("span", class_="price__new-val")
    price = price_tag.get_text(strip=True) if price_tag else "Не найдено"
    meta_price = soup.find("meta", itemprop="price")
    if price == "Не найдено" and meta_price and meta_price.get("content"):
        price = meta_price.get("content").strip()

    art_tag = soup.select_one("span.article span.js-replace-article")
    article = art_tag.get_text(strip=True) if art_tag else "Не найдено"
    return price, article

async def parse_search_results(session, query: str, max_count: int):
    # Кодируем запрос и собираем несколько страниц результата
    q = quote_plus(query)
    results = []
    tasks = []

    # Пагинация: пытаемся пройти до 10 страниц или пока не достигнем max_count
    page = 1
    while len(results) < max_count and page <= 10:
        url = f"{SEARCH_URL.format(query=q)}&PAGEN_1={page}"
        html = await fetch(session, url)
        if not html:
            break

        soup = BeautifulSoup(html, "html.parser")
        container = soup.select_one(".search-page")
        if not container:
            break

        anchors = container.find_all("a", href=True)
        page_had_items = False
        for a in anchors:
            href = a["href"]
            if not href.startswith("/category/") or not a.find("b"):
                continue
            page_had_items = True
            name = a.get_text(" ", strip=True)
            norm_url = normalize_url(href)
            tasks.append(fetch_card_info(session, norm_url))
            results.append({"name": name, "url": norm_url})
            if len(results) >= max_count:
                break

        # Если на странице нет подходящих карточек — выходим из пагинации
        if not page_had_items:
            break

        page += 1

    if not tasks:
        return []

    infos = await asyncio.gather(*tasks)
    for i, (price, article) in enumerate(infos):
        results[i]["price"] = price
        results[i]["article"] = article

    return results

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

# --- Ранжирование ---
def similarity(a: str, b: str) -> float:
    return SequenceMatcher(None, a, b).ratio()

def rank_candidates_by_name(orig_name: str, candidates: list):
    ranked = []
    for cand in candidates:
        score = similarity(orig_name, cand['name'])
        ranked.append((score, cand))
    ranked.sort(key=lambda x: x[0], reverse=True)
    return ranked

# --- Запись результатов ---
async def write_results(input_data, output_file, ranked_file):
    map_rows = []
    ranked_rows = []
    async with aiohttp.ClientSession() as session:
        for row in tqdm(input_data.itertuples(), total=len(input_data), desc="Обработка строк"):
            orig_name = str(getattr(row, 'Наименование', '')).strip()
            orig_article = str(getattr(row, 'Артикул', '')).strip()
            if not orig_article:
                continue

            words = orig_name.split()

            # Поиск по подрезанному первому слову (лимит передаём ЯВНО)
            first_query = build_query(orig_name)
            candidates = await parse_search_results(session, first_query, max_count=MAX_CANDIDATES)


            # Если пусто — пробуем первые два слова (без подрезания), тоже с ЯВНЫМ лимитом
            if not candidates and len(words) > 1:
                two_words = f"{words[0]} {words[1]}"
                candidates = await parse_search_results(session, two_words, max_count=MAX_CANDIDATES)

            # Полный файл
            for cand in candidates:
                map_rows.append({
                    'Мой артикул': orig_article,
                    'Наименование из файла': orig_name,
                    'Артикул с сайта': cand.get('article', 'Не найдено'),
                    'Наименование с сайта': cand.get('name', ''),
                    'Ссылка': cand.get('url', ''),
                    'Цена': cand.get('price', 'Не найдено')
                })

            # Ранжированный файл (топ‑3)
            if candidates:
                ranked = rank_candidates_by_name(orig_name, candidates)
                # Лог: предупреждение, если «схожие» кандидаты появляются после 50 первых
                if len(candidates) > 50 and any(idx >= 50 for idx, (s, _) in enumerate(ranked) if s >= SIMILARITY_THRESHOLD):
                    print(f"[WARN] '{orig_name}': лучший кандидат по сходству находится дальше 50-го результата. Рассмотрите увеличение лимита/фильтров.")

                for score, cand in ranked[:3]:
                    if score >= SIMILARITY_THRESHOLD:
                        ranked_rows.append({
                            'Мой артикул': orig_article,
                            'Наименование из файла': orig_name,
                            'Артикул с сайта': cand['article'],
                            'Наименование с сайта': cand['name'],
                            'Ссылка': cand['url'],
                            'Цена': cand['price'],
                            'Сходство': round(score, 3)
                        })

    pd.DataFrame(map_rows).to_csv(output_file, index=False, encoding='utf-8-sig', sep=';')
    pd.DataFrame(ranked_rows).to_csv(ranked_file, index=False, encoding='utf-8-sig', sep=';')
    print(f"[INFO] Сохранено {len(map_rows)} строк в {output_file}")
    print(f"[INFO] Сохранено {len(ranked_rows)} строк в {ranked_file} (топ‑3 кандидата, коэффициент > {SIMILARITY_THRESHOLD})")

# --- Основной запуск ---
def main():
    df = read_excel_data(INPUT_FILE)
    if df is None:
        print("[ERROR] Не удалось загрузить данные из input файла")
        return
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = f"article_map_{timestamp}.csv"
    ranked_file = f"article_map_ranked_{timestamp}.csv"
    asyncio.run(write_results(df, output_file, ranked_file))

if __name__ == '__main__':
    main()
