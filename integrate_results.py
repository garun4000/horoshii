#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Скрипт №2: integrate_results
Часть 1 — Загрузка данных
Берёт article_map.csv + вспомогательные файлы и готовит DataFrame для дальнейшей интеграции.
"""

import os
import pandas as pd
import requests
from bs4 import BeautifulSoup
import csv, re, time
import chardet

ARTICLE_MAP_FILE = "article_map.csv"
usd_to_rub = 2.91
REQUEST_TIMEOUT = 20
REQUEST_DELAY = 2

# --- функции для загрузки ---
def load_article_map(file_path):
    if not os.path.exists(file_path):
        print(f"[WARN] Файл {file_path} не найден")
        return pd.DataFrame(columns=[
            "Мой артикул","Наименование из файла",
            "Артикул с сайта","Наименование с сайта",
            "Ссылка","Цена"
        ])
    df = pd.read_csv(file_path, encoding="utf-8-sig")
    print(f"[INFO] Загружено {len(df)} строк из {file_path}")
    return df

def load_csv_auto(file_path):
    with open(file_path, "rb") as f:
        rawdata = f.read(10000)
        encoding = chardet.detect(rawdata)["encoding"]
    with open(file_path, "r", encoding=encoding, errors="ignore") as f:
        sample = f.read(2048)
        try:
            sep = csv.Sniffer().sniff(sample).delimiter
        except Exception:
            sep = ";"
    print(f"[INFO] Определена кодировка: {encoding}, разделитель: '{sep}'")
    return pd.read_csv(file_path, sep=sep, encoding=encoding)

def normalize_art(s: str) -> str:
    s = str(s).strip().upper()
    s = re.sub(r"[^A-ZА-Я0-9]", "", s)
    return s.lstrip("0") or "0"

# --- загрузка исходных файлов ---
def load_all_sources():
    # article_map.csv
    df_article_map = load_article_map(ARTICLE_MAP_FILE)

    # nahodu.by.csv
    df_prices = load_csv_auto("nahodu.by.csv")
    df_prices.rename(columns={
        df_prices.columns[0]: "Артикул",
        df_prices.columns[1]: "Категория",
        df_prices.columns[2]: "Название",
        df_prices.columns[3]: "Цена_из_csv",
        df_prices.columns[4]: "URL_псевдоним"
    }, inplace=True)

    # second.xls
    df_xls = pd.read_excel("second.xls")
    if "Наименование" in df_xls.columns:
        df_xls.rename(columns={"Наименование": "Название"}, inplace=True)

    # third.xls
    try:
        xls = pd.ExcelFile("third.xls")
        frames = []
        for sheet in xls.sheet_names:
            df_tmp = pd.read_excel(xls, sheet_name=sheet)
            if df_tmp.empty:
                continue
            art_col = df_tmp.columns[0]
            name_col = "Наименование" if "Наименование" in df_tmp.columns else None
            price_cols = [c for c in df_tmp.columns if "цен" in str(c).lower()]
            price_col = price_cols[0] if price_cols else None
            qty_col = df_tmp.columns[8] if df_tmp.shape[1] >= 9 else None
            group_col = df_tmp.columns[3] if df_tmp.shape[1] >= 4 else None
            price1_col = df_tmp.columns[5] if df_tmp.shape[1] >= 6 else None

            cols_to_take = [art_col]
            if name_col: cols_to_take.append(name_col)
            if price_col: cols_to_take.append(price_col)
            if qty_col: cols_to_take.append(qty_col)
            if group_col: cols_to_take.append(group_col)
            if price1_col: cols_to_take.append(price1_col)

            df_take = df_tmp[cols_to_take].copy()
            rename_map = {art_col: "Артикул"}
            if name_col: rename_map[name_col] = "Наименование"
            if price_col: rename_map[price_col] = "Цена_из_third"
            if qty_col: rename_map[qty_col] = "остаток"
            if group_col: rename_map[group_col] = "Группа"
            if price1_col: rename_map[price1_col] = "Цена1"
            df_take.rename(columns=rename_map, inplace=True)
            frames.append(df_take)

        df_third = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(
            columns=["Артикул","Наименование","Цена_из_third","Цена1","остаток","Группа"]
        )
        print(f"[INFO] Собрано {len(df_third)} строк из {len(frames)} листов third.xls")
    except FileNotFoundError:
        print("[WARN] third.xls не найден, создаём пустой DataFrame")
        df_third = pd.DataFrame(columns=["Артикул","Наименование","Цена_из_third","Цена1","остаток","Группа"])

    # magazin.xlsm
    xls_mag = pd.ExcelFile("magazin.xlsm")
    frames_mag = []
    for sheet in xls_mag.sheet_names:
        df_tmp = pd.read_excel(xls_mag, sheet_name=sheet)
        if df_tmp.empty or len(df_tmp.columns) < 9:
            continue
        art_col = df_tmp.columns[0]
        price_col = df_tmp.columns[8]
        df_take = df_tmp[[art_col, price_col]].copy()
        df_take.rename(columns={art_col: "Артикул", price_col: "Цена_из_magazin"}, inplace=True)
        frames_mag.append(df_take)
    df_magazin = pd.concat(frames_mag, ignore_index=True) if frames_mag else pd.DataFrame(columns=["Артикул","Цена_из_magazin"])
    print(f"[INFO] Собрано {len(df_magazin)} строк из {len(frames_mag)} листов magazin.xlsm")

    # нормализация артикулов
    for df in [df_prices, df_xls, df_third, df_magazin]:
        if "Артикул" in df.columns:
            df["Артикул"] = df["Артикул"].apply(normalize_art)

    return df_article_map, df_prices, df_xls, df_third, df_magazin


# --- функции расчётов ---
def base_factor_series(price: pd.Series) -> pd.Series:
    base = pd.Series(0.0, index=price.index)
    base = base.mask(price <= 0.099, 1.5)
    base = base.mask((price > 0.099) & (price <= 0.99), 0.7)
    base = base.mask((price > 0.99) & (price <= 30), 0.5)
    base = base.mask(price > 30, 0.3)
    return base

def stock_uplift_series(stock: pd.Series) -> pd.Series:
    uplift = pd.Series(0.0, index=stock.index)
    uplift = uplift.mask(stock <= 3, 0.3)
    uplift = uplift.mask((stock > 3) & (stock <= 5), 0.2)
    uplift = uplift.mask((stock > 5) & (stock <= 10), 0.1)
    return uplift

def get_price_from_site(article: str) -> float | None:
    url = f"https://www.nahodu.by/s_cart.php?cat=all&search={article}&page=1"
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0 Safari/537.36"
        ),
        "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": "https://www.nahodu.by/"
    }
    try:
        resp = requests.get(url, headers=headers, timeout=REQUEST_TIMEOUT)
    except Exception as e:
        print(f"[WARN] Ошибка запроса для {article}: {e}")
        return None
    
    if resp.status_code != 200:
        print(f"[DEBUG] Ошибка {resp.status_code} для артикула {article}")
        return None
    
    soup = BeautifulSoup(resp.text, "html.parser")
    price_tag = soup.find("span", class_="price")
    if price_tag:
        text = price_tag.get_text(strip=True).replace(",", ".")
        try:
            price = float(text.split()[0])
            print(f"[INFO] Цена по сайту найдена для {article}: {price}")
            return price
        except Exception:
            print(f"[WARN] Не удалось преобразовать цену для {article}: {text}")
            return None
    
    print(f"[WARN] Цена не найдена на сайте для {article}")
    return None


def get_price(article: str):
    price = get_price_from_site(article)
    time.sleep(REQUEST_DELAY)
    return price if price is not None else None


# --- объединение ---
def calculate_and_merge(df_article_map, df_prices, df_xls, df_third, df_magazin, usd_to_rub=2.91):
    # подготовка числовых колонок
    df_prices["Цена_из_csv"] = pd.to_numeric(df_prices["Цена_из_csv"].astype(str).str.replace(",", "."), errors="coerce")
    df_magazin["Цена_из_magazin"] = pd.to_numeric(df_magazin["Цена_из_magazin"].astype(str).str.replace(",", "."), errors="coerce")
    df_magazin = df_magazin.drop_duplicates(subset=["Артикул"], keep="first")

    # добавляем остаток
    df_xls = df_xls.merge(df_third[["Артикул","остаток"]], on="Артикул", how="left")

    # расчёт коэффициентов
    price = pd.to_numeric(df_xls["Цена"], errors="coerce")
    stock = pd.to_numeric(df_xls["остаток"], errors="coerce")
    base = base_factor_series(price)
    uplift = stock_uplift_series(stock)
    factor = base.add(uplift, fill_value=0.0)
    factor = factor.mask(price > 100, factor.clip(upper=0.5))
    df_xls["Factor"] = (factor * 100).clip(upper=100.0)

    # объединение всех источников
    df_result = (
        df_xls
        .merge(df_prices[["Артикул","Цена_из_csv","URL_псевдоним"]], on="Артикул", how="left")
        .merge(df_third[["Артикул","Цена_из_third","Группа"]], on="Артикул", how="left")
        .merge(df_magazin[["Артикул","Цена_из_magazin"]], on="Артикул", how="left")
    )

    # добавляем названия
    if "Название" not in df_result.columns and "Название" in df_xls.columns:
        df_result = df_result.merge(df_xls[["Артикул","Название"]], on="Артикул", how="left")

    # добавляем цены из article_map.csv
    if not df_article_map.empty and "Мой артикул" in df_article_map.columns:
        df_article_map.rename(columns={"Мой артикул": "Артикул","Цена": "Цена_mnogotehniki"}, inplace=True)
        df_result = df_result.merge(df_article_map[["Артикул","Цена_mnogotehniki"]], on="Артикул", how="left")

    # парсинг цен с сайта nahodu.by (по артикулу)
    df_result["Цена_из_сайта"] = df_result["Артикул"].apply(get_price)

    # числовые преобразования
    for col in ["Цена","Закупка","Цена_из_сайта","Цена_из_magazin","Factor","остаток"]:
        if col in df_result.columns:
            df_result[col] = pd.to_numeric(df_result[col].astype(str).str.replace(",", "."), errors="coerce")

    # переименования и расчёты
    df_result.rename(columns={"Цена_из_third": "Закупка"}, inplace=True)
    df_result["Цена_в_рублях_без_наценки"] = (df_result["Закупка"] * usd_to_rub).round(2)
    df_result["Цена_рубли"] = (df_result["Цена"] * usd_to_rub * (1 + df_result["Factor"]/100)).round(2)
    fixed_markup = 1.7
    df_result["Цена_рубли_70%"] = (df_result["Цена"] * usd_to_rub * fixed_markup).round(2)

    # разница % между сайтом и магазином
    site_num = pd.to_numeric(df_result["Цена_из_сайта"], errors="coerce")
    mag_num  = pd.to_numeric(df_result["Цена_из_magazin"], errors="coerce")
    df_result["Разница_%"] = ((site_num - mag_num) / mag_num * 100).round(1)
    df_result.loc[mag_num.isna() | (mag_num == 0), "Разница_%"] = None

    # маржа
    price_num = pd.to_numeric(df_result.get("Цена"), errors="coerce") if "Цена" in df_result.columns else pd.Series([], dtype=float)
    cost_num  = pd.to_numeric(df_result.get("Закупка"), errors="coerce") if "Закупка" in df_result.columns else pd.Series([], dtype=float)
    df_result["Маржа"] = (price_num - cost_num).round(2)
    df_result.loc[price_num.isna() | cost_num.isna(), "Маржа"] = None

    # сортировка и очистка
    df_result.sort_values(by=["Группа","Артикул"], inplace=True)
    df_result.drop(columns=["Группа"], inplace=True, errors="ignore")
    df_result = df_result.where(pd.notnull(df_result), None)

    return df_result


import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Border, Side

def save_to_excel(df_result, usd_to_rub=2.91):
    # параметры
    params_df = pd.DataFrame({
        "Параметр": [
            "Курс USD→RUB",
            "Базовый коэффициент по цене",
            "Надбавка по остатку",
            "Фиксированный процент"
        ],
        "Значение": [
            usd_to_rub,
            "см. функцию base_factor_series",
            "см. функцию stock_uplift_series",
            1.7
        ]
    })

    # финальные колонки
    final_cols = ["Артикул","Название"]
    if "Ед. изм." in df_result.columns:
        final_cols.append("Ед. изм.")
    if "Цена" in df_result.columns:
        final_cols.append("Цена")

    final_cols += [
        "Цена_в_рублях_без_наценки",
        "Закупка",
        "остаток",
        "Цена_рубли_70%",
        "Factor",
        "Цена_рубли",
        "Цена_из_сайта",
        "Цена_из_magazin",
        "Разница_%",
        "Маржа",
        "озон",
        "многотехники",
        "Цена_mnogotehniki"
    ]
    final_cols = [c for c in final_cols if c in df_result.columns]

    # дополнительные расчёты
    df_result["Закупка_руб_от_Цена"] = (pd.to_numeric(df_result["Цена"], errors="coerce") * usd_to_rub).round(2)
    df_result["Заработок_magazin"] = (pd.to_numeric(df_result["Цена_из_magazin"], errors="coerce") - df_result["Закупка_руб_от_Цена"]).round(2)
    df_result["Заработок_сайт"]    = (pd.to_numeric(df_result["Цена_из_сайта"],  errors="coerce") - df_result["Закупка_руб_от_Цена"]).round(2)
    df_result["Заработок_factor"]  = (pd.to_numeric(df_result["Цена_рубли"],      errors="coerce") - df_result["Закупка_руб_от_Цена"]).round(2)
    df_result["Заработок_70%"]     = (pd.to_numeric(df_result["Цена_рубли_70%"],  errors="coerce") - df_result["Закупка_руб_от_Цена"]).round(2)

    # имя файла
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = f"nacenka_{timestamp}.xlsx"

    # запись в Excel
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        params_df.to_excel(writer, sheet_name="Данные", index=False, startrow=0)
        df_result[final_cols].to_excel(writer, sheet_name="Данные", index=False, startrow=len(params_df)+2)

        df_result[[
            "Артикул","Название",
            "Цена","Закупка_руб_от_Цена",
            "Цена_из_magazin","Цена_из_сайта","Цена_рубли","Цена_рубли_70%",
            "Заработок_magazin","Заработок_сайт","Заработок_factor","Заработок_70%"
        ]].rename(columns={"Закупка_руб_от_Цена": "Закупка"}) \
          .to_excel(writer, sheet_name="Итоги", index=False)

    # оформление границ
    wb = load_workbook(output_file)
    ws = wb["Данные"]
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
    wb.save(output_file)

    print(f"[INFO] Результат сохранён в {output_file} (2 листа)")
if __name__ == "__main__":
    # 1. Загружаем все источники
    df_article_map, df_prices, df_xls, df_third, df_magazin = load_all_sources()

    # 2. Считаем и объединяем
    df_result = calculate_and_merge(df_article_map, df_prices, df_xls, df_third, df_magazin)

    # 3. Сохраняем в Excel
    save_to_excel(df_result)
