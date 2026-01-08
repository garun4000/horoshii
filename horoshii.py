# --- 1. Инициализация ---

import time, re, requests, pandas as pd, os
from datetime import datetime
from bs4 import BeautifulSoup
import chardet

# --- настройки ---
usd_to_rub = 2.91       # курс доллара
fixed_markup = 1.7      # 70% наценка
REQUEST_TIMEOUT = 20    # таймаут запроса к сайту
REQUEST_DELAY = 2       # пауза между запросами

# --- базовый коэффициент по цене ---
def base_factor_series(price: pd.Series) -> pd.Series:
    base = pd.Series(0.0, index=price.index)
    base = base.mask(price <= 0.099, 1.5)
    base = base.mask((price > 0.099) & (price <= 0.99), 0.7)
    base = base.mask((price > 0.99) & (price <= 30), 0.5)
    base = base.mask(price > 30, 0.3)
    return base

# --- надбавка по остатку ---
def stock_uplift_series(stock: pd.Series) -> pd.Series:
    uplift = pd.Series(0.0, index=stock.index)
    uplift = uplift.mask(stock <= 3, 0.3)
    uplift = uplift.mask((stock > 3) & (stock <= 5), 0.2)
    uplift = uplift.mask((stock > 5) & (stock <= 10), 0.1)
    return uplift

ARTICLE_MAP_FILE = "article_map.csv"

# --- словарь синонимов ---
SYNONYMS = {
    "Артикул": ["Мой артикул", "код", "ID", "№"],
    "Наименование": ["Название", "Наименование товара", "именовани"],
    "Цена": ["Стоимость", "Цена товара", "цена"],
    "Цена1": ["Цена1", "Цена 1", "цена1"],
    "остаток": ["Количество", "Остаток"],
    "Группа": ["Группа", "Категория"]
}

# --- функции загрузки ---
def load_csv_auto(path: str) -> pd.DataFrame:
    try:
        with open(path, "rb") as f:
            raw = f.read(10000)
            enc = chardet.detect(raw)["encoding"] or "utf-8"
        for sep in [",", ";", "\t", "|"]:
            try:
                df = pd.read_csv(path, sep=sep, encoding=enc)
                if df.shape[1] > 1:
                    print(f"[INFO] Загружен {path} (кодировка={enc}, разделитель='{sep}')")
                    return df
            except Exception:
                continue
        df = pd.read_csv(path, encoding=enc)
        print(f"[INFO] Загружен {path} (кодировка={enc}, разделитель=по умолчанию)")
        return df
    except FileNotFoundError:
        print(f"[WARN] Файл {path} не найден")
        return pd.DataFrame()

def load_article_map(path: str) -> pd.DataFrame:
    if not os.path.exists(path):
        print(f"[WARN] Файл {path} не найден")
        return pd.DataFrame()
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        df = load_csv_auto(path)
        print(f"[INFO] Загружен {path} как CSV")
        return df
    elif ext in [".xls", ".xlsx", ".xlsm"]:
        df = pd.read_excel(path)
        print(f"[INFO] Загружен {path} как Excel")
        return df
    else:
        print(f"[WARN] Неподдерживаемый формат {ext} для {path}")
        return pd.DataFrame()

_seen_warns = set()
def safe_get(df: pd.DataFrame, col_name: str, col_index: int, synonyms: dict = SYNONYMS) -> str:
    def warn(msg):
        if msg not in _seen_warns:
            print(msg); _seen_warns.add(msg)
    if col_name in df.columns: return col_name
    if synonyms and col_name in synonyms:
        for alt in synonyms[col_name]:
            if alt in df.columns:
                warn(f"[WARN] Используем синоним '{alt}' вместо '{col_name}'")
                return alt
    if col_index < len(df.columns):
        candidate = df.columns[col_index]
        warn(f"[WARN] Колонка '{col_name}' не найдена, используем индекс {col_index} -> '{candidate}'")
        return candidate
    warn(f"[WARN] Колонка '{col_name}' не найдена, возвращаем как есть")
    return col_name

def drop_unnamed_and_index(df: pd.DataFrame) -> pd.DataFrame:
    return df.loc[:, ~df.columns.astype(str).str.match(r"^Unnamed")]

def normalize_art(value: str) -> str:
    if pd.isna(value): return None
    return str(value).strip().upper()

# --- парсинг цены с сайта ---
def get_price_from_site(article: str) -> float | None:
    url = f"https://www.nahodu.by/s_cart.php?cat=all&search={article}&page=1"
    headers = {"User-Agent": "Mozilla/5.0", "Accept-Language": "ru-RU,ru;q=0.9"}
    try:
        resp = requests.get(url, headers=headers, timeout=REQUEST_TIMEOUT)
    except Exception as e:
        print(f"[WARN] Ошибка запроса для {article}: {e}"); return None
    if resp.status_code != 200:
        print(f"[DEBUG] Ошибка {resp.status_code} для артикула {article}"); return None
    soup = BeautifulSoup(resp.text, "html.parser")
    price_tag = soup.find("span", class_="price")
    if price_tag:
        text = price_tag.get_text(strip=True).replace(",", ".")
        try:
            return float(text.split()[0])
        except Exception:
            print(f"[WARN] Не удалось преобразовать цену для {article}: {text}")
            return None
    print(f"[WARN] Цена не найдена на сайте для {article}")
    return None

def get_price(article: str):
    price = get_price_from_site(article)
    time.sleep(REQUEST_DELAY)
    if price is not None: return price
    global df_prices
    if "Артикул" in df_prices.columns:
        row = df_prices.loc[df_prices["Артикул"].astype(str) == str(article)]
        if not row.empty and "Цена_из_csv" in row.columns and pd.notnull(row.iloc[0]["Цена_из_csv"]):
            return float(row.iloc[0]["Цена_из_csv"])
    return None
# --- 2. Загрузка источников ---

# универсальная очистка служебных колонок
def drop_unnamed_and_index(df: pd.DataFrame) -> pd.DataFrame:
    return df.loc[:, ~df.columns.astype(str).str.match(r"^Unnamed")]

# --- 2.1 CSV (nahodu.by.csv) — без парсинга сайта ---
df_prices = load_csv_auto("nahodu.by.csv")
df_prices = drop_unnamed_and_index(df_prices)
df_prices.rename(columns={
    safe_get(df_prices, "Артикул", 0): "Артикул",
    safe_get(df_prices, "Категория", 1): "Категория",
    safe_get(df_prices, "Название", 2): "Наименование",
    safe_get(df_prices, "Цена", 3): "Цена_из_csv",
    safe_get(df_prices, "URL", 4): "URL_псевдоним"
}, inplace=True)


# --- 2.2 Excel-файл (second.xls) — именно здесь парсим сайт ---
# --- 2.2 second.xls ---
try:
    df_second = pd.read_excel("second.xls", header=0)
    df_second = drop_unnamed_and_index(df_second)
    df_second.columns = df_second.columns.astype(str).str.strip().str.replace("\xa0", "", regex=False)

    df_second.rename(columns={
        safe_get(df_second, "Артикул", 1): "Артикул",
        safe_get(df_second, "Наименование", 2): "Наименование",
        safe_get(df_second, "Кол-во", 4): "Кол-во",
        safe_get(df_second, "Цена", 5): "Цена_second"
    }, inplace=True)

    # именно здесь парсинг сайта
    df_second["Цена_из_сайта"] = df_second["Артикул"].apply(get_price)

except FileNotFoundError:
    print("[WARN] second.xls не найден")
    df_second = pd.DataFrame(columns=["Артикул","Наименование","Цена_second","остаток","Цена_из_сайта"])

# --- 2.3 Excel-книга (third.xls, много листов) ---
frames = []
try:
    xls = pd.ExcelFile("third.xls")
    for sheet in xls.sheet_names:
        df_tmp = pd.read_excel(xls, sheet_name=sheet, header=0)
        if df_tmp.empty: continue
        df_tmp.columns = df_tmp.columns.astype(str).str.strip().str.replace("\xa0", "", regex=False)
        required_cols = {"Артикул","Наименование","Цена","Цена1","Количество"}
        if not required_cols.intersection(set(df_tmp.columns)):
            print(f"[WARN] Лист {sheet} пропущен — нет нужных колонок")
            continue
        df_tmp = drop_unnamed_and_index(df_tmp)
        df_take = df_tmp.copy()
        df_take.rename(columns={
            safe_get(df_tmp, "Артикул", 0): "Артикул",
            safe_get(df_tmp, "Наименование", 1): "Наименование",
            safe_get(df_tmp, "Цена", 4): "Закупка",
            safe_get(df_tmp, "Количество", 8): "остаток",
            safe_get(df_tmp, "Группа", 3): "Группа",
            safe_get(df_tmp, "Цена1", 5): "Цена_third"
        }, inplace=True)
        frames.append(df_take)
    df_third = pd.concat(frames, ignore_index=True).drop_duplicates("Артикул") if frames else pd.DataFrame(columns=["Артикул","Наименование","Цена_third","Закупка","остаток","Группа"])
except FileNotFoundError:
    print("[WARN] third.xls не найден")
    df_third = pd.DataFrame(columns=["Артикул","Наименование","Цена_third","Закупка","остаток","Группа"])

# --- Загрузка magazin.xlsm (цена в 9-м столбце, индекс 8) ---
frames_mag = []
try:
    xls_mag = pd.ExcelFile("magazin.xlsm")
    for sheet in xls_mag.sheet_names:
        # читаем без заголовков
        df_tmp = pd.read_excel(xls_mag, sheet_name=sheet, header=None)       

        if df_tmp.empty:
            print(f"[WARN] {sheet}: пустой лист, пропускаем")
            continue

        # проверка количества столбцов
        if df_tmp.shape[1] <= 8:            
            continue

        # собираем артикул и цену по индексам
        df_take = pd.DataFrame()
        df_take["Артикул"] = df_tmp.iloc[:, 0].astype(str).str.strip()

        raw_price = df_tmp.iloc[:, 8].astype(str).str.replace(",", ".", regex=False)
        df_take["Цена_из_magazin"] = pd.to_numeric(raw_price, errors="coerce")

        nn = df_take["Цена_из_magazin"].notna().sum()
       
        frames_mag.append(df_take)

    if frames_mag:
        df_magazin = pd.concat(frames_mag, ignore_index=True)
        df_magazin["Артикул"] = df_magazin["Артикул"].astype(str).str.strip()
        df_magazin = df_magazin.sort_values("Цена_из_magazin", na_position="last") \
                               .drop_duplicates(subset=["Артикул"], keep="first")
        print(f"[INFO] magazin.xlsm собран: rows={len(df_magazin)}, non-null price={df_magazin['Цена_из_magazin'].notna().sum()}")
    else:
        print("[INFO] magazin.xlsm не заполнен")
        df_magazin = pd.DataFrame(columns=["Артикул","Цена_из_magazin"])

except FileNotFoundError:
    print("[WARN] magazin.xlsm не найден")
    df_magazin = pd.DataFrame(columns=["Артикул","Цена_из_magazin"])

# --- 2.5 article_map.csv/xlsx ---
df_article_map = load_article_map(ARTICLE_MAP_FILE)
df_article_map = drop_unnamed_and_index(df_article_map)
if not df_article_map.empty:
    df_article_map.rename(columns={
        safe_get(df_article_map, "Мой артикул", 0): "Артикул",
        safe_get(df_article_map, "Цена", 5): "Цена_mnogotehniki"
    }, inplace=True)
    if "Цена_mnogotehniki" in df_article_map.columns:
        df_article_map["Цена_mnogotehniki"] = (
            df_article_map["Цена_mnogotehniki"].astype(str)
            .str.replace("руб.", "", regex=False)
            .str.replace(" ", "", regex=False)
        )
        df_article_map["Цена_mnogotehniki"] = pd.to_numeric(df_article_map["Цена_mnogotehniki"], errors="coerce")
else:
    print("[WARN] article_map пустой")
    df_article_map = pd.DataFrame(columns=["Артикул","Цена_mnogotehniki"])

# --- очистка цен ---
for df in [df_prices, df_second, df_magazin, df_article_map]:
    for col in ["Цена_из_csv","Цена_second","Цена_из_magazin","Цена_mnogotehniki","Цена_из_сайта"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col].astype(str).str.replace(",", "."), errors="coerce")

# --- нормализация артикулов ---
for df in [df_second, df_third, df_prices, df_magazin, df_article_map]:
    if "Артикул" in df.columns:
        df["Артикул"] = df["Артикул"].astype(str).str.strip()

# --- 3. Объединение и подготовка ---

def cols(df, wanted):
    """Возвращает список колонок, которые реально есть в датафрейме"""
    return [c for c in wanted if c in df.columns]

# --- нормализация артикулов во всех источниках ---
for df in [df_second, df_third, df_prices, df_magazin, df_article_map]:
    if "Артикул" in df.columns:
        df["Артикул"] = df["Артикул"].astype(str).str.strip()

# --- 3. Объединение ---
df_result = (
    df_second
    .merge(
        df_prices[["Артикул","Наименование","Цена_из_csv","URL_псевдоним"]],
        on="Артикул", how="left"
    )
    .merge(
        df_third[["Артикул","Наименование","Цена_third","остаток","Закупка","Группа"]],
        on="Артикул", how="left", suffixes=("", "_third")
    )
    .merge(
        df_article_map[["Артикул","Цена_mnogotehniki"]],
        on="Артикул", how="left"
    )
)


# magazin
if not df_magazin.empty:
    df_result = df_result.merge(
        df_magazin[cols(df_magazin, ["Артикул","Цена_из_magazin"])],
        on="Артикул", how="left"
    )
else:
    print("[INFO] magazin.xlsm не заполнен — пропускаем merge")

# итоговая цена
df_result["Цена"] = None
if "Цена_second" in df_result.columns:
    df_result["Цена"] = df_result["Цена"].fillna(df_result["Цена_second"])
if "Цена_third" in df_result.columns:
    df_result["Цена"] = df_result["Цена"].fillna(df_result["Цена_third"])

df_result["Цена"] = pd.to_numeric(df_result["Цена"], errors="coerce")

# наименование
df_result["Наименование_final"] = df_result.get("Наименование")
if "Наименование_third" in df_result.columns:
    df_result["Наименование_final"] = df_result["Наименование_final"].fillna(df_result["Наименование_third"])

# числовые поля
df_result["остаток"] = pd.to_numeric(df_result.get("остаток"), errors="coerce")
df_result["Закупка"] = pd.to_numeric(df_result.get("Закупка"), errors="coerce")

df_result = df_result.where(pd.notnull(df_result), None)

# --- 3.6 Защита от NaN ---
df_result = df_result.where(pd.notnull(df_result), None)

# --- 4. Расчёты и сохранение ---

# 4.1 Расчёт факторов
price = pd.to_numeric(df_result.get("Цена"), errors="coerce") if "Цена" in df_result.columns else pd.Series([], dtype=float)
stock = pd.to_numeric(df_result.get("остаток"), errors="coerce") if "остаток" in df_result.columns else pd.Series([], dtype=float)

factor = base_factor_series(price) + stock_uplift_series(stock)
factor = factor.mask(price > 100, 0.5)
df_result["Factor"] = (factor * 100).clip(upper=100)

# 4.2 Расчёт цен
df_result["Цена_в_рублях_без_наценки"] = (
    pd.to_numeric(df_result.get("Закупка"), errors="coerce") * usd_to_rub
).round(2)
df_result["Цена_рубли"] = (price * usd_to_rub * (1 + df_result["Factor"]/100)).round(2)
df_result["Цена_рубли_70%"] = (price * usd_to_rub * fixed_markup).round(2)

# 4.3 Разница % между сайтом и магазином
if "Цена_из_magazin" in df_result.columns and "Цена_из_сайта" in df_result.columns:
    site_num = pd.to_numeric(df_result["Цена_из_сайта"], errors="coerce")
    mag_num  = pd.to_numeric(df_result["Цена_из_magazin"], errors="coerce")
    df_result["Разница_%"] = ((site_num - mag_num) / mag_num * 100).round(1)
    mask = mag_num.isna() | (mag_num == 0)
    df_result.loc[mask, "Разница_%"] = None
else:
    df_result["Разница_%"] = None

# 4.4 Маржа
df_result["Маржа"] = (price - pd.to_numeric(df_result.get("Закупка"), errors="coerce")).round(2)
df_result.loc[price.isna() | df_result["Закупка"].isna(), "Маржа"] = None

# 4.5 Дополнительные расчёты
df_result["Закупка_руб_от_Цена"] = (price * usd_to_rub).round(2)

if "Цена_из_magazin" not in df_result.columns:
    df_result["Цена_из_magazin"] = None
if "Цена_из_сайта" not in df_result.columns:
    df_result["Цена_из_сайта"] = None

df_result["Заработок_magazin"] = (
    pd.to_numeric(df_result["Цена_из_magazin"], errors="coerce") - df_result["Закупка_руб_от_Цена"]
).round(2)
df_result["Заработок_сайт"] = (
    pd.to_numeric(df_result["Цена_из_сайта"], errors="coerce") - df_result["Закупка_руб_от_Цена"]
).round(2)
df_result["Заработок_factor"] = (df_result["Цена_рубли"] - df_result["Закупка_руб_от_Цена"]).round(2)
df_result["Заработок_70%"] = (df_result["Цена_рубли_70%"] - df_result["Закупка_руб_от_Цена"]).round(2)

# 4.6 Сортировка и очистка
df_result.sort_values(by=["Группа","Артикул"], inplace=True, na_position="last")
df_result.drop(columns=["Группа"], inplace=True, errors="ignore")
df_result = df_result.where(pd.notnull(df_result), None)

# 4.7 Формируем шапку параметров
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
        fixed_markup
    ]
})

# 4.x Добавляем пустую колонку "озон" после "Маржа"
if "озон" not in df_result.columns:
    idx = df_result.columns.get_loc("Маржа") + 1 if "Маржа" in df_result.columns else len(df_result.columns)
    cols = list(df_result.columns)
    cols.insert(idx, "озон")
    df_result = df_result.reindex(columns=cols)
    df_result["озон"] = None

# 4.8 Сохранение в Excel
from openpyxl import load_workbook 
from openpyxl.styles import Border, Side 
from datetime import datetime

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = f"nacenka_{timestamp}.xlsx"

final_cols = [
    "Артикул","Наименование","Цена",
    "Цена_в_рублях_без_наценки","Закупка","остаток",
    "Цена_рубли_70%","Factor","Цена_рубли",
    "Цена_из_сайта","Цена_из_magazin","Разница_%","Маржа",
    "Цена_mnogotehniki","озон"
]
final_cols = [c for c in final_cols if c in df_result.columns]

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    params_df.to_excel(writer, sheet_name="Данные", index=False, startrow=0)
    df_result[final_cols].to_excel(writer, sheet_name="Данные", index=False, startrow=len(params_df)+2)

    df_итоги = df_result.rename(columns={"Наименование":"Наименование"})
    cols_base = [
        "Артикул","Наименование","Цена","Закупка_руб_от_Цена",
        "Цена_из_magazin","Цена_из_сайта","Цена_рубли","Цена_рубли_70%",
        "Заработок_magazin","Заработок_сайт","Заработок_factor","Заработок_70%"
    ]
    df_итоги = df_итоги[[c for c in cols_base if c in df_итоги.columns]]
    df_итоги.to_excel(writer, sheet_name="Итоги", index=False)

    # сортировка по Группе (если есть) и Артикулу
sort_cols = [c for c in ["Группа","Артикул"] if c in df_result.columns]
df_result.sort_values(by=sort_cols, inplace=True, na_position="last")

# убрать колонку "Группа" из финального файла
df_result.drop(columns=["Группа"], inplace=True, errors="ignore")


# 4.9 Добавляем границы на лист «Данные»
wb = load_workbook(output_file)
ws = wb["Данные"]
thin = Side(border_style="thin", color="000000")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
for row in ws.iter_rows():
    for cell in row:
        cell.border = border
wb.save(output_file)
print(f"[INFO] Результат сохранён в {output_file} (2 листа)")
