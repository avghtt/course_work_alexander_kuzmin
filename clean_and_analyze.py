# -*- coding: utf-8 -*-
"""Очистка и анализ продаж автомобилей в Казахстане за январь–сентябрь 2019.

Исходник: autokz2019.csv (разделитель «;», десятичная запятая).
Запуск из любой папки: python clean_and_analyze.py

На выходе в каталоге скрипта:
- autokz2019_clean.csv — датасет для анализа и BI;
- analysis_summary.json — цифры, на которых построен отчёт;
- figures/ — графики;
- Отчет_продажи_авто_Казахстан_2019.docx — текст работы.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "autokz2019.csv"
CLEAN_CSV = ROOT / "autokz2019_clean.csv"
SUMMARY_JSON = ROOT / "analysis_summary.json"
REPORT_DOCX = ROOT / "Отчет_продажи_авто_Казахстан_2019.docx"
PREVIEW_TXT = ROOT / "report_preview.txt"
FIG_DIR = ROOT / "figures"

MONTHS = {
    "Январь": 1,
    "Февраль": 2,
    "Март": 3,
    "Апрель": 4,
    "Май": 5,
    "Июнь": 6,
    "Июль": 7,
    "Август": 8,
    "Сентябрь": 9,
    "Октябрь": 10,
    "Ноябрь": 11,
    "Декабрь": 12,
}
MONTH_IN = {
    1: "январе",
    2: "феврале",
    3: "марте",
    4: "апреле",
    5: "мае",
    6: "июне",
    7: "июле",
    8: "августе",
    9: "сентябре",
    10: "октябре",
    11: "ноябре",
    12: "декабре",
}
MONTH_NOM = {
    1: "январь",
    2: "февраль",
    3: "март",
    4: "апрель",
    5: "май",
    6: "июнь",
    7: "июль",
    8: "август",
    9: "сентябрь",
    10: "октябрь",
    11: "ноябрь",
    12: "декабрь",
}

# Столбцы задания, которые не идут в аналитический набор.
# «Дилер» — наименование дилерского центра, «Тип платежа» — форма расчёта,
# «Сегмент ЕПР» — буквенная сегментация Eng (дублирует класс 2013).
DROP_SOURCE_COLUMNS = [
    "Модификация",
    "Сегмент",
    "Наименование дилерского центра",
    "Тип клиента",
    "Форма расчета",
    "Сегментация Eng",
    "Локализация производства",
]

COUNTRY_MAP = {
    "Республика Казахстан": "KAZ",
    "Российская Федерация": "RUS",
    "Япония": "JPN",
    "Турция": "TUR",
    "Таиланд": "THA",
    "США": "USA",
    "Германия": "DEU",
    "UK": "GBR",
    "Китай": "CHN",
    "Узбекистан": "UZB",
    "Австрия": "AUT",
    "Швеция": "SWE",
    "Корея": "KOR",
    "Нидерланды": "NLD",
    "Испания": "ESP",
    "Польша": "POL",
    "Бельгия": "BEL",
    "Венгрия": "HUN",
    "Белоруссия": "BLR",
}

# Неявные дубликаты: одно юрлицо, два написания. Канон — более частое имя.
COMPANY_MAP = {
    "Mercur Autos": "Mercur Auto",
    "Ravon Motors Kazakstan": "Равон Моторс Казахстан",
    "MMC RUS": "ММС Рус",
    "Автокапитал": "Autokapital",
    "Каспиан Моторс": "Caspian Motors",
    "Hino Motors": "Хино Моторс Казахстан",
}

MERCUR = "Mercur Auto"
PREMIUM_BRANDS = [
    "Audi",
    "Porsche",
    "BMW",
    "Mercedes-Benz",
    "Lexus",
    "Jaguar",
    "Land Rover",
    "Volvo",
    "Cadillac",
    "Infiniti",
]

NAVY = "#1F4E79"
ORANGE = "#C45911"
STEEL = "#5B9BD5"
LIGHT = "#D6DCE4"

TRANS_JUNK = {
    "",
    "0",
    "#н/д",
    "передний",
    "4wd",
    "tdi",
    "редуктор",
    "nan",
    "none",
}
CYR_TO_LAT = str.maketrans(
    {
        "А": "A",
        "В": "B",
        "Е": "E",
        "К": "K",
        "М": "M",
        "Н": "H",
        "О": "O",
        "Р": "P",
        "С": "C",
        "Т": "T",
        "У": "Y",
        "Х": "X",
    }
)
AUTO_MARKERS = (
    "CVT",
    "DSG",
    "DCT",
    "PDK",
    "AMT",
    "TRONIC",
    "TIPTRONIC",
    "STEPTRONIC",
    "POWERSHIFT",
    "AKPP",
    "AKP",
)
DRIVE_FULL = {"4wd", "awd", "полный", "quattro", "4motion", "4x4"}
DRIVE_FRONT = {"fwd", "ff", "передний", "передний(ff)"}
DRIVE_REAR = {"rwd", "задний"}
DRIVE_TWO = {"2wd", "4x2", "4x2.2"}


def fmt_int(value) -> str:
    return f"{int(round(float(value))):,}".replace(",", " ")


def fmt_pct(share) -> str:
    return f"{float(share) * 100:.1f}".replace(".", ",") + "%"


def fmt_usd(value) -> str:
    number = float(value)
    sign = "−" if number < 0 else ""
    magnitude = abs(number)
    if magnitude >= 1_000_000_000:
        body = f"{magnitude / 1_000_000_000:.2f}".replace(".", ",")
        return f"{sign}{body} млрд USD"
    if magnitude >= 1_000_000:
        digits = 2 if magnitude < 10_000_000 else 1
        body = f"{magnitude / 1_000_000:.{digits}f}".replace(".", ",")
        return f"{sign}{body} млн USD"
    return f"{sign}{fmt_int(magnitude)} USD"


def fmt_num(value, digits=1) -> str:
    return f"{float(value):.{digits}f}".replace(".", ",")


def ru_in_rows(count: int) -> str:
    number = abs(int(count))
    tail = number % 100
    last = number % 10
    if last == 1 and tail != 11:
        word = "строке"
    else:
        word = "строках"
    return f"в {fmt_int(number)} {word}"


def title_ru(value):
    if pd.isna(value):
        return np.nan
    text = re.sub(r"\s+", " ", str(value).strip())
    if text == "":
        return np.nan
    return text.title()


def parse_number_token(value):
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return None
    text = str(value).strip().replace("\xa0", "")
    if not re.fullmatch(r"\d+([,.]\d+)?", text):
        return None
    return float(text.replace(",", "."))


def looks_like_gearbox(value) -> bool:
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return False
    token = str(value).strip().upper()
    return token in {"MT", "AT", "CVT", "AMT", "МТ", "АТ", "0"}


def normalize_transmission(value):
    if pd.isna(value):
        return np.nan
    raw = str(value).strip()
    low = raw.lower()
    if low in TRANS_JUNK:
        return np.nan
    folded = raw.upper().translate(CYR_TO_LAT)
    compact = re.sub(r"[^A-Z0-9]", "", folded)
    if compact in {"", "0", "4WD", "TDI"}:
        return np.nan
    if any(marker in compact for marker in AUTO_MARKERS):
        return "Автомат"
    if (
        "MKPP" in compact
        or "MKP" in compact
        or "MEX" in compact
        or re.search(r"MT", compact)
        or re.fullmatch(r"\d*M", compact)
    ):
        return "Механика"
    if re.search(r"AT", compact) or re.fullmatch(r"\d*A", compact) or compact.isdigit():
        return "Автомат"
    return np.nan


def normalize_drive(value):
    if pd.isna(value):
        return np.nan
    raw = str(value).strip()
    if raw.lower() in {"", "0", "#н/д", "астана", "nan", "none"}:
        return np.nan
    key = raw.lower().replace(" ", "").replace("х", "x")
    if key in DRIVE_FULL:
        return "4WD"
    if key in DRIVE_FRONT:
        return "FWD"
    if key in DRIVE_REAR:
        return "RWD"
    if key in DRIVE_TWO:
        return "2WD"
    return np.nan


def normalize_fuel(value):
    if pd.isna(value):
        return np.nan
    token = str(value).strip().lower()
    if token == "бензин":
        return "F"
    if token == "дизель":
        return "D"
    if token in {"электричество", "электро"}:
        return "E"
    if token in {"гибрид", "hybrid"}:
        return "HYB"
    return np.nan


def parse_engine(value, brand, model):
    """Литраж в литрах. Мощность, ёмкость батареи и мусор — пусто.

    У Chevrolet Niva заводской объём один, 1,7 л. Значения 2,7…26,7 —
    та же запись с лишней первой цифрой, их возвращаем к 1,7.
    """
    is_niva = (
        isinstance(brand, str)
        and isinstance(model, str)
        and brand.casefold() == "chevrolet"
        and model.casefold() == "niva"
    )
    if pd.isna(value):
        return 1.7 if is_niva else np.nan
    text = str(value).strip().lower().replace("\xa0", "").replace(",", ".")
    if text in {"", "nan", "none", "#н/д", "at", "mt", "0"}:
        return 1.7 if is_niva else np.nan
    if any(marker in text for marker in ("kwh", "л.с", "л.c", "лс")):
        return np.nan
    match = re.search(r"\d+(?:\.\d+)?", text.replace("l", "").replace("л", ""))
    if not match:
        return 1.7 if is_niva else np.nan
    volume = float(match.group(0))
    if is_niva and abs(volume - 1.7) > 0.05:
        return 1.7
    if volume <= 0 or volume > 20:
        return np.nan
    return round(volume, 3)


def parse_year(value):
    if pd.isna(value):
        return np.nan
    digits = re.sub(r"\s+", "", str(value).replace("\xa0", ""))
    if re.fullmatch(r"\d{4}", digits):
        year = int(digits)
        if 1990 <= year <= 2025:
            return year
    return np.nan


def repair_shifted_fields(df: pd.DataFrame) -> int:
    """У части Renault объём попал в топливо, а коробка — в объём.

    Дизельный Duster того года — это 1,5 dCi, поэтому 1,6 и 2,0
    в этих строках — бензин. Ноль в топливе при живом объёме просто пуст.
    """
    fuel = df["Вид топлива"]
    engine = df["Объём двиг, л,"]
    gearbox = df["Коробка передач"]
    drive = df["Тип привода"]

    fuel_num = fuel.map(parse_number_token)
    engine_num = engine.map(parse_number_token)
    shifted = fuel_num.notna() & (fuel_num > 0) & engine_num.isna()
    fixed = 0
    for idx in df.index[shifted.fillna(False)]:
        volume = float(fuel_num.loc[idx])
        engine_raw = engine.loc[idx]
        gear_raw = gearbox.loc[idx]
        df.at[idx, "Объём двиг, л,"] = str(volume).replace(".", ",")
        if looks_like_gearbox(engine_raw) and str(engine_raw).strip() not in {"0", "0.0"}:
            df.at[idx, "Коробка передач"] = engine_raw
        elif pd.isna(gear_raw) or str(gear_raw).strip() in {"0", "0.0"}:
            df.at[idx, "Коробка передач"] = np.nan
        drive_raw = drive.loc[idx]
        if pd.notna(drive_raw) and str(drive_raw).strip() in {"0", "0.0"}:
            df.at[idx, "Тип привода"] = np.nan
        df.at[idx, "Вид топлива"] = "Бензин"
        fixed += 1

    fuel_zero = fuel.map(lambda v: parse_number_token(v) == 0)
    df.loc[fuel_zero.fillna(False), "Вид топлива"] = np.nan
    return fixed


def plain_labels(series: pd.Series) -> list[str]:
    """Список строк вместо ArrowStringArray, который print показывает как тип, а не как значения."""
    return sorted(series.dropna().astype(str).unique().tolist())


def print_overview(df: pd.DataFrame) -> None:
    print(f"размер: {len(df)} строк, {df.shape[1]} столбцов")
    summary = pd.DataFrame(
        {
            "dtype": df.dtypes.astype(str),
            "nunique": df.nunique(dropna=False),
            "nulls": df.isna().sum(),
        }
    )
    print(summary.to_string())
    numeric = df.select_dtypes(include="number")
    if not numeric.empty:
        print(numeric.describe().T.to_string())

    keys = df.astype("string").fillna("<пусто>")
    view_cols = [
        "Год",
        "Месяц",
        "Компания",
        "Бренд",
        "Модель",
        "Количество",
        "Цена, USD",
        "Продажа, USD",
        "Регион",
    ]
    examples = keys.loc[df.duplicated(keep=False)].drop_duplicates().head(2)
    for number, (_, key) in enumerate(examples.iterrows(), start=1):
        copies = df.loc[keys.eq(key).all(axis=1), view_cols]
        print(f"пример {number}: вся строка совпадает, повторов {len(copies)}")
        print(copies.head(3).to_string())

    unknown_months = plain_labels(df.loc[~df["Месяц"].isin(MONTHS), "Месяц"])
    print("месяцы без номера:", ", ".join(unknown_months) if unknown_months else "нет")


def load_raw() -> pd.DataFrame:
    df = pd.read_csv(SRC, sep=";", decimal=",", encoding="utf-8")
    for column in df.columns:
        if pd.api.types.is_string_dtype(df[column]) or df[column].dtype == object:
            df[column] = df[column].astype("string").str.strip().replace({"": pd.NA})
    return df


def clean(raw: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    log = {
        "raw_rows": int(len(raw)),
        "raw_cols": int(raw.shape[1]),
        "nulls_payment": int(raw["Форма расчета"].isna().sum()),
        "nulls_segment": int(raw["Сегмент"].isna().sum()),
        "nulls_client": int(raw["Тип клиента"].isna().sum()),
        "nulls_modification": int(raw["Модификация"].isna().sum()),
    }
    df = raw.dropna(how="all").copy()
    log["empty_rows_removed"] = int(log["raw_rows"] - len(df))

    qty_before = float(df["Количество"].fillna(0).sum())
    revenue_before = float(df["Продажа, USD"].fillna(0).sum())
    exact_dups = int(df.duplicated().sum())
    df = df.drop_duplicates().copy()
    log["exact_duplicates_removed"] = exact_dups
    log["units_removed_with_exact_duplicates"] = int(round(qty_before - float(df["Количество"].fillna(0).sum())))
    log["revenue_removed_with_exact_duplicates"] = round(
        revenue_before - float(df["Продажа, USD"].fillna(0).sum()), 2
    )

    log["shifted_rows_fixed"] = repair_shifted_fields(df)

    company = df["Компания"].astype("string").str.strip()
    log["company_aliases_rewritten"] = int(company.isin(list(COMPANY_MAP)).sum())
    df = df.copy()
    df["Компания"] = company.replace(COMPANY_MAP)
    # Повтор снимает только те строки, которые совпали целиком после единого имени.
    # Укрупнение коробки, привода и топлива дубликатом не считается: это разные продажи.
    alias_dups = int(df.duplicated().sum())
    df = df.drop_duplicates().copy()
    log["company_alias_duplicates_removed"] = alias_dups

    engine_raw = df["Объём двиг, л,"].astype("string")
    niva_mask = df["Бренд"].str.casefold().eq("chevrolet") & df["Модель"].str.casefold().eq("niva")
    niva_volume = engine_raw[niva_mask].str.replace("\xa0", "", regex=False).str.replace(",", ".", regex=False)
    log["niva_volume_fixed"] = int((~niva_volume.isin(["1.7", "1.70"]) & niva_volume.notna()).sum())
    log["power_instead_of_volume"] = int(engine_raw.str.contains(r"л\.?\s*с", case=False, na=False).sum())
    log["kwh_instead_of_volume"] = int(engine_raw.str.contains("kwh", case=False, na=False).sum())

    month_num = df["Месяц"].map(MONTHS)
    missing_months = plain_labels(df.loc[month_num.isna(), "Месяц"])
    if missing_months:
        raise ValueError(f"Неизвестный месяц: {', '.join(missing_months)}")
    sale_date = pd.to_datetime(
        {"year": df["Год"].astype(int), "month": month_num.astype(int), "day": 1}
    ) + pd.offsets.MonthEnd(0)

    quantity = df["Количество"].round()
    # Пустое количество при нулевой сумме — несостоявшаяся продажа, в штуки она не входит.
    zero_sales = quantity.isna() & df["Продажа, USD"].fillna(0).eq(0)
    log["zero_quantity_filled"] = int(zero_sales.sum())
    quantity = quantity.mask(zero_sales, 0)

    out = pd.DataFrame(
        {
            "sale_date": sale_date,
            "company": df["Компания"].astype("string"),
            "brand": df["Бренд"].astype("string").str.strip(),
            "model": df["Модель"].astype("string").str.strip(),
            "production_year": df["Год выпуска"].map(parse_year),
            "country": df["Страна-производитель"].astype("string").str.strip().map(COUNTRY_MAP),
            "fuel": df["Вид топлива"].map(normalize_fuel),
            "engine_volume_l": [
                parse_engine(value, brand, model)
                for value, brand, model in zip(df["Объём двиг, л,"], df["Бренд"], df["Модель"])
            ],
            "transmission": df["Коробка передач"].map(normalize_transmission),
            "drive": df["Тип привода"].map(normalize_drive),
            "region": df["Регион"].map(title_ru),
            "oblast": df["Область"].map(title_ru),
            "quantity": quantity,
            "price_usd": df["Цена, USD"].round(2),
            "segment_2013": df["Сегментация 2013"].astype("string").str.strip(),
            "class_2013": df["Класс 2013"].astype("string").str.strip(),
        }
    )
    can_reprice = out["quantity"].notna()
    out["sales_usd"] = np.where(
        can_reprice,
        (out["price_usd"] * out["quantity"]).round(2),
        df["Продажа, USD"].round(2).to_numpy(),
    )

    out = out.reset_index(drop=True)

    unknown_countries = int(out["country"].isna().sum())
    if unknown_countries:
        raise ValueError("Остались страны без кода ALPHA-3")
    bad_fuel = set(out["fuel"].dropna().unique()) - {"F", "D", "E", "HYB"}
    bad_trans = set(out["transmission"].dropna().unique()) - {"Автомат", "Механика"}
    bad_drive = set(out["drive"].dropna().unique()) - {"4WD", "FWD", "RWD", "2WD"}
    if bad_fuel or bad_trans or bad_drive:
        raise ValueError(f"Неожиданные коды: fuel={bad_fuel}, trans={bad_trans}, drive={bad_drive}")

    out["production_year"] = out["production_year"].astype("Int64")
    out["quantity"] = out["quantity"].astype("Int64")
    for column in ("fuel", "transmission", "drive", "segment_2013", "class_2013"):
        out[column] = out[column].astype("category")
    out["sales_usd"] = out["sales_usd"].astype(float)
    out["price_usd"] = out["price_usd"].astype(float)
    out["engine_volume_l"] = out["engine_volume_l"].astype(float)

    column_order = [
        "sale_date",
        "company",
        "brand",
        "model",
        "production_year",
        "country",
        "fuel",
        "engine_volume_l",
        "transmission",
        "drive",
        "region",
        "oblast",
        "quantity",
        "price_usd",
        "sales_usd",
        "segment_2013",
        "class_2013",
    ]
    out = out[column_order]
    log["clean_rows"] = int(len(out))
    log["clean_cols"] = int(out.shape[1])
    log["nulls"] = {column: int(out[column].isna().sum()) for column in out.columns}
    return out, log


def _share_frame(df: pd.DataFrame, column: str, limit: int = 10) -> list[dict]:
    total_units = float(df["quantity"].sum())
    total_revenue = float(df["sales_usd"].sum())
    grouped = (
        df.groupby(column, dropna=False, observed=True)
        .agg(units=("quantity", "sum"), revenue=("sales_usd", "sum"), deals=("quantity", "size"))
        .sort_values("units", ascending=False)
    )
    rows = []
    for key, row in grouped.head(limit).iterrows():
        label = "не указано" if pd.isna(key) else str(key)
        rows.append(
            {
                "name": label,
                "units": int(row["units"]),
                "revenue": round(float(row["revenue"]), 2),
                "deals": int(row["deals"]),
                "unit_share": float(row["units"]) / total_units if total_units else 0,
                "revenue_share": float(row["revenue"]) / total_revenue if total_revenue else 0,
            }
        )
    return rows


def _mix(df: pd.DataFrame, column: str) -> dict:
    units = float(df["quantity"].sum())
    if units == 0:
        return {}
    grouped = df.groupby(column, observed=True)["quantity"].sum()
    return {str(key): float(value) / units for key, value in grouped.items() if pd.notna(key)}


def _avg_check(df: pd.DataFrame) -> float:
    units = float(df["quantity"].sum())
    if units == 0:
        return 0.0
    return float(df["sales_usd"].sum()) / units


def analyze(df: pd.DataFrame, log: dict) -> dict:
    work = df.copy()
    work["quantity"] = work["quantity"].astype(float)
    units = float(work["quantity"].sum())
    revenue = float(work["sales_usd"].sum())

    monthly = (
        work.groupby(work["sale_date"].dt.to_period("M"), observed=True)
        .agg(units=("quantity", "sum"), revenue=("sales_usd", "sum"))
        .reset_index()
    )
    monthly["month"] = monthly["sale_date"].dt.month.astype(int)
    monthly_rows = [
        {
            "month": int(row.month),
            "units": int(row.units),
            "revenue": round(float(row.revenue), 2),
        }
        for row in monthly.itertuples(index=False)
    ]
    peak_units = max(monthly_rows, key=lambda item: item["units"])
    peak_revenue = max(monthly_rows, key=lambda item: item["revenue"])
    trough_units = min(monthly_rows, key=lambda item: item["units"])

    mercur = work[work["company"] == MERCUR].copy()
    domestic = work[work["region"].str.casefold() != "экспорт"]
    mercur_domestic = mercur[mercur["region"].str.casefold() != "экспорт"]

    def brand_position(brand: str) -> dict:
        market = work[work["brand"] == brand]
        centre = mercur[mercur["brand"] == brand]
        market_units = float(market["quantity"].sum())
        centre_units = float(centre["quantity"].sum())
        market_revenue = float(market["sales_usd"].sum())
        centre_revenue = float(centre["sales_usd"].sum())
        return {
            "brand": brand,
            "market_units": int(market_units),
            "centre_units": int(centre_units),
            "unit_share": centre_units / market_units if market_units else 0,
            "market_revenue": round(market_revenue, 2),
            "centre_revenue": round(centre_revenue, 2),
            "revenue_share": centre_revenue / market_revenue if market_revenue else 0,
            "centre_avg_check": _avg_check(centre),
        }

    premium = work[work["brand"].isin(PREMIUM_BRANDS)]
    premium_by_region = premium.groupby("region")["quantity"].sum()
    mercur_by_region = mercur.groupby("region")["quantity"].sum()
    gaps = []
    for region, premium_units in premium_by_region.sort_values(ascending=False).items():
        if float(premium_units) < 15:
            continue
        if float(mercur_by_region.get(region, 0)) > 0:
            continue
        gaps.append({"region": str(region), "premium_units": int(premium_units)})

    bulk = work[work["quantity"] >= 10]
    returns = work[work["quantity"] < 0]
    largest = work.loc[work["quantity"].idxmax()]
    engine = work["engine_volume_l"].dropna()
    year_mode = int(work["production_year"].mode().iloc[0])
    year_share = float(work.loc[work["production_year"].eq(year_mode), "quantity"].sum()) / units

    mercur_units = float(mercur["quantity"].sum())
    mercur_revenue = float(mercur["sales_usd"].sum())
    domestic_units = float(domestic["quantity"].sum())
    domestic_revenue = float(domestic["sales_usd"].sum())

    summary = {
        "log": log,
        "units": int(units),
        "revenue": round(revenue, 2),
        "deals": int(len(work)),
        "avg_check": _avg_check(work),
        "median_price": float(work["price_usd"].median()),
        "mean_price": float(work["price_usd"].mean()),
        "price_min": float(work["price_usd"].min()),
        "price_max": float(work["price_usd"].max()),
        "engine_median": float(engine.median()),
        "engine_mean": float(engine.mean()),
        "engine_max": float(engine.max()),
        "engine_missing_share": float(work["engine_volume_l"].isna().mean()),
        "production_year_mode": year_mode,
        "production_year_mode_share": year_share,
        "monthly": monthly_rows,
        "peak_units_month": peak_units["month"],
        "peak_units": peak_units["units"],
        "peak_revenue_month": peak_revenue["month"],
        "peak_revenue": peak_revenue["revenue"],
        "trough_units_month": trough_units["month"],
        "trough_units": trough_units["units"],
        "brands": _share_frame(work, "brand", 10),
        "models": _share_frame(work, "model", 8),
        "companies": _share_frame(work, "company", 8),
        "regions": _share_frame(work, "region", 8),
        "segments": _share_frame(work, "segment_2013", 6),
        "classes": _share_frame(work, "class_2013", 6),
        "fuel": _share_frame(work[work["fuel"].notna()], "fuel", 6),
        "transmission": _share_frame(work[work["transmission"].notna()], "transmission", 4),
        "drive": _share_frame(work[work["drive"].notna()], "drive", 5),
        "fuel_coverage": float(work.loc[work["fuel"].notna(), "quantity"].sum()) / units,
        "transmission_coverage": float(work.loc[work["transmission"].notna(), "quantity"].sum()) / units,
        "segment_mix": _mix(work, "segment_2013"),
        "bulk_units": int(bulk["quantity"].sum()),
        "bulk_unit_share": float(bulk["quantity"].sum()) / units,
        "bulk_deals": int(len(bulk)),
        "largest_deal": {
            "company": str(largest["company"]),
            "brand": str(largest["brand"]),
            "model": str(largest["model"]),
            "quantity": int(largest["quantity"]),
            "sales_usd": float(largest["sales_usd"]),
        },
        "returns": [
            {
                "company": str(row.company),
                "brand": str(row.brand),
                "model": str(row.model),
                "quantity": int(row.quantity),
                "sales_usd": float(row.sales_usd),
            }
            for row in returns.itertuples(index=False)
        ],
        "export_unit_share": float(work.loc[work["region"].str.casefold().eq("экспорт"), "quantity"].sum()) / units,
        "mercur": {
            "deals": int(len(mercur)),
            "units": int(mercur_units),
            "revenue": round(mercur_revenue, 2),
            "unit_share": mercur_units / units,
            "revenue_share": mercur_revenue / revenue,
            "domestic_unit_share": float(mercur_domestic["quantity"].sum()) / domestic_units,
            "domestic_revenue_share": float(mercur_domestic["sales_usd"].sum()) / domestic_revenue,
            "avg_check": _avg_check(mercur),
            "median_price": float(mercur["price_usd"].median()) if len(mercur) else 0,
            "regions": _share_frame(mercur, "region", 10),
            "region_count": int(mercur["region"].nunique()),
            "market_region_count": int(work["region"].nunique()),
            "brands": _share_frame(mercur, "brand", 10),
            "models": _share_frame(mercur, "model", 6),
            "segments": _share_frame(mercur, "segment_2013", 6),
            "classes": _share_frame(mercur, "class_2013", 6),
            "segment_mix": _mix(mercur, "segment_2013"),
            "brand_position": [brand_position(brand) for brand in ("Volkswagen", "Audi", "Porsche")],
            "premium_gaps": gaps[:5],
        },
    }
    return summary


def save_charts(df: pd.DataFrame, summary: dict) -> dict[str, Path]:
    FIG_DIR.mkdir(exist_ok=True)
    plt.rcParams.update(
        {
            "font.family": "DejaVu Sans",
            "axes.unicode_minus": False,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "figure.facecolor": "white",
            "axes.facecolor": "white",
            "axes.edgecolor": "#BFBFBF",
            "axes.labelcolor": "#333333",
            "xtick.color": "#333333",
            "ytick.color": "#333333",
        }
    )
    paths = {}

    monthly = summary["monthly"]
    fig, ax = plt.subplots(figsize=(9.2, 4.4))
    labels = [MONTH_NOM[item["month"]] for item in monthly]
    values = [item["units"] for item in monthly]
    bars = ax.bar(labels, values, color=NAVY, width=0.72)
    peak = summary["peak_units_month"]
    bars[peak - 1].set_color(ORANGE)
    ax.set_ylabel("Автомобили, шт.")
    ax.set_title("Продажи на рынке Казахстана по месяцам, 2019")
    ax.tick_params(axis="x", labelrotation=0)
    for bar, value in zip(bars, values):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height(),
            fmt_int(value),
            ha="center",
            va="bottom",
            fontsize=8,
            color="#333333",
        )
    ax.set_ylim(0, max(values) * 1.18)
    fig.tight_layout()
    path = FIG_DIR / "01_monthly_units.png"
    fig.savefig(path, dpi=140)
    plt.close(fig)
    paths["monthly"] = path

    brands = list(reversed(summary["brands"][:8]))
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.barh([item["name"] for item in brands], [item["units"] for item in brands], color=NAVY)
    ax.set_xlabel("Автомобили, шт.")
    ax.set_title("Крупнейшие бренды по числу проданных автомобилей")
    fig.tight_layout()
    path = FIG_DIR / "02_top_brands.png"
    fig.savefig(path, dpi=140)
    plt.close(fig)
    paths["brands"] = path

    mercur = summary["mercur"]
    fig, axes = plt.subplots(1, 2, figsize=(9.4, 4.3))
    checks = [summary["avg_check"], mercur["avg_check"]]
    axes[0].bar(["Рынок", "Меркур Авто"], checks, color=[NAVY, ORANGE], width=0.62)
    axes[0].set_ylabel("USD за автомобиль")
    axes[0].set_title("Средний чек")
    for i, value in enumerate(checks):
        axes[0].text(i, value, fmt_int(value), ha="center", va="bottom", fontsize=9)
    axes[0].set_ylim(0, max(checks) * 1.2)

    positions = mercur["brand_position"]
    axes[1].bar(
        [item["brand"] for item in positions],
        [item["unit_share"] * 100 for item in positions],
        color=[STEEL, NAVY, ORANGE],
        width=0.62,
    )
    axes[1].set_ylabel("Доля «Меркур Авто», %")
    axes[1].set_title("Доля центра внутри бренда")
    axes[1].set_ylim(0, 110)
    for i, item in enumerate(positions):
        axes[1].text(i, item["unit_share"] * 100 + 1.5, fmt_pct(item["unit_share"]), ha="center", fontsize=9)
    fig.tight_layout()
    path = FIG_DIR / "03_mercur_position.png"
    fig.savefig(path, dpi=140)
    plt.close(fig)
    paths["mercur"] = path
    return paths


def _shade(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    tc_pr.append(shading)


def _set_run_font(run, size=12, bold=False, color=None, italic=False) -> None:
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor(*color)


def _add_text(paragraph, text, size=12, bold=False, color=None, italic=False) -> None:
    run = paragraph.add_run(text)
    _set_run_font(run, size=size, bold=bold, color=color, italic=italic)


def add_body(doc: Document, text: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.space_after = Pt(8)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.15
    _add_text(paragraph, text, size=12)


def add_heading_styled(doc: Document, text: str, level: int) -> None:
    paragraph = doc.add_heading(text, level=level)
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    paragraph.paragraph_format.space_after = Pt(6)
    for run in paragraph.runs:
        _set_run_font(run, size=16 if level == 1 else 13, bold=True, color=(0x1F, 0x4E, 0x79))


def add_caption(doc: Document, text: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(2)
    paragraph.paragraph_format.space_after = Pt(10)
    _add_text(paragraph, text, size=10, italic=True, color=(0x55, 0x55, 0x55))


def add_table(doc: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.autofit = True
    for index, header in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.text = ""
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_text(paragraph, header, size=10, bold=True, color=(255, 255, 255))
        _shade(cell, "1F4E79")
    for r_index, row in enumerate(rows):
        for c_index, value in enumerate(row):
            cell = table.rows[r_index + 1].cells[c_index]
            cell.text = ""
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_index else WD_ALIGN_PARAGRAPH.LEFT
            _add_text(paragraph, value, size=10)
            if r_index % 2 == 1:
                _shade(cell, "F2F2F2")
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def _top_name(rows: list[dict]) -> str:
    return rows[0]["name"] if rows else "—"


def build_narrative(summary: dict) -> list[tuple[str, str]]:
    log = summary["log"]
    mercur = summary["mercur"]
    brands = summary["brands"]
    companies = summary["companies"]
    regions = summary["regions"]
    fuel = {item["name"]: item for item in summary["fuel"]}
    transmission = {item["name"]: item for item in summary["transmission"]}
    position = {item["brand"]: item for item in mercur["brand_position"]}
    centre_brands = mercur["brands"]
    market_segment = _top_name(summary["segments"])
    centre_segment = _top_name(mercur["segments"])
    market_segment_share = summary["segments"][0]["unit_share"] if summary["segments"] else 0
    centre_segment_share = mercur["segments"][0]["unit_share"] if mercur["segments"] else 0
    check_ratio = mercur["avg_check"] / summary["avg_check"] if summary["avg_check"] else 0
    top3_units = sum(item["unit_share"] for item in brands[:3])
    top3_companies = sum(item["unit_share"] for item in companies[:3])
    almaty_share = mercur["regions"][0]["unit_share"] if mercur["regions"] else 0
    almaty_name = _top_name(mercur["regions"])
    vw = position["Volkswagen"]
    audi = position["Audi"]
    porsche = position["Porsche"]
    returns = summary["returns"]
    largest = summary["largest_deal"]
    gaps = mercur["premium_gaps"]

    def fuel_bit(code: str) -> str:
        item = fuel.get(code)
        if not item:
            return "0"
        if item["unit_share"] < 0.005:
            return f"{fmt_int(item['units'])} шт"
        return fmt_pct(item["unit_share"])

    fuel_sentence = (
        f"Среди машин с указанным топливом ({fmt_pct(summary['fuel_coverage'])} штук) "
        f"бензин занимает {fuel_bit('F')}, дизель — {fuel_bit('D')}, "
        f"электромобили — {fuel_bit('E')}, гибриды — {fuel_bit('HYB')}."
    )
    auto_share = transmission.get("Автомат", {}).get("unit_share", 0)
    manual_share = transmission.get("Механика", {}).get("unit_share", 0)

    if returns:
        return_bits = ", ".join(
            f"{item['brand']} {item['model']} у {item['company']} ({item['quantity']} шт., {fmt_usd(item['sales_usd'])})"
            for item in returns
        )
        return_sentence = f"Отрицательное количество сохранено как возврат: {return_bits}."
    else:
        return_sentence = "Строк с отрицательным количеством после очистки не осталось."

    if gaps:
        gap_text = ", ".join(f"{item['region']} ({fmt_int(item['premium_units'])} шт. премиума)" for item in gaps[:3])
        gap_sentence = (
            f"Премиальные бренды уже находят спрос там, где центра нет: {gap_text}. "
            "Это ближайший географический резерв, его имеет смысл проверять по марже, а не по штукам."
        )
    else:
        gap_sentence = (
            "Продажи выбранных премиальных брендов сосредоточены в городах, где центр уже работает. "
            "Прирост тогда лежит в глубине линейки Audi и Porsche и в повторных продажах, а не в новой точке на карте."
        )

    brand_bits = ", ".join(
        f"{item['name']} — {fmt_pct(item['revenue_share'])} выручки и {fmt_pct(item['unit_share'])} штук"
        for item in centre_brands
    )
    model_bits = ", ".join(f"{item['name']} ({fmt_int(item['units'])} шт.)" for item in mercur["models"][:3])
    check_bits = ", ".join(
        f"{item['brand']} — {fmt_int(item['centre_avg_check'])} USD" for item in mercur["brand_position"] if item["centre_units"]
    )

    def channel_phrase(brand: str, item: dict) -> str:
        if item["unit_share"] >= 0.999:
            return (
                f"Весь объём {brand} в этой выгрузке проходит через центр "
                f"({fmt_int(item['centre_units'])} шт.)."
            )
        return (
            f"По {brand} доля центра — {fmt_pct(item['unit_share'])} штук и {fmt_pct(item['revenue_share'])} выручки "
            f"({fmt_int(item['centre_units'])} из {fmt_int(item['market_units'])})."
        )

    def class_share(name: str) -> float:
        for item in summary["classes"]:
            if item["name"] == name:
                return item["unit_share"]
        return 0.0

    suv_share = summary["segment_mix"].get("Внедорожники", 0)
    b_share = class_share("B класс")
    compact_suv_share = class_share("Компактные SUV")
    lead_model = mercur["models"][0]["name"] if mercur["models"] else "Volkswagen"
    if market_segment == centre_segment:
        segment_sentence = (
            f"И у рынка, и у центра основной сегмент — «{market_segment}»: "
            f"{fmt_pct(market_segment_share)} штук по рынку и {fmt_pct(centre_segment_share)} у центра."
        )
    else:
        segment_sentence = (
            f"Основной сегмент центра — «{centre_segment}» ({fmt_pct(centre_segment_share)} его штук) "
            f"при рыночном лидере «{market_segment}» ({fmt_pct(market_segment_share)})."
        )
    if abs(mercur["domestic_unit_share"] - mercur["unit_share"]) < 0.002:
        domestic_sentence = (
            f"Канал «Экспорт» занимает {fmt_pct(summary['export_unit_share'])} штук рынка и на долю центра почти не влияет."
        )
    else:
        domestic_sentence = (
            f"Без канала «Экспорт» доля центра в штуках — {fmt_pct(mercur['domestic_unit_share'])}, "
            f"в выручке — {fmt_pct(mercur['domestic_revenue_share'])}."
        )
    if mercur["median_price"] < summary["median_price"]:
        median_sentence = (
            f"Медианная цена строки центра — {fmt_int(mercur['median_price'])} USD, ниже рыночной медианы "
            f"{fmt_int(summary['median_price'])} USD. Типичная сделка дешевле рынка, среднее поднимают Audi и Porsche."
        )
    else:
        median_sentence = f"Медианная цена строки центра — {fmt_int(mercur['median_price'])} USD."

    blocks = [
        ("title", "Предподготовка и анализ продаж автомобилей в Казахстане за 2019 год"),
        ("subtitle", "Положение автоцентра «Меркур Авто» на рынке новых автомобилей, январь–сентябрь"),
        ("h1", "Введение"),
        (
            "p",
            "Работа выполнена по выгрузке всех продаж новых автомобилей в Казахстане за девять месяцев 2019 года. "
            "Заказчик внутри холдинга — автоцентр «Меркур Авто»: ему нужна понятная картина рынка и собственное место на этом рынке. "
            "Исходный файл пришёл в том виде, в каком его отдают операционные системы. В нём смешаны языки, форматы чисел, "
            "повторы строк и поля, которые нельзя суммировать, пока их не привели к одному справочнику.",
        ),
        (
            "p",
            f"Путь такой: файл прочитан с учётом разделителя и десятичной запятой, лишние поля сняты, справочники стран, топлива, "
            f"привода, коробок и названий компаний сведены к коротким кодам, из года и месяца собрана дата продажи. "
            f"На очищенном наборе посчитаны объём рынка, структура спроса и показатели центра. "
            f"Было {fmt_int(log['raw_rows'])} строк и {log['raw_cols']} столбцов, в рабочем файле осталось "
            f"{fmt_int(log['clean_rows'])} строк и {log['clean_cols']} столбцов. "
            f"По уникальным строкам рынок составляет {fmt_int(summary['units'])} автомобилей и {fmt_usd(summary['revenue'])} выручки.",
        ),
        ("h1", "Актуальность"),
        (
            "p",
            "Решение о закупке, о новой точке и о том, какие бренды держать на складе, считается из долей, среднего чека и структуры спроса. "
            "Пока одна и та же компания записана двумя строками, а «полный», AWD и 4WD лежат как три разных привода, любая доля — случайное число. "
            "Ошибка здесь тихая: отчёт строится, график рисуется, а вывод относится не к рынку, а к мусору в справочнике.",
        ),
        (
            "p",
            "Для «Меркур Авто» цена вопроса конкретная. Центр продаёт Volkswagen, Audi и Porsche и по штукам заведомо меньше дистрибьюторов Toyota и Lada. "
            "Если смотреть только на количество машин, премиальный бизнес выглядит слабым там, где он силён деньгами. "
            "Отдельно важен сам скрипт очистки. Следующая выгрузка за новый квартал должна проходить тем же конвейером, без ручной правки в таблице. "
            "Повторяемая очистка — это и есть рабочий навык аналитика, а не разовый подвиг перед защитой.",
        ),
        ("h1", "Цель работы"),
        (
            "p",
            "Техническая цель — довести массив до состояния, в котором его можно грузить в BI и считать без оговорок на формат. "
            "Скрипт фиксирует правила и прогоняет очистку сам, чтобы следующая похожая выгрузка обрабатывалась так же.",
        ),
        (
            "p",
            "Аналитическая цель — описать рынок новых автомобилей Казахстана за январь–сентябрь 2019 года и оценить «Меркур Авто»: "
            "долю в штуках и в деньгах, средний чек, географию, опору на бренды и расхождение со структурой спроса. "
            "На выходе — выводы, по которым менеджмент видит, где центр уже силён и какой рост реалистичен.",
        ),
        ("h1", "Описание процесса очистки"),
        (
            "p",
            "Файл прочитан с разделителем «точка с запятой» и десятичной запятой. Без этих двух параметров цена и сумма либо разъезжаются на целую и дробную часть, "
            "либо остаются текстом, и среднее по ним посчитать нельзя. После чтения проверены размер таблицы, типы и пропуски. "
            "Полностью пустых строк в файле не оказалось. Критичные пропуски нашлись в форме расчёта "
            f"({fmt_int(log['nulls_payment'])} пустых значений), в свободном поле «Сегмент» ({fmt_int(log['nulls_segment'])}), "
            f"в типе клиента ({fmt_int(log['nulls_client'])}) и в модификации ({fmt_int(log['nulls_modification'])}).",
        ),
        (
            "p",
            "Из набора убраны поля без пользы для доли и среднего чека или с критичными пропусками: наименование дилерского центра, форма расчёта, "
            "исходный «Сегмент» со свободным текстом, буквенная сегментация Eng, локализация производства, тип клиента и модификация. "
            "Компания-продавец при этом сохранена: именно по ней опознаётся «Меркур Авто». Сегментация 2013 и класс 2013 оставлены, "
            "они заполнены полностью и годятся для сравнения структуры. Оставшиеся столбцы названы по-английски: sale_date, company, brand, model, "
            "production_year, country, fuel, engine_volume_l, transmission, drive, region, oblast, quantity, price_usd, sales_usd, segment_2013, class_2013.",
        ),
        (
            "p",
            f"Явные дубликаты — полностью совпавшие строки — сняты до перекодировки: {fmt_int(log['exact_duplicates_removed'])} повторов. "
            f"Вместе с ними из суммы ушло {fmt_int(log['units_removed_with_exact_duplicates'])} автомобилей и "
            f"{fmt_usd(log['revenue_removed_with_exact_duplicates'])} выручки. Идентификатора сделки в файле нет, поэтому технический повтор выгрузки "
            "невозможно надёжно отделить от нескольких одинаковых продаж. Дальше все доли считаются по этим уникальным строкам. "
            + (
                f"После сведения псевдонимов компаний целиком совпали ещё {fmt_int(log['company_alias_duplicates_removed'])} строк, они тоже сняты. "
                if log["company_alias_duplicates_removed"]
                else "После сведения псевдонимов компаний новых полных совпадений строк не появилось. "
            )
            + "Строки, которые становятся похожими только после укрупнения коробки или привода, оставлены: это разные продажи с общим классом признаков.",
        ),
        (
            "p",
            "Страны производства переведены в ALPHA-3: Казахстан — KAZ, Россия — RUS, Япония — JPN, Германия — DEU, Великобритания (в файле UK) — GBR, "
            "США — USA и далее по всему списку из 19 стран. Топливо сведено к коротким кодам: F — бензин, D — дизель, E — электро, HYB — гибрид. "
            "Регистр слова «бензин» и «дизель» в исходнике плавал, это один и тот же вид топлива. "
            f"У {fmt_int(log['shifted_rows_fixed'])} строк Renault объём стоял в столбце топлива, а коробка — в столбце объёма. "
            "Значения возвращены на свои места. Для Duster и Sandero литраж 1,6 и 2,0 принят бензиновым: дизель этих моделей в том поколении — 1,5 л, его в сдвинутых строках нет. "
            "Ноль в поле топлива при уже заполненном объёме оставлен пустым, а не превращён в выдуманный код.",
        ),
        (
            "p",
            "Привод собран в четыре значения. Полный, AWD, quattro, 4Motion и варианты 4x4 сведены к 4WD. Передний, FF и FWD — к FWD. Задний и RWD — к RWD. "
            "Пометки 2WD и 4x2 оставлены отдельным кодом 2WD: из них не следует, какая ось ведущая, и склеивать их с передним приводом было бы уже вымыслом. "
            "Мусор вроде нуля, «#Н/Д» и города «Астана» в поле привода очищен в пропуск. Коробка передач упрощена до двух категорий — «Автомат» и «Механика». "
            "К автомату отнесены AT, CVT, DSG, DCT, PDK, Tiptronic, робот AMT и близкие обозначения: для этой развилки важно, выбирает ли водитель передачу сам. "
            "В столбец коробки иногда попадали привод, TDI и «редуктор» — такие значения опустошены, а не причислены к одной из двух категорий.",
        ),
        (
            "p",
            "Количество, цена и сумма переведены в числа. Цена — это стоимость одного автомобиля, сумма строки равна цене, умноженной на количество; "
            "после округления денег до цента это тождество сохранено. Количество −1 не удалялось: это возврат, он уменьшает и штуки, и выручку. "
            f"{return_sentence} Крупные количества оставлены как оптовые сделки. Самая большая строка — {largest['brand']} {largest['model']} "
            f"у {largest['company']}, {fmt_int(largest['quantity'])} шт. на {fmt_usd(largest['sales_usd'])}. "
            f"Сделки от 10 машин дают {fmt_pct(summary['bulk_unit_share'])} всех штук ({fmt_int(summary['bulk_deals'])} строк). "
            f"Строк с пустым количеством и нулевой суммой — {fmt_int(log['zero_quantity_filled'])}: они записаны как ноль, продажи в них нет.",
        ),
        (
            "p",
            "Дата продажи собрана из года и месяца, день — последний календарный день месяца, включая 28 февраля 2019 года. Исходные столбцы года и месяца после этого удалены, "
            "а дата приведена к типу datetime. Год выпуска очищен от неразрывных пробелов внутри числа («2 019») и хранится как целое; пустые годы не заполнялись наугад.",
        ),
        (
            "p",
            f"Названия компаний приведены к одному написанию, переписано {fmt_int(log['company_aliases_rewritten'])} строк. "
            "Mercur Autos присоединён к Mercur Auto — это и есть «Меркур Авто» в латинице, отдельного кириллического дубля в файле нет. "
            "Ravon Motors Kazakstan с опечаткой в стране склеен с «Равон Моторс Казахстан». MMC RUS склеен с «ММС Рус», «Автокапитал» — с Autokapital, "
            "«Каспиан Моторс» — с Caspian Motors, Hino Motors — с «Хино Моторс Казахстан». "
            "Похожие, но разные бизнесы не трогались: Eurasia Motor Premium и ТОО Eurasia Motor Zhaik возят разные марки, Автомир ГК и Автомир-Центр тоже.",
        ),
        (
            "p",
            "Объём двигателя разбирался отдельно. Запятая заменена на точку, литера L и текстовые приписки вроде MPI, GDI и Turbo сняты, в числе оставлен литраж. "
            f"У Chevrolet Niva исправлено {fmt_int(log['niva_volume_fixed'])} аномалий ряда 2,7…26,7: у модели один бензиновый мотор 1,7 л, лишняя первая цифра в этих ячейках — ошибка ввода. "
            f"{ru_in_rows(log['power_instead_of_volume']).capitalize()} Jaguar I-Pace в поле объёма стояла мощность «400 л.с.». "
            "Машина электрическая, литража у неё нет, поэтому ячейка очищена. "
            f"Записи ёмкости батареи вместо литража очищены ({fmt_int(log['kwh_instead_of_volume'])}). "
            f"Крупный литраж грузовиков, до {fmt_num(summary['engine_max'], 1)} л, сохранён как объём двигателя.",
        ),
        (
            "p",
            "Регион и область приведены к регистру, в котором каждое слово начинается с заглавной буквы. «ЭКСПОРТ» стал «Экспорт»: это канал отгрузки, а не область Казахстана, и в долях его видно отдельно. "
            "В финале дата имеет тип datetime, а топливо, коробка, привод, сегмент 2013 и класс 2013 — категориальный тип category. "
            "Пропуски, которые нельзя восстановить из соседнего поля, в файле остались пропусками. "
            f"Пустой объём — у {fmt_pct(summary['engine_missing_share'])} строк, пустое топливо, коробка и привод тоже сохранены как пустые, чтобы не раздувать бензин и автомат чужими строками.",
        ),
        ("h1", "Выводы анализа рынка и позиции автоцентра «Меркур Авто»"),
        (
            "p",
            f"За январь–сентябрь 2019 года уникальные строки дают {fmt_int(summary['units'])} автомобилей и {fmt_usd(summary['revenue'])} выручки. "
            f"Средний чек рынка — {fmt_int(summary['avg_check'])} USD, медианная цена строки — {fmt_int(summary['median_price'])} USD. "
            f"Средняя цена строки ({fmt_int(summary['mean_price'])} USD) выше медианы: правый хвост образуют премиум и коммерческая техника, "
            f"диапазон цен — от {fmt_int(summary['price_min'])} до {fmt_int(summary['price_max'])} USD. "
            f"Медианный объём двигателя — {fmt_num(summary['engine_median'], 1)} л. "
            f"Год выпуска в основном {summary['production_year_mode']}: на него приходится {fmt_pct(summary['production_year_mode_share'])} штук, более ранние машины — склад, а не ошибка даты.",
        ),
        (
            "p",
            f"Спрос внутри девяти месяцев неровный. Меньше всего машин продано в {MONTH_IN[summary['trough_units_month']]} "
            f"({fmt_int(summary['trough_units'])} шт.), пик штук — в {MONTH_IN[summary['peak_units_month']]} ({fmt_int(summary['peak_units'])} шт.). "
            f"Пик выручки приходится на {MONTH_NOM[summary['peak_revenue_month']]} ({fmt_usd(summary['peak_revenue'])}). "
            "Для плана закупок это уже рабочий ритм: зимние месяцы в этом окне слабее лета, и склад под пик нужно собирать заранее.",
        ),
        (
            "p",
            f"Рынок по брендам концентрированный. Первые три — {brands[0]['name']} ({fmt_pct(brands[0]['unit_share'])} штук), "
            f"{brands[1]['name']} ({fmt_pct(brands[1]['unit_share'])}) и {brands[2]['name']} ({fmt_pct(brands[2]['unit_share'])}) — "
            f"вместе закрывают {fmt_pct(top3_units)} продаж в штуках. "
            f"По компаниям-продавцам та же картина: {companies[0]['name']}, {companies[1]['name']} и {companies[2]['name']} "
            f"дают {fmt_pct(top3_companies)} штук. «Меркур Авто» в этот круг по объёму не входит, и сравнивать его с Toyota Motor Kazakhstan по числу машин бессмысленно. "
            f"Самые массовые модели — {summary['models'][0]['name']} и {summary['models'][1]['name']}.",
        ),
        (
            "p",
            f"География стянута в два города. {regions[0]['name']} даёт {fmt_pct(regions[0]['unit_share'])} штук, "
            f"{regions[1]['name']} — {fmt_pct(regions[1]['unit_share'])}. "
            f"{domestic_sentence} "
            f"По сегментам лидируют «{market_segment}» — {fmt_pct(market_segment_share)} штук. "
            f"{fuel_sentence} Там, где коробка указана ({fmt_pct(summary['transmission_coverage'])} штук), "
            f"автомат занимает {fmt_pct(auto_share)}, механика — {fmt_pct(manual_share)}.",
        ),
        (
            "p",
            f"Оптовый хвост заметно двигает штуки. Сделки от 10 автомобилей — это {fmt_pct(summary['bulk_unit_share'])} рынка. "
            f"Крайняя точка — {largest['quantity']} шт. {largest['brand']} {largest['model']} ({largest['company']}). "
            "Для таксопарка и корпоративного контракта такая строка нормальна, для портрета розницы — нет. "
            "Поэтому средний чек ниже везде считается как выручка, делённая на число машин, а рядом приводится медианная цена: она меньше зависит от опта.",
        ),
        (
            "p",
            f"«Меркур Авто» в данных записан как Mercur Auto, вариант Mercur Autos приведён к тому же имени. "
            f"Это {fmt_int(mercur['deals'])} уникальных строк, {fmt_int(mercur['units'])} автомобилей и {fmt_usd(mercur['revenue'])}. "
            f"Доля в штуках — {fmt_pct(mercur['unit_share'])}, доля в выручке — {fmt_pct(mercur['revenue_share'])}. "
            f"Средний чек центра {fmt_int(mercur['avg_check'])} USD против {fmt_int(summary['avg_check'])} USD по рынку, "
            f"в {fmt_num(check_ratio, 1)} раза выше, поэтому денежная доля больше штучной. {median_sentence}",
        ),
        (
            "p",
            f"Портфель собран из трёх марок: {brand_bits}. Средний чек внутри портфеля разный: {check_bits}. "
            f"Самые продаваемые модели центра — {model_bits}. "
            f"На рынке Volkswagen центр закрывает {fmt_pct(vw['unit_share'])} штук бренда и {fmt_pct(vw['revenue_share'])} его выручки "
            f"({fmt_int(vw['centre_units'])} из {fmt_int(vw['market_units'])}). "
            f"{channel_phrase('Audi', audi)} {channel_phrase('Porsche', porsche)} "
            "Volkswagen для центра — объём, Audi и Porsche — денежная плотность.",
        ),
        (
            "p",
            f"{segment_sentence} "
            f"География узкая: {mercur['region_count']} регионов из {mercur['market_region_count']}, "
            f"и {fmt_pct(almaty_share)} машин центра приходится на {almaty_name}. "
            f"{gap_sentence}",
        ),
        (
            "p",
            f"Сильные стороны собираются из чека и из положения в марках. Средний чек в {fmt_num(check_ratio, 1)} раза выше рынка "
            f"и держится на Audi и Porsche. {channel_phrase('Audi', audi)} {channel_phrase('Porsche', porsche)} "
            f"Опора на {almaty_name} ({fmt_pct(almaty_share)} машин центра) совпадает с городом, где дорогие продажи набирают объём.",
        ),
        (
            "p",
            f"Слабые стороны видны в тех же разрезах. Доля в штуках — {fmt_pct(mercur['unit_share'])}: отчёт только по количеству машин показывает центр меньше, чем его вклад в выручку. "
            f"Продажи собраны в {mercur['region_count']} регионах, и {fmt_pct(almaty_share)} машин сидит в {almaty_name}: просадка этого города бьёт по всей компании. "
            f"Внутри портфеля Volkswagen даёт {fmt_pct(next(item['unit_share'] for item in centre_brands if item['name'] == 'Volkswagen'))} собственных штук. "
            "Audi и Porsche держат маржу и не заменяют Volkswagen по числу машин. "
            f"Рядом рынок широко берёт внедорожники ({fmt_pct(suv_share)} штук), B-класс ({fmt_pct(b_share)}) и компактные SUV ({fmt_pct(compact_suv_share)}). "
            "В этой полке центр почти не стоит, и расти тем же ассортиментом, что Lada и Hyundai, ему нечем.",
        ),
        (
            "p",
            f"Для менеджмента из этого следуют три практических упора. Первый — в отчёте держать рядом штуки, выручку и средний чек: медиана центра ниже рынка, среднее выше, и одна цифра эту развилку прячет. "
            f"Второй — растить Audi и Porsche в городах, где премиум уже покупают без участия центра, и мерить новую точку маржой, а не числом {lead_model}. "
            f"Третий — держать базу в {almaty_name} как опору и отдельно закладывать риск одного города и одной марки. "
            "Массовый B-класс и компактные кроссоверы остаются полем других игроков: заход туда ради доли в штуках разменивает рабочий средний чек.",
        ),
        ("h1", "Ссылка на код"),
        (
            "p",
            "Автоматическая очистка собрана в скрипте clean_and_analyze.py, он лежит рядом с исходным autokz2019.csv. "
            "Запуск из каталога проекта: python clean_and_analyze.py. Скрипт сам читает сырой файл и записывает очищенный датасет autokz2019_clean.csv "
            "(UTF-8, разделитель — запятая, десятичная точка), графики в папку figures и этот отчёт. Ручной правки таблицы между запуском и готовым файлом нет. "
            "Для поля «ссылка на код» нужен адрес, по которому ревьюер откроет скрипт: файл достаточно выложить рядом с отчётом и подставить полученный URL. "
            "Итоговый датасет — файл autokz2019_clean.csv. Ноутбук autokz2019.ipynb — дополнительный разбор тех же шагов по ячейкам.",
        ),
    ]
    return blocks


def render_report(summary: dict, charts: dict[str, Path]) -> None:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    blocks = build_narrative(summary)
    title = blocks[0][1]
    subtitle = blocks[1][1]
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(4)
    _add_text(title_p, title, size=16, bold=True, color=(0x1F, 0x4E, 0x79))
    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_p.paragraph_format.space_after = Pt(12)
    _add_text(sub_p, subtitle, size=12, italic=True, color=(0x55, 0x55, 0x55))

    inserted_market_table = False
    inserted_mercur_table = False
    for kind, text in blocks[2:]:
        if kind == "h1":
            add_heading_styled(doc, text, 1)
            continue
        add_body(doc, text)
        if (not inserted_market_table) and text.startswith("Рынок по брендам"):
            add_table(
                doc,
                ["Бренд", "Штук", "Доля штук", "Выручка", "Доля выручки"],
                [
                    [
                        item["name"],
                        fmt_int(item["units"]),
                        fmt_pct(item["unit_share"]),
                        fmt_usd(item["revenue"]),
                        fmt_pct(item["revenue_share"]),
                    ]
                    for item in summary["brands"][:8]
                ],
            )
            add_caption(doc, "Таблица 1. Крупнейшие бренды, уникальные строки, январь–сентябрь 2019")
            doc.add_picture(str(charts["monthly"]), width=Cm(16.2))
            add_caption(doc, "Рисунок 1. Помесячные продажи в штуках. Оранжевым отмечен пиковый месяц.")
            doc.add_picture(str(charts["brands"]), width=Cm(16.2))
            add_caption(doc, "Рисунок 2. Восемь крупнейших брендов по числу автомобилей.")
            inserted_market_table = True
        if (not inserted_mercur_table) and text.startswith("«Меркур Авто»"):
            mercur = summary["mercur"]
            add_table(
                doc,
                ["Показатель", "Рынок", "Меркур Авто"],
                [
                    ["Продажи, шт.", fmt_int(summary["units"]), fmt_int(mercur["units"])],
                    ["Выручка", fmt_usd(summary["revenue"]), fmt_usd(mercur["revenue"])],
                    ["Доля штук", "100%", fmt_pct(mercur["unit_share"])],
                    ["Доля выручки", "100%", fmt_pct(mercur["revenue_share"])],
                    ["Средний чек, USD", fmt_int(summary["avg_check"]), fmt_int(mercur["avg_check"])],
                    ["Медианная цена, USD", fmt_int(summary["median_price"]), fmt_int(mercur["median_price"])],
                ],
            )
            add_caption(doc, "Таблица 2. «Меркур Авто» на фоне всего рынка уникальных строк")
            doc.add_picture(str(charts["mercur"]), width=Cm(16.2))
            add_caption(doc, "Рисунок 3. Средний чек и доля центра внутри Volkswagen, Audi и Porsche.")
            inserted_mercur_table = True

    doc.save(REPORT_DOCX)
    preview = []
    for paragraph in doc.paragraphs:
        if paragraph.text.strip():
            preview.append(paragraph.text.strip())
    PREVIEW_TXT.write_text("\n\n".join(preview), encoding="utf-8")


def main() -> None:
    raw = load_raw()
    print_overview(raw)
    clean_df, log = clean(raw)
    clean_df.to_csv(CLEAN_CSV, index=False, encoding="utf-8-sig")
    summary = analyze(clean_df, log)
    charts = save_charts(clean_df, summary)
    SUMMARY_JSON.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    render_report(summary, charts)

    niva = clean_df[
        clean_df["brand"].astype(str).str.casefold().eq("chevrolet")
        & clean_df["model"].astype(str).str.casefold().eq("niva")
    ]
    if not np.allclose(niva["engine_volume_l"].dropna().to_numpy(), 1.7):
        raise AssertionError("У Chevrolet Niva остался объём, отличный от 1,7 л")
    if clean_df["engine_volume_l"].dropna().gt(20).any():
        raise AssertionError("В объёме остались значения больше 20 л")
    if not np.issubdtype(clean_df["sale_date"].dtype, np.datetime64):
        raise AssertionError("sale_date не datetime")

    words = len(re.findall(r"\w+", PREVIEW_TXT.read_text(encoding="utf-8"), flags=re.UNICODE))
    PREVIEW_TXT.unlink(missing_ok=True)
    print(f"clean rows: {log['clean_rows']}")
    print(f"units: {summary['units']}  revenue: {summary['revenue']:.0f}")
    print(f"Mercur units: {summary['mercur']['units']}  share: {summary['mercur']['unit_share']:.3%}  revenue share: {summary['mercur']['revenue_share']:.3%}")
    print(f"report words: {words}")
    print(f"csv: {CLEAN_CSV}")
    print(f"report: {REPORT_DOCX}")


if __name__ == "__main__":
    main()
