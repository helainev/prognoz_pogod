#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Программа prognoz_pogod.py:
1. Поиск и проверка доступных сайтов с бесплатным прогнозом погоды без VPN
   (Open-Meteo, MET Norway Yr.no, Open-Meteo GFS, Open-Meteo ICON, RP5.ru, Погода и Климат).
2. Выбор места (по умолчанию: Удмуртская Республика, д. Докша) и геокодирование координат.
3. Получение почасового прогноза погоды (температура воздуха, осадки) на 3 дня
   по разным численным моделям погоды (ECMWF IFS, NOAA GFS, DWD ICON, Best Match).
4. Запись результатов в Excel-таблицу (.xlsx) с отдельными листами по моделям и сводкой.
5. Построение графиков сравнения прогноза температуры и осадков по всем моделям.
6. Подробное логирование всех промежуточных шагов через модуль logging.
"""

import logging
import sys
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import pandas as pd
import requests


# ---------------------------------------------------------------------------
# 1. Настройка логирования
# ---------------------------------------------------------------------------
def setup_logging(log_file: str = "prognoz_pogod.log") -> logging.Logger:
    """Настраивает вывод логов одновременно в консоль и в файл."""
    logger = logging.getLogger("PrognozPogod")
    logger.setLevel(logging.INFO)

    if logger.handlers:
        logger.handlers.clear()

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

    file_handler = logging.FileHandler(log_file, mode="w", encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    return logger


# ---------------------------------------------------------------------------
# 2. Каталог и проверка доступности бесплатных погодных источников без VPN
# ---------------------------------------------------------------------------
WEATHER_SOURCES = [
    {
        "name": "Open-Meteo (Multimodel API: ECMWF, GFS, ICON)",
        "url": "https://api.open-meteo.com/v1/forecast?latitude=56.71&longitude=53.47&hourly=temperature_2m&forecast_days=1",
        "type": "Открытый JSON API без ключа и без VPN",
        "supports_multimodel": True,
    },
    {
        "name": "MET Norway (Yr.no Locationforecast API)",
        "url": "https://api.met.no/weatherapi/locationforecast/2.0/compact?lat=56.71&lon=53.47",
        "type": "Открытый API Норвежского метеоинститута без VPN",
        "supports_multimodel": False,
    },
    {
        "name": "RP5.ru (Расписание Погоды)",
        "url": "https://rp5.ru/",
        "type": "Веб-портал прогнозов погоды (РФ/СНГ) без VPN",
        "supports_multimodel": False,
    },
    {
        "name": "Погода и Климат (pogodaiklimat.ru)",
        "url": "http://www.pogodaiklimat.ru/",
        "type": "Справочно-информационный портал без VPN",
        "supports_multimodel": False,
    },
]

# Модели прогнозирования, доступные через Open-Meteo API
FORECAST_MODELS = {
    "Best_Match": "best_match",
    "ECMWF_IFS": "ecmwf_ifs025",
    "NOAA_GFS": "gfs_seamless",
    "DWD_ICON": "icon_seamless",
}


def discover_available_sources(logger: logging.Logger) -> List[Dict]:
    """Проверяет доступность бесплатных погодных сайтов без VPN."""
    logger.info("=== ЭТАП 1: Поиск и проверка бесплатных погодных сайтов без VPN ===")
    available = []
    headers = {"User-Agent": "PrognozPogodApp/1.0 (Educational Weather Script)"}

    for source in WEATHER_SOURCES:
        name = source["name"]
        url = source["url"]
        try:
            resp = requests.get(url, headers=headers, timeout=8)
            if resp.status_code == 200:
                logger.info(f"[ДОСТУПЕН] {name} — HTTP {resp.status_code} ({source['type']})")
                available.append(source)
            else:
                logger.warning(f"[НЕДОСТУПЕН] {name} — код ответа HTTP {resp.status_code}")
        except requests.RequestException as exc:
            logger.warning(f"[ОШИБКА СЕТИ] {name} — {exc}")

    logger.info(f"Найдено доступных источников: {len(available)} из {len(WEATHER_SOURCES)}")
    return available


# ---------------------------------------------------------------------------
# 3. Выбор места и определение координат (Геокодирование)
# ---------------------------------------------------------------------------
DEFAULT_LOCATION_NAME = "Удмуртская Республика, д. Докша"
# Резервные точные координаты д. Докша (Завьяловский район, Удмуртия)
DEFAULT_COORDS = (56.7161, 53.4753, "д. Докша, Удмуртская Республика, Россия")


def get_location_coordinates(
    location_query: str, logger: logging.Logger
) -> Tuple[float, float, str]:
    """Определяет широту и долготу населенного пункта через геокодер Open-Meteo."""
    logger.info(f"=== ЭТАП 2: Определение координат для места: '{location_query}' ===")

    # Пробуем несколько вариантов запроса для надежного поиска небольших деревень
    search_variants = [location_query]
    if "докша" in location_query.lower():
        search_variants.extend(["Докша Удмуртская", "Докша"])

    geo_url = "https://geocoding-api.open-meteo.com/v1/search"

    for variant in search_variants:
        params = {
            "name": variant,
            "count": 10,
            "language": "ru",
            "format": "json",
        }
        try:
            logger.info(f"Запрос к геокодеру по ключу: '{variant}'...")
            resp = requests.get(geo_url, params=params, timeout=10)
            resp.raise_for_status()
            data = resp.json()
            results = data.get("results", [])

            if results:
                # Ищем совпадение по региону (Удмуртия), если указано
                chosen = results[0]
                for item in results:
                    admin1 = str(item.get("admin1", "")).lower()
                    if "удмурт" in admin1 or "udmurt" in admin1:
                        chosen = item
                        break

                lat = float(chosen["latitude"])
                lon = float(chosen["longitude"])
                full_name = ", ".join(
                    filter(
                        None,
                        [
                            chosen.get("name"),
                            chosen.get("admin1"),
                            chosen.get("country"),
                        ],
                    )
                )
                logger.info(f"Место найдено: {full_name} (широта: {lat}, долгота: {lon})")
                return lat, lon, full_name
        except requests.RequestException as exc:
            logger.warning(f"Ошибка при обращении к геокодеру ('{variant}'): {exc}")

    if "докша" in location_query.lower():
        lat, lon, full_name = DEFAULT_COORDS
        logger.info(
            f"Используются точные встроенные координаты по умолчанию: {full_name} ({lat}, {lon})"
        )
        return lat, lon, full_name

    raise ValueError(f"Не удалось определить координаты для места: {location_query}")


# ---------------------------------------------------------------------------
# 4. Получение прогноза погоды на 3 дня по разным моделям
# ---------------------------------------------------------------------------
def fetch_multimodel_forecast(
    lat: float,
    lon: float,
    days: int,
    logger: logging.Logger,
) -> Dict[str, pd.DataFrame]:
    """Загружает почасовой прогноз температуры и осадков на N дней по разным моделям."""
    logger.info(
        f"=== ЭТАП 3: Загрузка прогноза на {days} дня(ей) по {len(FORECAST_MODELS)} моделям ==="
    )
    api_url = "https://api.open-meteo.com/v1/forecast"
    model_dataframes: Dict[str, pd.DataFrame] = {}

    for model_label, model_code in FORECAST_MODELS.items():
        params = {
            "latitude": lat,
            "longitude": lon,
            "hourly": "temperature_2m,precipitation",
            "models": model_code,
            "forecast_days": days,
            "timezone": "auto",
        }
        logger.info(f"Запрос данных для модели '{model_label}' (код: {model_code})...")
        try:
            resp = requests.get(api_url, params=params, timeout=15)
            resp.raise_for_status()
            payload = resp.json()

            hourly = payload.get("hourly", {})
            times = hourly.get("time", [])
            temps = hourly.get("temperature_2m", [])
            precips = hourly.get("precipitation", [])

            if not times:
                logger.warning(f"Модель '{model_label}' вернула пустой массив данных.")
                continue

            df = pd.DataFrame(
                {
                    "Дата_и_время": pd.to_datetime(times),
                    f"Температура_{model_label}_C": temps,
                    f"Осадки_{model_label}_мм": precips,
                }
            )
            model_dataframes[model_label] = df
            logger.info(
                f"Успешно получено {len(df)} почасовых записей для модели '{model_label}'."
            )
        except requests.RequestException as exc:
            logger.error(f"Сбой при загрузке модели '{model_label}': {exc}")

    if not model_dataframes:
        raise RuntimeError("Не удалось получить данные ни от одной модели погоды.")

    return model_dataframes


# ---------------------------------------------------------------------------
# 5. Объединение данных и сохранение в Excel-таблицу
# ---------------------------------------------------------------------------
def save_forecast_to_excel(
    model_dataframes: Dict[str, pd.DataFrame],
    location_name: str,
    lat: float,
    lon: float,
    output_excel: str,
    logger: logging.Logger,
) -> pd.DataFrame:
    """Объединяет прогнозы разных моделей и записывает их в Excel-файл."""
    logger.info(f"=== ЭТАП 4: Формирование и запись Excel-таблицы '{output_excel}' ===")

    merged_df: Optional[pd.DataFrame] = None
    for model_label, df in model_dataframes.items():
        if merged_df is None:
            merged_df = df.copy()
        else:
            merged_df = pd.merge(merged_df, df, on="Дата_и_время", how="outer")

    assert merged_df is not None
    merged_df = merged_df.sort_values("Дата_и_время").reset_index(drop=True)

    # Расчет средних значений по всем моделям
    temp_cols = [c for c in merged_df.columns if c.startswith("Температура_")]
    precip_cols = [c for c in merged_df.columns if c.startswith("Осадки_")]

    merged_df["Средняя_температура_C"] = merged_df[temp_cols].mean(axis=1).round(2)
    merged_df["Средние_осадки_мм"] = merged_df[precip_cols].mean(axis=1).round(2)

    # Суточная сводка по дням
    daily_df = merged_df.copy()
    daily_df["Дата"] = daily_df["Дата_и_время"].dt.date
    agg_dict = {}
    for col in temp_cols:
        agg_dict[col] = ["min", "max", "mean"]
    for col in precip_cols:
        agg_dict[col] = "sum"

    daily_summary = daily_df.groupby("Дата").agg(agg_dict).round(2)
    daily_summary.columns = [
        f"{col[0]}_{col[1]}" for col in daily_summary.columns
    ]
    daily_summary = daily_summary.reset_index()

    # Информационный лист
    meta_df = pd.DataFrame(
        {
            "Параметр": [
                "Населенный пункт",
                "Широта",
                "Долгота",
                "Источник данных",
                "Модели прогноза",
                "Дата формирования",
            ],
            "Значение": [
                location_name,
                lat,
                lon,
                "Open-Meteo API (бесплатно, без VPN)",
                ", ".join(model_dataframes.keys()),
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ],
        }
    )

    with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        merged_df.to_excel(writer, sheet_name="Почасовой_прогноз_3_дня", index=False)
        daily_summary.to_excel(writer, sheet_name="Суточная_сводка", index=False)
        meta_df.to_excel(writer, sheet_name="О_прогнозе", index=False)

        # Автоподбор ширины столбцов для читаемости
        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            for column_cells in worksheet.columns:
                max_len = max(
                    len(str(cell.value)) if cell.value is not None else 0
                    for cell in column_cells
                )
                col_letter = column_cells[0].column_letter
                worksheet.column_dimensions[col_letter].width = min(max_len + 4, 38)

    logger.info(f"Excel-таблица успешно сохранена в файл: {output_excel}")
    return merged_df


# ---------------------------------------------------------------------------
# 6. Построение графиков прогноза (температура и осадки)
# ---------------------------------------------------------------------------
def plot_forecast_charts(
    merged_df: pd.DataFrame,
    model_names: List[str],
    location_name: str,
    output_image: str,
    logger: logging.Logger,
) -> None:
    """Строит и сохраняет графики сравнения температуры и осадков по моделям."""
    logger.info(f"=== ЭТАП 5: Построение графиков прогноза '{output_image}' ===")

    plt.style.use("seaborn-v0_8-whitegrid")
    fig, (ax_temp, ax_precip) = plt.subplots(
        nrows=2,
        ncols=1,
        figsize=(13, 8),
        sharex=True,
        gridspec_kw={"height_ratios": [2, 1.3]},
    )

    colors = ["#1f77b4", "#d62728", "#2ca02c", "#9467bd", "#ff7f0e"]

    # График 1: Температура воздуха
    for idx, model in enumerate(model_names):
        col_name = f"Температура_{model}_C"
        if col_name in merged_df.columns:
            ax_temp.plot(
                merged_df["Дата_и_время"],
                merged_df[col_name],
                label=f"Модель {model}",
                color=colors[idx % len(colors)],
                linewidth=2,
                marker="o",
                markersize=3,
            )

    ax_temp.axhline(0, color="gray", linestyle="--", linewidth=1, alpha=0.7)
    ax_temp.set_title(
        f"Прогноз погоды на 3 дня по разным моделям — {location_name}",
        fontsize=13,
        fontweight="bold",
        pad=12,
    )
    ax_temp.set_ylabel("Температура воздуха (°C)", fontsize=11)
    ax_temp.legend(loc="best", frameon=True)
    ax_temp.grid(True, linestyle=":", alpha=0.7)

    # График 2: Осадки
    bar_width = 0.03 / max(len(model_names), 1)
    for idx, model in enumerate(model_names):
        col_name = f"Осадки_{model}_мм"
        if col_name in merged_df.columns:
            offset = pd.Timedelta(hours=(idx - len(model_names) / 2) * 0.2)
            ax_precip.bar(
                merged_df["Дата_и_время"] + offset,
                merged_df[col_name],
                width=bar_width * 18,
                label=f"Осадки ({model})",
                color=colors[idx % len(colors)],
                alpha=0.75,
            )

    ax_precip.set_ylabel("Осадки (мм/ч)", fontsize=11)
    ax_precip.set_xlabel("Дата и местное время", fontsize=11)
    ax_precip.legend(loc="best", frameon=True)
    ax_precip.grid(True, linestyle=":", alpha=0.7)

    # Форматирование оси времени
    ax_precip.xaxis.set_major_formatter(mdates.DateFormatter("%d.%m %H:%M"))
    ax_precip.xaxis.set_major_locator(mdates.HourLocator(interval=6))
    plt.xticks(rotation=30, ha="right")

    plt.tight_layout()
    plt.savefig(output_image, dpi=150)
    plt.close(fig)
    logger.info(f"Графики прогноза успешно сохранены в файл: {output_image}")


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------
def main() -> None:
    logger = setup_logging("prognoz_pogod.log")
    logger.info("Запуск программы сбора и анализа прогноза погоды.")

    try:
        # 1. Поиск и проверка доступности сайтов без VPN
        available_sources = discover_available_sources(logger)
        if not available_sources:
            logger.error("Ни один погодный сайт не доступен. Проверьте подключение к интернету.")
            return

        # 2. Выбор места (по умолчанию: Удмуртская Республика, д. Докша)
        print(f"\nВведите населенный пункт (Enter для значения по умолчанию: '{DEFAULT_LOCATION_NAME}'):")
        try:
            user_input = input("> ").strip()
        except EOFError:
            user_input = ""

        location_query = user_input if user_input else DEFAULT_LOCATION_NAME
        logger.info(f"Выбранное пользователем место: '{location_query}'")

        lat, lon, resolved_name = get_location_coordinates(location_query, logger)

        # 3. Получение прогноза погоды на 3 дня разными моделями
        model_dataframes = fetch_multimodel_forecast(
            lat=lat,
            lon=lon,
            days=3,
            logger=logger,
        )

        # 4. Запись результатов в Excel
        excel_filename = "prognoz_pogod_3days.xlsx"
        merged_df = save_forecast_to_excel(
            model_dataframes=model_dataframes,
            location_name=resolved_name,
            lat=lat,
            lon=lon,
            output_excel=excel_filename,
            logger=logger,
        )

        # 5. Построение графиков
        chart_filename = "prognoz_pogod_3days.png"
        plot_forecast_charts(
            merged_df=merged_df,
            model_names=list(model_dataframes.keys()),
            location_name=resolved_name,
            output_image=chart_filename,
            logger=logger,
        )

        logger.info("=== ВСЕ ЭТАПЫ УСПЕШНО ЗАВЕРШЕНЫ ===")
        logger.info(f"Результаты: таблица '{excel_filename}', график '{chart_filename}', лог 'prognoz_pogod.log'.")

    except Exception as error:
        logger.exception(f"Критическая ошибка выполнения программы: {error}")


if __name__ == "__main__":
    main()
