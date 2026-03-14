import json
import os
import sys
from typing import Dict, List, Tuple

import pandas as pd
from openpyxl import load_workbook
from rapidfuzz import fuzz, process


INPUT_DIR = "input"
OUTPUT_DIR = "output"
START_FILE = os.path.join(INPUT_DIR, "Старт.xlsx")
REGIONS_FILE = os.path.join(INPUT_DIR, "Номера_регионов.xlsx")

# Столбцы итоговой таблицы (одинаковы для всех методов)
OUTPUT_COLUMNS = ["ЛК", "ГЕО", "Сегмент", "Источник", "Звонки входящие/исходящие"]
FIRST_UNKNOWN_REGION_ID = 1000

# Имена столбцов во входных данных (после read_workbook_strict)
COL_LK = "Личный кабинет"
COL_GEO = "ГЕО"
COL_SEGMENT = "Сегмент"
COL_SOURCE = "Источник"
COL_CALLS = "Звонки входящие/исходящие"


def read_regions() -> pd.DataFrame:
    """
    Читает справочник регионов и пытается найти две колонки:
    - с названием региона (Регион / ГЕО),
    - с числовым идентификатором (ID / Код).
    Устойчива к разным названиям столбцов и кодировкам.
    """
    df = pd.read_excel(REGIONS_FILE)
    # Все заголовки в нижний регистр для поиска по ключевым словам
    cols = {str(c).lower(): c for c in df.columns}

    region_col = None
    id_col = None

    # Если ровно 2 столбца — берём первый как регион, второй как ID
    if len(df.columns) == 2:
        region_col = df.columns[0]
        id_col = df.columns[1]

    # Ищем столбцы по ключевым словам в названии
    for key, orig in cols.items():
        if "регион" in key or "гео" in key:
            region_col = orig
        if "id" == key or key.endswith("_id") or "код" in key:
            id_col = orig

    if region_col is None:
        raise ValueError("Не найден столбец с названием региона в справочнике.")

    # Резерв: если ID не найден по имени — берём второй столбец или числовой
    if id_col is None:
        if len(df.columns) == 2:
            for c in df.columns:
                if c != region_col:
                    id_col = c
                    break

    if id_col is None:
        for c in df.columns:
            if c == region_col:
                continue
            if pd.api.types.is_integer_dtype(df[c]) or pd.api.types.is_numeric_dtype(df[c]):
                id_col = c
                break

    if id_col is None:
        if len(df.columns) >= 2:
            for c in df.columns:
                if c != region_col:
                    id_col = c
                    break

    if id_col is None:
        raise ValueError("Не найден столбец с ID региона в справочнике.")

    df = df[[region_col, id_col]].copy()
    df.columns = ["Регион_исходный", "Регион_ID"]
    return df


def normalize_text(value: str) -> str:
    if pd.isna(value):
        return ""

    text = str(value).strip().lower()

    # убираем типовые префиксы "г.", "обл." и т.п. в начале строки
    for prefix in ["г.", "г ", "город ", "обл.", "обл ", "область "]:
        if text.startswith(prefix):
            text = text[len(prefix) :].strip()

    text = text.replace("  ", " ")

    # обрабатываем типовые постфиксы " обл"/" обл." в конце строки
    if text.endswith(" обл."):
        text = text[: -len(" обл.")].strip() + " область"
    elif text.endswith(" обл"):
        text = text[: -len(" обл")].strip() + " область"

    # Словарь ручных сопоставлений: варианты написания → каноническое название региона.
    # Используется для точного совпадения ДО fuzzy/LLM, чтобы снизить нагрузку и избежать ошибок.
    REGION_ALIASES = {
        # Санкт-Петербург
        "спб": "санкт-петербург",
        "питер": "санкт-петербург",
        "с-пб": "санкт-петербург",
        "санкт петербург": "санкт-петербург",
        "ленинград": "санкт-петербург",
        # Москва
        "москва город": "москва",
        "г москва": "москва",
        # Московская область
        "москва и мо": "московская область",
        "москва мо": "московская область",
        "подмосковье": "московская область",
        # Ростовская область (город Ростов-на-Дону часто указывают как регион)
        "ростов на дону": "ростовская область",
        "ростов-на-дону": "ростовская область",
        # Республики (разговорные названия)
        "татарстан": "республика татарстан",
        "башкортостан": "республика башкортостан",
    }

    if text in REGION_ALIASES:
        text = REGION_ALIASES[text]

    if text:
        text = text[0].upper() + text[1:]

    return text


def log(message: str) -> None:
    try:
        print(message, flush=True)
    except Exception:
        print(message.encode("utf-8", errors="ignore").decode("utf-8", errors="ignore"), flush=True)


def log_section(title: str) -> None:
    """Печатает заголовок секции, разделённый пустыми строками."""
    log("")
    log(title)
    log("")


def _cell_str(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    return text


def read_workbook_strict() -> Tuple[pd.DataFrame, List[str]]:
    """
    Читает книгу Старт.xlsx по жёсткой структуре:
    - A3:A7 — заголовки,
    - B3:B6 — значения для первых четырёх заголовков,
    - B7 и ниже — список значений "Звонки входящие/исходящие".
    На каждый лист формирует одну строку результирующей таблицы.
    При несоответствии структуры добавляет описание проблемы в issues.
    """
    wb = load_workbook(START_FILE, data_only=True)
    issues: List[str] = []
    rows: List[Dict[str, object]] = []

    expected_headers = [COL_LK, COL_GEO, COL_SEGMENT, COL_SOURCE, COL_CALLS]

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        headers = [_cell_str(ws[f"A{r}"].value) for r in range(3, 8)]
        if any(h == "" for h in headers):
            issues.append(f"Лист '{sheet_name}': пустые заголовки в диапазоне A3:A7.")
            continue

        if headers != expected_headers:
            issues.append(
                f"Лист '{sheet_name}': заголовки A3:A7 не совпадают с ожидаемыми. "
                f"Ожидалось: {expected_headers}. Получено: {headers}"
            )
            continue

        values = [_cell_str(ws[f"B{r}"].value) for r in range(3, 7)]
        if any(v == "" for v in values):
            issues.append(f"Лист '{sheet_name}': пустые значения в диапазоне B3:B6.")
            continue

        # Собираем значения звонков из B7 и ниже; останавливаемся после 3 подряд пустых ячеек
        calls: List[object] = []
        r = 7
        empty_streak = 0
        while r <= ws.max_row:
            v = ws[f"B{r}"].value
            if v is None or _cell_str(v) == "":
                empty_streak += 1
                if empty_streak >= 3:  # три пустых подряд — конец блока данных
                    break
                r += 1
                continue
            empty_streak = 0
            calls.append(v)
            r += 1

        if not calls:
            issues.append(f"Лист '{sheet_name}': не найдены данные звонков в B7 и ниже.")
            continue

        row = {
            "Лист": sheet_name,
            COL_LK: values[0],
            COL_GEO: values[1],
            COL_SEGMENT: values[2],
            COL_SOURCE: values[3],
            COL_CALLS: json.dumps(calls, ensure_ascii=False),
        }
        rows.append(row)

    if not rows:
        raise ValueError("Не удалось собрать ни одной строки по структуре листов.")

    df = pd.DataFrame(rows)
    return df, issues


def build_region_dict(regions_df: pd.DataFrame) -> Dict[str, int]:
    """
    Строит словарь "нормализованное название региона" → "ID из справочника".
    Используется всеми тремя методами сопоставления.
    """
    regions_df = regions_df.copy()
    regions_df["Нормализованный_регион"] = regions_df["Регион_исходный"].apply(normalize_text)

    mapping: Dict[str, int] = {}
    for _, row in regions_df.iterrows():
        name = str(row["Нормализованный_регион"])
        rid = int(row["Регион_ID"])
        if not name:
            continue
        if name not in mapping:
            mapping[name] = rid

    return mapping


def build_unified_unknown_mapping(
    df: pd.DataFrame,
    region_mapping: Dict[str, int],
) -> Dict[str, int]:
    """
    Строит единый словарь новых регионов (не из справочника) с ID начиная с 1000.
    Используется всеми методами для согласованной нумерации.
    """
    normalized = df[COL_GEO].apply(normalize_text)
    unknown_names = sorted(
        {n for n in normalized.dropna().unique() if n and n not in region_mapping}
    )
    return {name: FIRST_UNKNOWN_REGION_ID + i for i, name in enumerate(unknown_names)}


def _map_region_to_id(
    name: str,
    region_mapping: Dict[str, int],
    unified_unknown: Dict[str, int],
) -> int:
    """Сопоставляет нормализованное название региона с ID (справочник или новый)."""
    if not name:
        return -1
    if name in region_mapping:
        return region_mapping[name]
    return unified_unknown.get(name, -1)


def _build_result_table(
    df: pd.DataFrame,
    region_id_series: pd.Series,
) -> pd.DataFrame:
    """Собирает итоговую таблицу с нужными столбцами."""
    return pd.DataFrame({
        OUTPUT_COLUMNS[0]: df[COL_LK],
        OUTPUT_COLUMNS[1]: region_id_series.values,
        OUTPUT_COLUMNS[2]: df[COL_SEGMENT],
        OUTPUT_COLUMNS[3]: df[COL_SOURCE],
        OUTPUT_COLUMNS[4]: df[COL_CALLS],
    })


def rule_based_method(
    df: pd.DataFrame,
    region_mapping: Dict[str, int],
    unified_unknown: Dict[str, int],
) -> Tuple[pd.DataFrame, List[Tuple[str, int]]]:
    """
    Метод 1: rule-based.
    Нормализует названия регионов и ищет их в справочнике по точному совпадению.
    Если не найден — берёт ID из unified_unknown.
    """
    df = df.copy()
    df["_norm"] = df[COL_GEO].apply(normalize_text)
    df["_region_id"] = df["_norm"].apply(
        lambda n: _map_region_to_id(n, region_mapping, unified_unknown)
    )
    result = _build_result_table(df, df["_region_id"])

    unknown_used = [
        (name, unified_unknown[name])
        for name in df["_norm"].dropna().unique()
        if name and name not in region_mapping
    ]
    return result, unknown_used


FUZZY_SCORE_THRESHOLD = 85


def fuzzy_matching_method(
    df: pd.DataFrame,
    region_mapping: Dict[str, int],
    unified_unknown: Dict[str, int],
) -> Tuple[pd.DataFrame, List[Tuple[str, int]]]:
    """
    Метод 2: fuzzy matching.
    Ищет наиболее похожий регион в справочнике через rapidfuzz.
    Если сходство ниже порога — берёт ID из unified_unknown.
    """
    df = df.copy()
    df["_norm"] = df[COL_GEO].apply(normalize_text)
    known_names = list(region_mapping.keys())

    def _fuzzy_map(name: str) -> int:
        """Ищет наиболее похожий регион через rapidfuzz; при score >= порога берём его ID."""
        if not name:
            return -1
        if name in region_mapping:
            return region_mapping[name]
        if known_names:
            # WRatio — взвешенное отношение, хорошо для строк разной длины
            best = process.extractOne(name, known_names, scorer=fuzz.WRatio)
            if best:
                best_name, score, _ = best
                if score >= FUZZY_SCORE_THRESHOLD:
                    return region_mapping[best_name]
        return unified_unknown.get(name, -1)

    df["_region_id"] = df["_norm"].apply(_fuzzy_map)
    result = _build_result_table(df, df["_region_id"])

    unknown_used = [
        (name, unified_unknown[name])
        for name in df["_norm"].dropna().unique()
        if name and name in unified_unknown
    ]
    return result, unknown_used


def llm_suggest_region_name(raw_name: str, known_regions: List[str]) -> str:
    """
    Запрашивает у LLM (через OpenAI API) наиболее подходящий регион из списка known_regions
    для исходного названия raw_name. Возвращает выбранное название или пустую строку / UNKNOWN.
    В случае любой ошибки или отсутствия ключа возвращает "".
    """
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        return ""

    try:
        import requests  # type: ignore
    except ImportError:
        return ""

    prompt = (
        "Тебе даётся список регионов (разделены запятыми). "
        "Нужно выбрать один регион из списка, который лучше всего соответствует названию:\n"
        f"Список регионов: {', '.join(known_regions)}\n"
        f"Название для сопоставления: {raw_name}\n"
        "Ответь только одним названием из списка. "
        "Если ни один не подходит, ответь словом UNKNOWN."
    )

    try:
        response = requests.post(
            "https://api.openai.com/v1/chat/completions",
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            },
            json={
                "model": "gpt-4o-mini",
                "messages": [
                    {"role": "system", "content": "Ты помогаешь нормализовать названия регионов."},
                    {"role": "user", "content": prompt},
                ],
                "temperature": 0,
            },
            timeout=20,
        )
        data = response.json()
        text = (
            data.get("choices", [{}])[0]
            .get("message", {})
            .get("content", "")
            .strip()
        )
        return text
    except Exception:
        return ""


def llm_based_method(
    df: pd.DataFrame,
    region_mapping: Dict[str, int],
    unified_unknown: Dict[str, int],
) -> pd.DataFrame:
    """
    Метод 3: LLM-based.
    Для неизвестных регионов запрашивает LLM (OpenAI API).
    Иначе берёт ID из unified_unknown.
    """
    df = df.copy()
    df["_norm"] = df[COL_GEO].apply(normalize_text)
    known_names = list(region_mapping.keys())
    name_to_id: Dict[str, int] = {}

    # Обрабатываем каждый уникальный регион: известные — из справочника, неизвестные — через LLM
    for name in sorted(df["_norm"].dropna().unique()):
        if not name:
            continue
        if name in region_mapping:
            name_to_id[name] = region_mapping[name]
            continue

        # Запрос к LLM: выбрать подходящий регион из списка или вернуть UNKNOWN
        suggested = llm_suggest_region_name(name, known_names)
        suggested_norm = (
            normalize_text(suggested) if suggested and suggested.upper() != "UNKNOWN" else ""
        )

        if suggested_norm and suggested_norm in region_mapping:
            name_to_id[name] = region_mapping[suggested_norm]
        else:
            name_to_id[name] = unified_unknown.get(name, -1)

    df["_region_id"] = df["_norm"].apply(lambda n: name_to_id.get(n, -1) if n else -1)
    return _build_result_table(df, df["_region_id"])


def find_anomalies(df: pd.DataFrame) -> List[str]:
    """Выявляет аномалии в данных (отрицательные значения, пустые, выбросы)."""
    issues: List[str] = []
    calls_col = OUTPUT_COLUMNS[4]
    if calls_col not in df.columns:
        return issues

    col = pd.to_numeric(df[calls_col], errors="coerce")

    negatives = df[col < 0]
    if not negatives.empty:
        issues.append(f"Отрицательные значения звонков: {len(negatives)} строк.")

    missing = df[col.isna()]
    if not missing.empty:
        issues.append(f"Пустые значения звонков: {len(missing)} строк.")

    # Выбросы: значения выше Q3 + 3*IQR (межквартильный размах)
    if col.notna().any():
        q1 = col.quantile(0.25)
        q3 = col.quantile(0.75)
        iqr = q3 - q1
        high = q3 + 3 * iqr  # правило 3-сигма для верхней границы
        outliers = df[col > high]
        if not outliers.empty:
            issues.append(f"Подозрительные выбросы по количеству звонков: {len(outliers)} строк.")

    return issues


def write_report(
    total_sheets: int,
    total_rows: int,
    unique_regions_count: int,
    unknown_regions_all: List[Tuple[str, int]],
    anomalies: List[str],
    region_mapping: Dict[str, int],
) -> None:
    """
    Генерирует финальный текстовый отчёт:
    - общая статистика;
    - список новых регионов с ID и предложениями по сопоставлению;
    - найденные аномалии;
    - рекомендации по улучшению.
    """
    lines: List[str] = []

    # Общая статистика
    lines.append("Отчёт о обработке данных")
    lines.append("")
    lines.append(f"Количество обработанных листов: {total_sheets}")
    lines.append(f"Количество строк в объединённой таблице: {total_rows}")
    lines.append(f"Количество уникальных нормализованных регионов: {unique_regions_count}")
    lines.append("")

    # Новые регионы + предложения по сопоставлению
    if unknown_regions_all:
        lines.append("Регионы, не найденные в справочнике (присвоены новые ID):")
        known_names = list(region_mapping.keys())
        for name, rid in sorted(unknown_regions_all, key=lambda x: x[1]):
            suggestion = "нет предложения"
            if known_names:
                best = process.extractOne(name, known_names, scorer=fuzz.WRatio)
                if best:
                    best_name, score, _ = best
                    # Низкий порог, так как это именно "подсказка", а не автоматическое сопоставление
                    if score >= 60:
                        suggestion = f"возможно: {best_name} (score={score:.2f})"
            lines.append(f"  ID={rid}: {name} | {suggestion}")
    else:
        lines.append("Все регионы найдены в справочнике.")

    lines.append("")
    lines.append("Контроль качества данных:")
    if anomalies:
        for item in anomalies:
            lines.append(f"- {item}")
    else:
        lines.append("- Явных аномалий не обнаружено.")

    # Рекомендации по улучшению процесса
    lines.append("")
    lines.append("Рекомендации по улучшению процесса:")
    lines.append("- Пополнить справочник регионов на основе файла новые_регионы.xlsx.")
    lines.append(
        "- Проверить регионы с низкой похожестью в подсказках и при необходимости "
        "внести дополнительные правила в словарь сопоставлений."
    )
    lines.append(
        "- Для регионов с большими объёмами звонков и аномалиями в данных "
        "рассмотреть дополнительную проверку исходных файлов."
    )

    report_path = os.path.join(OUTPUT_DIR, "отчет_качество_данных.txt")
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main() -> None:
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

    log_section("ШАГ 1. Справочник регионов")
    log("Читаю справочник регионов...")
    regions_df = read_regions()
    region_mapping = build_region_dict(regions_df)
    log(f"Справочник загружен. Уникальных регионов: {len(region_mapping)}.")

    log_section("ШАГ 2. Чтение Excel с данными")
    log("Читаю Excel и проверяю структуру листов...")
    combined_df, structure_issues = read_workbook_strict()
    log(f"Собрано строк (листов): {len(combined_df)}.")
    if structure_issues:
        log(f"Найдено проблем со структурой: {len(structure_issues)}.")
        for line in structure_issues[:20]:
            log(f"- {line}")
        if len(structure_issues) > 20:
            log("- ... (список сокращён, полный будет в отчёте)")

    log_section("ШАГ 3. Формирование единого словаря новых регионов")
    unified_unknown = build_unified_unknown_mapping(combined_df, region_mapping)
    log(f"Новых регионов (не из справочника): {len(unified_unknown)}.")

    log_section("ШАГ 4. Метод 1 — Rule-based")
    result1, _ = rule_based_method(
        combined_df,
        region_mapping,
        unified_unknown,
    )
    path1 = os.path.join(OUTPUT_DIR, "rule_based.xlsx")
    result1.to_excel(path1, index=False)
    log(f"Готово: {path1}")

    log_section("ШАГ 5. Метод 2 — Fuzzy Matching")
    result2, _ = fuzzy_matching_method(
        combined_df,
        region_mapping,
        unified_unknown,
    )
    path2 = os.path.join(OUTPUT_DIR, "fuzzy_matching.xlsx")
    result2.to_excel(path2, index=False)
    log(f"Готово: {path2}")

    log_section("ШАГ 6. Метод 3 — LLM-based")
    log("Если OPENAI_API_KEY не задан, метод работает в упрощённом режиме без обращений к API.")
    result3 = llm_based_method(
        combined_df,
        region_mapping,
        unified_unknown,
    )
    path3 = os.path.join(OUTPUT_DIR, "llm_based.xlsx")
    result3.to_excel(path3, index=False)
    log(f"Готово: {path3}")

    all_unknown = sorted(unified_unknown.items(), key=lambda x: x[1])
    log_section("ШАГ 7. Новые регионы и отчёт")
    if all_unknown:
        unknown_df = pd.DataFrame(all_unknown, columns=["Нормализованный_регион", "Новый_ID"])
        unknown_path = os.path.join(OUTPUT_DIR, "новые_регионы.xlsx")
        unknown_df.to_excel(unknown_path, index=False)
        log(f"Список новых регионов сохранён в: {unknown_path}")

    unique_regions = combined_df[COL_GEO].apply(normalize_text).dropna().unique()

    anomalies = []
    xls = load_workbook(START_FILE, read_only=True)
    write_report(
        total_sheets=len(xls.sheetnames),
        total_rows=len(combined_df),
        unique_regions_count=len(unique_regions),
        unknown_regions_all=all_unknown,
        anomalies=anomalies + structure_issues,
        region_mapping=region_mapping,
    )
    log("Финальный отчёт сохранён в: output/отчет_качество_данных.txt")


if __name__ == "__main__":
    main()

