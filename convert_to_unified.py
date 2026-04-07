# -*- coding: utf-8 -*-
"""
ЭТАП 2: Конвертация всех файлов в единый формат
Формат: category, subcategory, name, price, unit, source
"""

import sys

sys.stdout.reconfigure(encoding="utf-8")
import pandas as pd


def safe_read_excel(filepath):
    """Чтение Excel с автоматическим определением кодировки"""
    try:
        # Пробуем читать как есть
        df = pd.read_excel(filepath, header=None, engine="xlrd")
        return df
    except:
        try:
            df = pd.read_excel(filepath, header=None)
            return df
        except Exception as e:
            print(f"Ошибка чтения {filepath}: {e}")
            return None


def fix_encoding(text):
    """Исправление кодировки cp1251 -> utf-8"""
    if pd.isna(text):
        return ""
    text = str(text)
    try:
        # Пробуем декодировать из latin-1 если есть ошибки
        return text.encode("latin-1").decode("cp1251")
    except:
        return text


def process_argo_bakaleya(filepath, source_name):
    """АРГО Бакалея - иерархия через отступы"""
    df = safe_read_excel(filepath)
    if df is None:
        return []
    results = []

    current_category = ""
    current_subcategory = ""

    for i in range(11, len(df)):
        name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
        price_val = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else ""
        unit_val = df.iloc[i, 3] if pd.notna(df.iloc[i, 3]) else ""

        if not name_val or str(name_val).strip() == "":
            continue

        text = str(name_val).strip()
        indent = len(text) - len(text.lstrip())
        level = indent // 4

        clean_name = text.lstrip(" \t")

        try:
            price = float(str(price_val).replace(" ", "").replace(",", "."))
        except:
            price = None

        if price is None or price <= 0:
            if level == 0:
                current_category = clean_name
                current_subcategory = ""
            elif level == 1:
                current_subcategory = clean_name
            continue

        unit = str(unit_val).strip() if unit_val else "шт"

        results.append(
            {
                "category": current_category,
                "subcategory": current_subcategory,
                "name": clean_name,
                "price": price,
                "unit": unit,
                "source": source_name,
            }
        )

    return results


def process_argo_zamorozka(filepath, source_name):
    """АРГО заморозка - обычная таблица"""
    df = safe_read_excel(filepath)
    if df is None:
        return []
    results = []

    current_category = "АРГО Заморозка"
    current_subcategory = ""

    for i in range(11, len(df)):
        name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
        price_val = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else ""
        unit_val = df.iloc[i, 3] if pd.notna(df.iloc[i, 3]) else ""

        if not name_val or str(name_val).strip() == "":
            continue

        text = str(name_val).strip()
        indent = len(text) - len(text.lstrip())
        level = indent // 4

        clean_name = text.lstrip(" \t")

        try:
            price = float(str(price_val).replace(" ", "").replace(",", "."))
        except:
            price = None

        if price is None or price <= 0:
            if level == 0:
                current_category = clean_name
                current_subcategory = ""
            elif level == 1:
                current_subcategory = clean_name
            continue

        unit = str(unit_val).strip() if unit_val else "шт"

        results.append(
            {
                "category": current_category,
                "subcategory": current_subcategory,
                "name": clean_name,
                "price": price,
                "unit": unit,
                "source": source_name,
            }
        )

    return results


def process_argo_frov(filepath, source_name):
    """АРГО ФРОВ - иерархия через отступы"""
    df = safe_read_excel(filepath)
    if df is None:
        return []
    results = []

    current_category = ""
    current_subcategory = ""

    for i in range(11, len(df)):
        name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
        price_val = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else ""
        unit_val = df.iloc[i, 3] if pd.notna(df.iloc[i, 3]) else ""

        if not name_val or str(name_val).strip() == "":
            continue

        text = str(name_val).strip()
        indent = len(text) - len(text.lstrip())
        level = indent // 4

        clean_name = text.lstrip(" \t")

        try:
            price = float(str(price_val).replace(" ", "").replace(",", "."))
        except:
            price = None

        if price is None or price <= 0:
            if level == 0:
                current_category = clean_name
                current_subcategory = ""
            elif level == 1:
                current_subcategory = clean_name
            continue

        unit = str(unit_val).strip() if unit_val else "шт"

        results.append(
            {
                "category": current_category,
                "subcategory": current_subcategory,
                "name": clean_name,
                "price": price,
                "unit": unit,
                "source": source_name,
            }
        )

    return results


def process_prodstarl(filepath, source_name):
    """Продстар - иерархия через заголовки"""
    df = pd.read_excel(filepath, header=None)
    results = []

    current_category = ""

    for i in range(2, len(df)):
        name_val = df.iloc[i, 0] if pd.notna(df.iloc[i, 0]) else ""
        price_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""

        if not name_val or str(name_val).strip() == "":
            continue

        name = str(name_val).strip()

        try:
            price = float(str(price_val).replace(" ", "").replace(",", "."))
        except:
            price = None

        if price is None or price <= 0:
            current_category = name
            continue

        unit = "шт"
        if "кг" in name.lower():
            unit = "кг"
        elif "г " in name.lower() or "гр" in name.lower():
            unit = "г"
        elif "л " in name.lower():
            unit = "л"
        elif "мл" in name.lower():
            unit = "мл"

        results.append(
            {
                "category": current_category,
                "subcategory": "",
                "name": name,
                "price": price,
                "unit": unit,
                "source": source_name,
            }
        )

    return results


def process_td_trio(filepath, source_name):
    """ТД ТРИО - нумерация 1., 2., 3."""
    df = pd.read_excel(filepath, header=None)
    results = []

    current_category = "ТД ТРИО"

    for i in range(11, len(df)):
        name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
        price_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ""
        unit_val = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else ""

        if not name_val or str(name_val).strip() == "":
            continue

        name = str(name_val).strip()

        try:
            price = float(str(price_val).replace(" ", "").replace(",", "."))
        except:
            price = None

        if price is None or price <= 0:
            continue

        unit = str(unit_val).strip() if unit_val else "кг"

        results.append(
            {
                "category": current_category,
                "subcategory": "",
                "name": name,
                "price": price,
                "unit": unit,
                "source": source_name,
            }
        )

    return results


def process_jupiter(filepath, source_name):
    """Юпитер Холл - обычная таблица с иерархией в данных"""
    df = pd.read_excel(filepath, header=None)
    results = []

    current_category = ""
    current_subcategory = ""

    for i in range(12, len(df)):
        name_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ""
        price_val = df.iloc[i, 17] if pd.notna(df.iloc[i, 17]) else ""
        unit_val = df.iloc[i, 15] if pd.notna(df.iloc[i, 15]) else ""

        if not name_val or str(name_val).strip() == "":
            continue

        name = str(name_val).strip()

        if (
            name.startswith("01.")
            or name.startswith("02.")
            or name.startswith("03.")
            or name.startswith("04.")
            or name.startswith("05.")
            or name.startswith("06.")
            or name.startswith("07.")
            or name.startswith("08.")
            or name.startswith("09.")
            or name.startswith("10.")
        ):
            current_category = name
            current_subcategory = ""
            continue

        if not any(c.isdigit() for c in name):
            continue

        try:
            p = str(price_val).replace(" ", "").replace(",", ".").replace("=", "")
            price = float(p)
        except:
            price = None

        if price is None or price <= 0:
            continue

        unit = str(unit_val).strip() if unit_val else "шт"

        results.append(
            {
                "category": current_category,
                "subcategory": current_subcategory,
                "name": name,
                "price": price,
                "unit": unit,
                "source": source_name,
            }
        )

    return results


def process_ankom(filepath, source_name):
    """Анком - обычная таблица с исправлением кодировки"""
    df = pd.read_excel(filepath, header=None, engine="xlrd")
    results = []

    current_category = "Анком"

    for i in range(4, len(df)):
        name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
        price_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ""
        unit_val = df.iloc[i, 6] if pd.notna(df.iloc[i, 6]) else ""

        if not name_val or str(name_val).strip() in ["-", ""]:
            continue

        name = fix_encoding(name_val)
        price_clean = str(price_val) if pd.notna(price_val) else ""

        try:
            price = float(str(price_clean).replace(" ", "").replace(",", "."))
        except:
            price = None

        if price is None or price <= 0:
            continue

        unit = fix_encoding(unit_val) if pd.notna(unit_val) else "шт"
        if not unit:
            unit = "шт"

        results.append(
            {
                "category": current_category,
                "subcategory": "",
                "name": name,
                "price": price,
                "unit": unit,
                "source": source_name,
            }
        )

    return results


# Основная обработка
all_results = []

# 1. Анком.xls
print("Обработка Анком.xls...")
all_results.extend(process_ankom("in/Анком.xls", "Анком.xls"))

# 2. АРГО Бакалея.xls
print("Обработка АРГО Бакалея.xls...")
all_results.extend(process_argo_bakaleya("in/АРГО Бакалея.xls", "АРГО Бакалея.xls"))

# 3. АРГО заморозка.xls
print("Обработка АРГО заморозка.xls...")
all_results.extend(
    process_argo_zamorozka("in/АРГО заморозка.xls", "АРГО заморозка.xls")
)

# 4. АРГО ФРОВ.xls
print("Обработка АРГО ФРОВ.xls...")
all_results.extend(process_argo_frov("in/АРГО ФРОВ.xls", "АРГО ФРОВ.xls"))

# 5. Продстар.xlsx
print("Обработка Продстар.xlsx...")
all_results.extend(process_prodstarl("in/Продстар.xlsx", "Продстар.xlsx"))

# 6. ТД ТРИО.xlsx
print("Обработка ТД ТРИО.xlsx...")
all_results.extend(process_td_trio("in/ТД ТРИО.xlsx", "ТД ТРИО.xlsx"))

# 7. Юпитер Холл.xlsx
print("Обработка Юпитер Холл.xlsx...")
all_results.extend(process_jupiter("in/Юпитер Холл.xlsx", "Юпитер Холл.xlsx"))

# Создаём DataFrame и сохраняем
print(f"\nВсего обработано товаров: {len(all_results)}")

df_result = pd.DataFrame(all_results)
df_result.to_excel("out/unified.xlsx", index=False)
df_result.to_csv("out/unified.csv", index=False, encoding="utf-8-sig")

print("Сохранено в out/unified.xlsx и out/unified.csv")

# Вывод статистики по источникам
print("\n=== Статистика по источникам ===")
stats = (
    df_result.groupby("source")
    .agg({"name": "count", "price": "sum"})
    .rename(columns={"name": "count", "price": "sum"})
)
print(stats)
