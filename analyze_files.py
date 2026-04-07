# -*- coding: utf-8 -*-
"""
Аудит Excel файлов - анализ структуры и содержимого
"""

import sys

# Настройка UTF-8 для вывода
sys.stdout.reconfigure(encoding="utf-8")

import pandas as pd

# Список файлов для анализа
files = [
    "in/Анком.xls",
    "in/АРГО Бакалея.xls",
    "in/АРГО заморозка.xls",
    "in/АРГО ФРОВ.xls",
    "in/Продстар.xlsx",
    "in/ТД ТРИО.xlsx",
    "in/Юпитер Холл.xlsx",
]

results = []


def analyze_file(filepath):
    """Анализ структуры файла"""
    print(f"\n{'=' * 80}")
    print(f"FILE: {filepath}")
    print(f"{'=' * 80}")

    result = {
        "file": filepath,
        "type": "unknown",
        "rows": 0,
        "cols": 0,
        "has_name": False,
        "has_price": False,
        "has_unit": False,
        "has_category": False,
        "empty_rows": 0,
        "merged_cells": "unknown",
        "notes": [],
    }

    try:
        # Читаем файл
        if filepath.endswith(".xls"):
            # Для .xls файлов пробуем разные движки
            try:
                df = pd.read_excel(filepath, header=None, engine="xlrd")
            except:
                df = pd.read_excel(filepath, header=None)
        else:
            df = pd.read_excel(filepath, header=None)

        result["rows"] = df.shape[0]
        result["cols"] = df.shape[1]

        print(f"Размер: {df.shape[0]} строк, {df.shape[1]} колонок")

        # Поиск данных - ищем первую непустую строку с заголовками
        header_row = -1
        for i in range(min(20, len(df))):
            row = df.iloc[i]
            non_null = row.notna().sum()
            if non_null >= 2:  # Строка с хотя бы 2 значениями
                header_row = i
                break

        if header_row >= 0:
            print(f"\nСтрока заголовков: {header_row}")
            headers = []
            for j in range(df.shape[1]):
                val = df.iloc[header_row, j]
                if pd.notna(val):
                    h = str(val).strip()
                    headers.append(h)
                    print(f"  Колонка {j}: {h}")
                else:
                    headers.append(f"Col{j}")

            # Анализ структуры - ищем иерархию
            has_hierarchy = False
            hierarchy_patterns = []

            # Проверяем данные на наличие иерархии (01.01., 1.1, и т.д.)
            for i in range(header_row + 1, min(header_row + 50, len(df))):
                for j in range(min(3, df.shape[1])):
                    val = df.iloc[i, j]
                    if pd.notna(val):
                        val_str = str(val).strip()
                        # Паттерн иерархии: цифры с точками
                        if len(val_str) > 0 and len(val_str) < 15:
                            if (
                                val_str.replace(".", "").replace(" ", "").isdigit()
                                and val_str.count(".") >= 1
                            ):
                                has_hierarchy = True
                                hierarchy_patterns.append(val_str[:20])

            if has_hierarchy:
                result["type"] = "Тип A - иерархия (01.01.)"
                print("\n>>> Определен тип A (иерархия в тексте)")
                print(f"    Примеры: {hierarchy_patterns[:5]}")
            else:
                result["type"] = "Тип B - обычная таблица"
                print("\n>>> Определен тип B (обычная таблица)")

            # Поиск полей в заголовках
            header_str = "|".join([h.lower() for h in headers])

            print("\n--- Поиск полей ---")

            # Название товара
            name_keywords = [
                "наименование",
                "товар",
                "продукт",
                "название",
                "позиция",
                "item",
                "name",
                "товары",
                "наименов",
            ]
            for kw in name_keywords:
                if kw in header_str:
                    result["has_name"] = True
                    print(f"  [OK] Название товара: найдено '{kw}'")
                    break

            # Цена
            price_keywords = ["цена", "price", "стоимость", "руб", "грн", "сумма"]
            for kw in price_keywords:
                if kw in header_str:
                    result["has_price"] = True
                    print(f"  [OK] Цена: найдено '{kw}'")
                    break

            # Единицы измерения
            unit_keywords = [
                "ед",
                "единица",
                "упаковк",
                "кг",
                "г",
                "мл",
                "л",
                "шт",
                "unit",
                "вес",
            ]
            for kw in unit_keywords:
                if kw in header_str:
                    result["has_unit"] = True
                    print(f"  [OK] Единицы: найдено '{kw}'")
                    break

            # Категория
            cat_keywords = [
                "категор",
                "группа",
                "раздел",
                "section",
                "category",
                "group",
            ]
            for kw in cat_keywords:
                if kw in header_str:
                    result["has_category"] = True
                    print(f"  [OK] Категория: найдено '{kw}'")
                    break

            # Примеры данных
            print("\n--- Примеры данных ---")
            for i in range(header_row + 1, min(header_row + 8, len(df))):
                row_data = []
                for j in range(min(5, df.shape[1])):
                    val = df.iloc[i, j]
                    if pd.isna(val):
                        row_data.append("-")
                    else:
                        val_str = str(val)[:30].replace("\n", " ")
                        row_data.append(val_str)
                print(f"  Row {i}: {row_data}")

        # Проблемы
        print("\n--- Проблемы ---")

        # Пустые строки
        empty_rows = df.isnull().all(axis=1).sum()
        result["empty_rows"] = empty_rows
        print(f"  Пустых строк: {empty_rows}")

        # Мусорные строки
        junk_count = 0
        for i in range(min(30, len(df))):
            row = df.iloc[i]
            first_vals = [
                str(row.iloc[j]) if pd.notna(row.iloc[j]) else ""
                for j in range(min(3, df.shape[1]))
            ]
            first_vals_str = " ".join(first_vals).lower()
            if any(
                x in first_vals_str
                for x in ["итого", "сумма", "в том", "включ", "без ндс", "ндс", "нкл"]
            ):
                junk_count += 1
        print(f"  Мусорных строк (в т.ч. итоги): {junk_count}")

        # Объединенные ячейки - помечаем как "нужно проверить в Excel"
        result["merged_cells"] = "требует проверки в Excel"
        print("  Объединённые ячейки: требует проверки в Excel")

    except Exception as e:
        print(f"Ошибка: {e}")
        import traceback

        traceback.print_exc()
        result["notes"].append(f"Ошибка чтения: {e}")

    results.append(result)


# Запуск анализа
for f in files:
    analyze_file(f)

# Итоговый отчёт
print(f"\n\n{'=' * 80}")
print("ИТОГОВЫЙ ОТЧЁТ")
print(f"{'=' * 80}")

for r in results:
    print(f"\n{r['file']}")
    print(f"  Тип структуры: {r['type']}")
    print(f"  Размер: {r['rows']}x{r['cols']}")
    print("  Поля:")
    print(f"    - Название товара: {'Есть' if r['has_name'] else 'Нет'}")
    print(f"    - Цена: {'Есть' if r['has_price'] else 'Нет'}")
    print(f"    - Единицы: {'Есть' if r['has_unit'] else 'Нет'}")
    print(f"    - Категория: {'Есть' if r['has_category'] else 'Нет'}")
    print("  Проблемы:")
    print(f"    - Пустых строк: {r['empty_rows']}")
    print(f"    - Объединённые ячейки: {r['merged_cells']}")
