# -*- coding: utf-8 -*-
"""
Скрипт для применения маппинга категорий и сохранения в Excel
"""

import pandas as pd
import json
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def main():
    # Читаем CSV
    csv_file = "parsers/out/all_out.csv"
    mapping_file = "mapping.json"
    output_file = "Final_Catalog.xlsx"

    print("Загрузка CSV...")
    df = pd.read_csv(csv_file, encoding="utf-8-sig")
    print(f"Загружено {len(df)} записей")

    # Читаем маппинг
    print("Загрузка маппинга...")
    with open(mapping_file, "r", encoding="utf-8") as f:
        mapping = json.load(f)
    print(f"Загружено {len(mapping)} правил маппинга")

    # Заполняем пустой subcategory значением "Нет"
    df["subcategory"] = df["subcategory"].fillna("Нет")

    # Создаем ключ для маппинга
    df["mapping_key"] = df["category"] + " | " + df["subcategory"]

    # Применяем маппинг
    def get_master_category(key):
        if key in mapping:
            return mapping[key]["master_cat"]
        return "Прочее"

    def get_master_subcategory(key):
        if key in mapping:
            return mapping[key]["master_sub"]
        return "Прочее"

    print("Применение маппинга...")
    df["master_category"] = df["mapping_key"].apply(get_master_category)
    df["master_subcategory"] = df["mapping_key"].apply(get_master_subcategory)

    # Удаляем временную колонку
    df = df.drop("mapping_key", axis=1)

    # Переупорядочиваем колонки
    columns_order = [
        "master_category",
        "master_subcategory",
        "category",
        "subcategory",
        "name",
        "price",
        "unit",
        "source",
    ]
    df = df[columns_order]

    # Сохраняем в Excel
    print(f"Сохранение в {output_file}...")
    df.to_excel(output_file, index=False, engine="openpyxl")

    # Настраиваем ширину колонок и закрепляем верхнюю строку
    print("Настройка Excel...")
    wb = load_workbook(output_file)
    ws = wb.active

    # Закрепляем верхнюю строку
    ws.freeze_panes = "A2"

    # Автоматическая ширина колонок
    for column in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)  # Ограничиваем максимальную ширину
        ws.column_dimensions[column_letter].width = adjusted_width

    # Жирный шрифт для заголовков
    for cell in ws[1]:
        cell.font = Font(bold=True)

    wb.save(output_file)

    print(f"\nГотово! Файл сохранен: {output_file}")
    print(f"Всего записей: {len(df)}")
    print(f"Уникальных master_category: {df['master_category'].nunique()}")


if __name__ == "__main__":
    main()
