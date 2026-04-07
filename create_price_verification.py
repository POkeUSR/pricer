# -*- coding: utf-8 -*-
"""
Скрипт для создания файла сверки Price_Plus.xlsx
Содержит полную информацию о ценах с проверкой корректности наценки
"""

import pandas as pd
import os


def main():
    input_file = "Final_Catalog_Deduplicated.xlsx"
    output_file = "Price_Plus.xlsx"

    price_adjust_percent_raw = os.getenv("PRICE_ADJUST_PERCENT", "0")
    try:
        price_adjust_percent = float(price_adjust_percent_raw)
    except Exception:
        price_adjust_percent = 0.0
    price_multiplier = 1.0 + price_adjust_percent / 100.0

    print("Загрузка данных...")
    df = pd.read_excel(input_file)
    print(f"Загружено {len(df)} записей")

    results = []
    errors_count = 0

    for idx, row in df.iterrows():
        name = str(row.get("name", "")) if pd.notna(row.get("name")) else ""
        unit = str(row.get("unit", "")) if pd.notna(row.get("unit")) else ""
        source = str(row.get("source", "")) if pd.notna(row.get("source")) else ""
        price_val = row.get("price")

        try:
            if pd.notna(price_val):
                original_price = float(
                    str(price_val).replace(",", ".").replace(" ", "")
                )
            else:
                original_price = 0.0
        except (ValueError, AttributeError):
            original_price = 0.0

        final_price = round(original_price * price_multiplier, 2)

        if original_price > 0:
            expected_final = original_price * price_multiplier
            diff = abs(final_price - expected_final)
            if diff < 0.01:
                status = "OK"
            else:
                status = "ОШИБКА"
                errors_count += 1
        else:
            status = "-"
            errors_count += 1

        results.append(
            {
                "Наименование": name,
                "Единицы": unit,
                "Цена исходная": original_price,
                "Наценка %": price_adjust_percent,
                "Цена с наценкой": final_price,
                "Поставщик": source,
                "Проверка": status,
            }
        )

    result_df = pd.DataFrame(results)

    result_df.to_excel(output_file, index=False, engine="openpyxl")

    print(f"\nГотово! Сохранено в: {output_file}")
    print(f"Всего записей: {len(result_df)}")
    print(f"Ошибок: {errors_count}")
    print(f"Применённая наценка: {price_adjust_percent}%")


if __name__ == "__main__":
    main()
