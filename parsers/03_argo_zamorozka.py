# -*- coding: utf-8 -*-
"""
Парсер для АРГО заморозка.xls
Тип: B - обычная таблица
Структура: колонка 1 - название, колонка 2 - цена, колонка 3 - единицы
"""

import pandas as pd
import sys

sys.stdout.reconfigure(encoding="utf-8")


def parse(filepath, source_name):
    results = []
    df = pd.read_excel(filepath, header=None)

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


if __name__ == "__main__":
    import os

    base_dir = os.path.dirname(os.path.abspath(__file__))

    input_file = os.path.join(base_dir, "in", "АРГО заморозка.xls")
    output_excel = os.path.join(base_dir, "out", "03_argo_zamorozka.xlsx")
    output_csv = os.path.join(base_dir, "out", "03_argo_zamorozka.csv")

    results = parse(input_file, "АРГО заморозка.xls")
    print(f"АРГО заморозка.xls: {len(results)} товаров")

    df = pd.DataFrame(results)
    df.to_csv(output_csv, index=False, encoding="utf-8-sig")

    try:
        df.to_excel(output_excel, index=False)
    except PermissionError:
        import time

        timestamp = int(time.time())
        df.to_excel(
            os.path.join(base_dir, "out", f"03_argo_zamorozka_{timestamp}.xlsx"),
            index=False,
        )
        print(f"Сохранено в 03_argo_zamorozka_{timestamp}.xlsx (основной файл занят)")
    else:
        print("Сохранено в out/03_argo_zamorozka.xlsx")

    print("\nПервые 5 товаров:")
    for r in results[:5]:
        print(f"  [{r['category'][:20]}] {r['name'][:30]} | {r['price']} | {r['unit']}")
