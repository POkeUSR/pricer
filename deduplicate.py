# -*- coding: utf-8 -*-
"""
Улучшенная дедупликация товаров:
- Нормализация текста
- Учет цены при сравнении
- 3 зоны: match / maybe / no
- Логирование сомнительных случаев
"""

import pandas as pd
import re
from thefuzz import fuzz


# =========================
# НОРМАЛИЗАЦИЯ
# =========================
def normalize(text):
    if pd.isna(text):
        return ""

    text = str(text).lower()
    text = re.sub(r'[^a-zа-я0-9 ]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()

    # стоп-слова
    stopwords = ['новый', 'акция', 'скидка']
    for w in stopwords:
        text = text.replace(w, '')

    return text.strip()


# =========================
# ПАРСИНГ ЦЕНЫ
# =========================
def parse_price(p):
    try:
        return float(str(p).replace(',', '.').replace(' ', ''))
    except:
        return float('inf')


# =========================
# СРАВНЕНИЕ
# =========================
def compare_items(name1, name2, price1, price2):
    name1 = normalize(name1)
    name2 = normalize(name2)

    token_ratio = fuzz.token_set_ratio(name1, name2)

    p1 = parse_price(price1)
    p2 = parse_price(price2)

    if p1 == float('inf') or p2 == float('inf'):
        price_diff = 1
    else:
        price_diff = abs(p1 - p2) / max(p1, p2)

    # Жесткие дубликаты
    if token_ratio > 92 and price_diff < 0.2:
        return "match", token_ratio, price_diff

    # Сомнительные
    if 85 < token_ratio <= 92:
        return "maybe", token_ratio, price_diff

    return "no", token_ratio, price_diff


# =========================
# ДЕДУПЛИКАЦИЯ ГРУППЫ
# =========================
def deduplicate_category(group):
    if len(group) <= 1:
        return group, []

    items = group.to_dict('records')
    unique_items = []
    used_indices = set()
    logs = []

    for i, item in enumerate(items):
        if i in used_indices:
            continue

        similar_group = [item]
        used_indices.add(i)

        for j, other_item in enumerate(items):
            if j <= i or j in used_indices:
                continue

            result, ratio, price_diff = compare_items(
                item['name'],
                other_item['name'],
                item['price'],
                other_item['price']
            )

            if result == "match":
                similar_group.append(other_item)
                used_indices.add(j)

            elif result == "maybe":
                logs.append({
                    "name1": item['name'],
                    "name2": other_item['name'],
                    "price1": item['price'],
                    "price2": other_item['price'],
                    "similarity": ratio,
                    "price_diff": price_diff,
                    "status": "maybe"
                })

        # выбираем самый дешевый
        if len(similar_group) > 1:
            similar_group.sort(key=lambda x: parse_price(x['price']))

        unique_items.append(similar_group[0])

    return pd.DataFrame(unique_items), logs


# =========================
# MAIN
# =========================
def main():
    excel_file = "Final_Catalog.xlsx"
    output_file = "Final_Catalog_Deduplicated.xlsx"
    debug_file = "dedup_debug.xlsx"

    print("Загрузка Excel...")
    df = pd.read_excel(excel_file)
    print(f"Загружено {len(df)} записей")

    result_dfs = []
    total_removed = 0
    all_logs = []

    print("Дедупликация по подкатегориям...")

    for subcategory in df['master_subcategory'].unique():
        if pd.isna(subcategory):
            subcategory = 'Прочее'

        group = df[df['master_subcategory'] == subcategory].copy()
        original_count = len(group)

        deduplicated, logs = deduplicate_category(group)
        new_count = len(deduplicated)

        removed = original_count - new_count

        if removed > 0:
            print(f"{subcategory}: {original_count} -> {new_count} (удалено {removed})")

        total_removed += removed
        result_dfs.append(deduplicated)

        if logs:
            all_logs.extend(logs)

    result_df = pd.concat(result_dfs, ignore_index=True)

    print("\nИТОГ:")
    print(f"Удалено дубликатов: {total_removed}")
    print(f"Осталось товаров: {len(result_df)}")

    print(f"Сохранение в {output_file}...")
    result_df.to_excel(output_file, index=False, engine='openpyxl')

    if all_logs:
        print(f"⚠️ Найдены сомнительные случаи: {len(all_logs)}")
        pd.DataFrame(all_logs).to_excel(debug_file, index=False)
        print(f"Сохранено в {debug_file}")

    print("Готово!")


if __name__ == "__main__":
    main()