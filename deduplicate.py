# -*- coding: utf-8 -*-
"""
Скрипт для дедупликации товаров внутри подкатегорий
Использует thefuzz для определения схожих товаров
"""
import pandas as pd
from thefuzz import fuzz
from thefuzz import process

def are_similar(name1, name2, threshold=85):
    """Определяет, похожи ли два названия товаров"""
    # Прямое сравнение
    ratio = fuzz.ratio(name1.lower(), name2.lower())
    if ratio >= threshold:
        return True
    
    # Частичное сравнение
    partial_ratio = fuzz.partial_ratio(name1.lower(), name2.lower())
    if partial_ratio >= threshold:
        return True
    
    # Токенное сравнение
    token_ratio = fuzz.token_set_ratio(name1.lower(), name2.lower())
    if token_ratio >= threshold:
        return True
    
    return False

def deduplicate_category(group):
    """Удаляет дубликаты внутри группы, оставляя товар с минимальной ценой"""
    if len(group) <= 1:
        return group
    
    items = group.to_dict('records')
    unique_items = []
    used_indices = set()
    
    for i, item in enumerate(items):
        if i in used_indices:
            continue
        
        similar_group = [item]
        used_indices.add(i)
        
        for j, other_item in enumerate(items):
            if j <= i or j in used_indices:
                continue
            
            if are_similar(item['name'], other_item['name']):
                similar_group.append(other_item)
                used_indices.add(j)
        
        # Оставляем только товар с минимальной ценой
        if len(similar_group) > 1:
            # Сортируем по цене (учитываем, что цена может быть строкой)
            try:
                similar_group.sort(key=lambda x: float(str(x['price']).replace(',', '.').replace(' ', '')) if str(x['price']).strip() else float('inf'))
            except:
                similar_group.sort(key=lambda x: str(x['price']))
        
        unique_items.append(similar_group[0])
    
    return pd.DataFrame(unique_items)

def main():
    # Читаем Excel
    excel_file = "Final_Catalog.xlsx"
    output_file = "Final_Catalog_Deduplicated.xlsx"
    
    print("Загрузка Excel...")
    df = pd.read_excel(excel_file)
    print(f"Загружено {len(df)} записей")
    
    # Группируем по master_subcategory и дедуплицируем
    print("Дедупликация по подкатегориям...")
    
    result_dfs = []
    total_removed = 0
    
    for subcategory in df['master_subcategory'].unique():
        if pd.isna(subcategory):
            subcategory = 'Прочее'
        
        group = df[df['master_subcategory'] == subcategory].copy()
        original_count = len(group)
        
        deduplicated = deduplicate_category(group)
        new_count = len(deduplicated)
        
        removed = original_count - new_count
        if removed > 0:
            print(f"  {subcategory}: {original_count} -> {new_count} (удалено {removed})")
        
        total_removed += removed
        result_dfs.append(deduplicated)
    
    # Объединяем результат
    result_df = pd.concat(result_dfs, ignore_index=True)
    
    print(f"\nИтого: удалено {total_removed} дубликатов")
    print(f"Результат: {len(result_df)} записей")
    
    # Сохраняем в Excel
    print(f"Сохранение в {output_file}...")
    result_df.to_excel(output_file, index=False, engine='openpyxl')
    
    print("Готово!")

if __name__ == "__main__":
    main()
