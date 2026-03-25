# -*- coding: utf-8 -*-
"""
Скрипт для создания сводки по категориям из all_out.csv
"""
import pandas as pd

def main():
    # Читаем CSV файл
    input_file = "parsers/out/all_out.csv"
    output_file = "parsers/out/categories_summary.txt"
    
    df = pd.read_csv(input_file, encoding='utf-8-sig')
    
    print(f"Всего записей: {len(df)}")
    print(f"Уникальных категорий: {df['category'].nunique()}")
    
    # Группируем по category и subcategory
    # Заполняем пустой subcategory значением "(без подкатегории)" для корректной группировки
    df['subcategory'] = df['subcategory'].fillna('(без подкатегории)')
    grouped = df.groupby(['category', 'subcategory'])['name'].apply(list).reset_index()
    
    print(f"Уникальных пар category/subcategory: {len(grouped)}")
    
    # Формируем результат
    lines = []
    for _, row in grouped.iterrows():
        category = row['category']
        subcategory = row['subcategory']
        names = row['name']
        
        # Берем первые 5 названий
        first_5 = names[:5] if len(names) >= 5 else names
        
        # Формируем строку
        subcategory_display = subcategory if subcategory != '(без подкатегории)' else 'Нет'
        line = f"Исходная категория: {category} | Подкатегория: {subcategory_display}\n"
        line += f"Примеры товаров: {', '.join(first_5)}\n"
        lines.append(line)
    
    # Записываем в файл
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    
    print(f"\nСводка создана: {output_file}")
    print(f"Всего пар категорий: {len(lines)}")

if __name__ == "__main__":
    main()
