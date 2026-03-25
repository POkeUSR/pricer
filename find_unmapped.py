# -*- coding: utf-8 -*-
"""
Скрипт для поиска несопоставленных категорий
"""
import pandas as pd

def main():
    # Читаем Excel
    excel_file = "Final_Catalog.xlsx"
    output_file = "unmapped_categories.txt"
    
    print("Загрузка Excel...")
    df = pd.read_excel(excel_file)
    
    # Фильтруем только "Прочее"
    unmapped = df[df['master_category'] == 'Прочее']
    print(f"Всего записей с 'Прочее': {len(unmapped)}")
    
    # Группируем по category и subcategory
    grouped = unmapped.groupby(['category', 'subcategory'])['name'].apply(list).reset_index()
    print(f"Уникальных несопоставленных пар: {len(grouped)}")
    
    # Формируем результат
    lines = []
    for _, row in grouped.iterrows():
        category = row['category']
        subcategory = row['subcategory'] if pd.notna(row['subcategory']) else 'Нет'
        names = row['name']
        
        # Берем первые 5 названий
        first_5 = names[:5] if len(names) >= 5 else names
        
        line = f"Исходная категория: {category} | Подкатегория: {subcategory}\n"
        line += f"Примеры товаров: {', '.join(first_5)}\n"
        lines.append(line)
    
    # Записываем в файл
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    
    print(f"\nСохранено в: {output_file}")
    print("\n" + "="*60)
    print("Несопоставленные категории:")
    print("="*60)
    print('\n'.join(lines))

if __name__ == "__main__":
    main()
