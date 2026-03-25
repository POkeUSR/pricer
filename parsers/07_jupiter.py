# -*- coding: utf-8 -*-
"""
Парсер для Юпитер Холл.xlsx
Тип: B - обычная таблица
Структура: колонка 4 - название, колонка 17 - цена, колонка 15 - единицы
Начинается с 12 строки
"""
import pandas as pd
import sys
sys.stdout.reconfigure(encoding='utf-8')

def parse(filepath, source_name):
    results = []
    df = pd.read_excel(filepath, header=None)
    
    current_category = "Юпитер Холл"
    current_subcategory = ""
    
    for i in range(17, len(df)):
        name_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ''
        price_val = df.iloc[i, 17] if pd.notna(df.iloc[i, 17]) else ''
        unit_val = df.iloc[i, 15] if pd.notna(df.iloc[i, 15]) else ''
        
        if not name_val or str(name_val).strip() == '':
            continue
        
        name = str(name_val).strip()
        
        # Track category/subcategory
        if name.startswith('01.') or name.startswith('02.') or name.startswith('03.') or \
           name.startswith('04.') or name.startswith('05.') or name.startswith('06.') or \
           name.startswith('07.') or name.startswith('08.') or name.startswith('09.'):
            current_category = name
            current_subcategory = ""
            continue
        elif name.startswith('01.01.') or name.startswith('02.01.') or name.startswith('03.01.'):
            current_subcategory = name
            continue
        elif len(name) < 5:
            continue
        
        try:
            price = float(str(price_val).replace(' ', '').replace(',', '.'))
        except:
            price = None
        
        if price is None or price <= 0:
            continue
        
        unit = str(unit_val).strip() if unit_val else "шт"
        
        results.append({
            'category': current_category,
            'subcategory': current_subcategory,
            'name': name,
            'price': price,
            'unit': unit,
            'source': source_name
        })
    
    return results

if __name__ == "__main__":
    import os
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    input_file = os.path.join(base_dir, "in", "Юпитер Холл.xlsx")
    output_excel = os.path.join(base_dir, "out", "07_jupiter.xlsx")
    output_csv = os.path.join(base_dir, "out", "07_jupiter.csv")
    
    results = parse(input_file, "Юпитер Холл.xlsx")
    print(f"Юпитер Холл.xlsx: {len(results)} товаров")
    
    df = pd.DataFrame(results)
    df.to_csv(output_csv, index=False, encoding='utf-8-sig')
    
    try:
        df.to_excel(output_excel, index=False)
    except PermissionError:
        import time
        timestamp = int(time.time())
        df.to_excel(os.path.join(base_dir, "out", f"07_jupiter_{timestamp}.xlsx"), index=False)
        print(f"Сохранено в 07_jupiter_{timestamp}.xlsx (основной файл занят)")
    else:
        print("Сохранено в out/07_jupiter.xlsx")
    
    print("\nПервые 5 товаров:")
    for r in results[:5]:
        print(f"  {r['name'][:40]} | {r['price']} | {r['unit']}")