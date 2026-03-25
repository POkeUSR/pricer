# -*- coding: utf-8 -*-
"""
Парсер для Продстар.xlsx
Тип: A - иерархия через заголовки
Структура: колонка 0 - название, колонка 1 - цена
"""
import pandas as pd
import sys
sys.stdout.reconfigure(encoding='utf-8')

def parse(filepath, source_name):
    results = []
    df = pd.read_excel(filepath, header=None)
    
    current_category = ""
    
    for i in range(2, len(df)):
        name_val = df.iloc[i, 0] if pd.notna(df.iloc[i, 0]) else ''
        price_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ''
        
        if not name_val or str(name_val).strip() == '':
            continue
        
        name = str(name_val).strip()
        
        try:
            price = float(str(price_val).replace(' ', '').replace(',', '.'))
        except:
            price = None
        
        # Если нет цены - это категория
        if price is None or price <= 0:
            current_category = name
            continue
        
        # Определяем единицу измерения по названию
        unit = "шт"
        name_lower = name.lower()
        if 'кг' in name_lower:
            unit = "кг"
        elif 'г ' in name_lower or 'гр' in name_lower:
            unit = "г"
        elif 'л ' in name_lower:
            unit = "л"
        elif 'мл' in name_lower:
            unit = "мл"
        elif 'упак' in name_lower:
            unit = "упак"
        
        results.append({
            'category': current_category,
            'subcategory': "",
            'name': name,
            'price': price,
            'unit': unit,
            'source': source_name
        })
    
    return results

if __name__ == "__main__":
    import os
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    input_file = os.path.join(base_dir, "in", "Продстар.xlsx")
    output_excel = os.path.join(base_dir, "out", "05_prodstarl.xlsx")
    output_csv = os.path.join(base_dir, "out", "05_prodstarl.csv")
    
    results = parse(input_file, "Продстар.xlsx")
    print(f"Продстар.xlsx: {len(results)} товаров")
    
    df = pd.DataFrame(results)
    df.to_csv(output_csv, index=False, encoding='utf-8-sig')
    
    try:
        df.to_excel(output_excel, index=False)
    except PermissionError:
        import time
        timestamp = int(time.time())
        df.to_excel(os.path.join(base_dir, "out", f"05_prodstarl_{timestamp}.xlsx"), index=False)
        print(f"Сохранено в 05_prodstarl_{timestamp}.xlsx (основной файл занят)")
    else:
        print("Сохранено в out/05_prodstarl.xlsx")
    
    print("\nПервые 5 товаров:")
    for r in results[:5]:
        print(f"  [{r['category'][:20]}] {r['name'][:30]} | {r['price']} | {r['unit']}")