# -*- coding: utf-8 -*-
"""
Парсер для ТД ТРИО.xlsx
Тип: A - нумерация (1., 2., 3.)
Структура: колонка 1 - название, колонка 2 - единицы, колонка 4 - цена
Начинается с 11 строки
"""
import pandas as pd
import sys
sys.stdout.reconfigure(encoding='utf-8')

def parse(filepath, source_name):
    results = []
    df = pd.read_excel(filepath, header=None)
    
    current_category = "ТД ТРИО"
    
    for i in range(11, len(df)):
        name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ''
        price_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ''
        unit_val = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else ''
        
        if not name_val or str(name_val).strip() == '':
            continue
        
        name = str(name_val).strip()
        
        try:
            price = float(str(price_val).replace(' ', '').replace(',', '.'))
        except:
            price = None
        
        if price is None or price <= 0:
            continue
        
        unit = str(unit_val).strip() if unit_val else "кг"
        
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
    
    input_file = os.path.join(base_dir, "in", "ТД ТРИО.xlsx")
    output_excel = os.path.join(base_dir, "out", "06_td_trio.xlsx")
    output_csv = os.path.join(base_dir, "out", "06_td_trio.csv")
    
    results = parse(input_file, "ТД ТРИО.xlsx")
    print(f"ТД ТРИО.xlsx: {len(results)} товаров")
    
    df = pd.DataFrame(results)
    df.to_csv(output_csv, index=False, encoding='utf-8-sig')
    
    try:
        df.to_excel(output_excel, index=False)
    except PermissionError:
        import time
        timestamp = int(time.time())
        df.to_excel(os.path.join(base_dir, "out", f"06_td_trio_{timestamp}.xlsx"), index=False)
        print(f"Сохранено в 06_td_trio_{timestamp}.xlsx (основной файл занят)")
    else:
        print("Сохранено в out/06_td_trio.xlsx")
    
    print("\nПервые 5 товаров:")
    for r in results[:5]:
        print(f"  {r['name'][:40]} | {r['price']} | {r['unit']}")