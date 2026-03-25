# -*- coding: utf-8 -*-
"""
Парсер для Анком.xls
Определение category/subcategory по цветам ячейки:
- #800000 (бордовый) = category
- #c0c0c0 (светло-серый) = subcategory
"""
import pandas as pd
import sys
import xlrd
sys.stdout.reconfigure(encoding='utf-8')

def fix_encoding(text):
    """Исправление кодировки cp1251 -> utf-8"""
    if pd.isna(text):
        return ""
    text = str(text)
    try:
        return text.encode('latin-1').decode('cp1251')
    except:
        return text

def get_cell_color_rgb(book, cell):
    """Получить RGB цвет ячейки"""
    try:
        if cell.xf_index is not None:
            xf = book.xf_list[cell.xf_index]
            bg = xf.background
            color_idx = bg.pattern_colour_index
            if color_idx is not None and color_idx < len(book.colour_map):
                return book.colour_map.get(color_idx)
    except:
        pass
    return None

def rgb_to_hex(rgb):
    """Конвертировать RGB кортеж в hex строку"""
    if rgb:
        return '#{:02x}{:02x}{:02x}'.format(rgb[0], rgb[1], rgb[2])
    return None

def parse(filepath, source_name):
    results = []
    
    # Читаем данные через xlrd с форматированием
    book = xlrd.open_workbook(filepath, formatting_info=True)
    sheet = book.sheet_by_index(0)
    
    # Также читаем через pandas для данных
    df = pd.read_excel(filepath, header=None, engine='xlrd')
    
    category = ""
    subcategory = ""
    
    # Проходим по строкам начиная с 5 (индекс 4)
    for i in range(4, len(df)):
        row_idx = i
        
        # Получаем цвет ячейки в колонке 1 (название)
        cell = sheet.cell(row_idx, 1)
        name = fix_encoding(cell.value).strip() if cell.value else ''
        
        # Получаем цвет
        rgb_color = get_cell_color_rgb(book, cell)
        hex_color = rgb_to_hex(rgb_color)
        
        # Колонка 0 - код
        code_val = df.iloc[i, 0] if pd.notna(df.iloc[i, 0]) else ''
        code = str(code_val).strip() if code_val else ''
        
        # Колонка 4 - цена
        price_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ''
        
        # Колонка 6 - упаковка
        unit_val = df.iloc[i, 6] if pd.notna(df.iloc[i, 6]) else ''
        
        # Пропускаем пустые строки
        if not name or str(name).strip() in ['-', '']:
            continue
        
        # Проверяем цвет ячейки для определения category/subcategory
        if hex_color:
            # Бордовый #800000 - category
            if hex_color.lower() == '#800000':
                category = name
                subcategory = ""
                continue
            # Светло-серый #c0c0c0 - subcategory
            elif hex_color.lower() == '#c0c0c0':
                subcategory = name
                continue
        
        # Если есть код - это товар
        if not code:
            continue
        
        # Пытаемся получить цену
        try:
            price = float(str(price_val).replace(' ', '').replace(',', '.'))
        except:
            continue
        
        if price <= 0:
            continue
        
        unit = fix_encoding(unit_val) if pd.notna(unit_val) else "кг"
        
        results.append({
            'category': category,
            'subcategory': subcategory,
            'name': name,
            'price': price,
            'unit': unit if unit else "кг",
            'source': source_name
        })
    
    return results

if __name__ == "__main__":
    import os
    # Файлы находятся в parsers/in/
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    input_file = os.path.join(base_dir, "in", "Анком.xls")
    output_excel = os.path.join(base_dir, "out", "01_ankom.xlsx")
    output_csv = os.path.join(base_dir, "out", "01_ankom.csv")
    
    results = parse(input_file, "Анком.xls")
    print(f"Анком.xls: {len(results)} товаров")
    
    # Сохраняем промежуточный результат
    df = pd.DataFrame(results)
    
    # Сохраняем в CSV
    df.to_csv(output_csv, index=False, encoding='utf-8-sig')
    
    # Пробуем сохранить в Excel
    try:
        df.to_excel(output_excel, index=False)
    except PermissionError:
        import time
        timestamp = int(time.time())
        df.to_excel(os.path.join(base_dir, "out", f"01_ankom_{timestamp}.xlsx"), index=False)
        print(f"Сохранено в 01_ankom_{timestamp}.xlsx (основной файл занят)")
    else:
        print("Сохранено в out/01_ankom.xlsx")
    
    # Показываем первые 5 строк
    print("\nПервые 5 товаров:")
    for r in results[:5]:
        print(f"  {r['name'][:40]} | {r['price']} | {r['unit']}")
