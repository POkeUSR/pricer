# -*- coding: utf-8 -*-
"""
Скрипт для формирования Excel-прайса
"""
import pandas as pd
import xlsxwriter

def main():
    # Читаем данные
    input_file = "Final_Catalog_Deduplicated.xlsx"
    output_file = "Price_List_Visual.xlsx"
    
    print("Загрузка данных...")
    df = pd.read_excel(input_file)
    print(f"Загружено {len(df)} записей")
    
    # Сортируем по master_category и master_subcategory
    df = df.sort_values(['master_category', 'master_subcategory']).reset_index(drop=True)
    
    # Создаём Excel с xlsxwriter
    workbook = xlsxwriter.Workbook(output_file)
    worksheet = workbook.add_worksheet()
    
    # Форматы
    header_format = workbook.add_format({
        'bold': True,
        'border': 1,
        'align': 'center',
        'valign': 'vcenter',
        'bg_color': '#FFFFFF'
    })
    
    category_format = workbook.add_format({
        'bold': True,
        'bg_color': '#A6A6A6',
        'border': 1,
        'align': 'left',
        'valign': 'vcenter'
    })
    
    subcategory_format = workbook.add_format({
        'bold': True,
        'border': 1,
        'align': 'left',
        'valign': 'vcenter',
        'indent': 1
    })
    
    cell_format = workbook.add_format({
        'border': 1,
        'align': 'left',
        'valign': 'vcenter',
        'text_wrap': True
    })
    
    unit_format = workbook.add_format({
        'border': 1,
        'align': 'center',
        'valign': 'vcenter'
    })
    
    price_format = workbook.add_format({
        'border': 1,
        'align': 'right',
        'valign': 'vcenter',
        'num_format': '#,##0.00'
    })
    
    # Ширина колонок
    worksheet.set_column('A:A', 80)  # НАИМЕНОВАНИЕ
    worksheet.set_column('B:B', 15)  # Единицы
    worksheet.set_column('C:C', 15)  # Цена
    
    # Заголовок
    worksheet.write('A1', 'НАИМЕНОВАНИЕ', header_format)
    worksheet.write('B1', 'Единицы', header_format)
    worksheet.write('C1', 'Цена', header_format)
    
    # Счётчик строк
    row = 1
    current_category = None
    current_subcategory = None
    category_counter = {}
    subcategory_counter = {}
    
    # Записываем данные
    for idx, item in df.iterrows():
        cat = item['master_category'] if pd.notna(item['master_category']) else 'Прочее'
        subcat = item['master_subcategory'] if pd.notna(item['master_subcategory']) else 'Прочее'
        
        # Новая категория
        if cat != current_category:
            current_category = cat
            current_subcategory = None
            
            # Счётчик категорий
            if cat not in category_counter:
                category_counter[cat] = 1
                subcategory_counter[cat] = 0
            else:
                category_counter[cat] += 1
                subcategory_counter[cat] = 0
            
            cat_num = f"{category_counter[cat]:02d}. {cat}"
            worksheet.write(row, 0, cat_num, category_format)
            worksheet.write(row, 1, '', category_format)
            worksheet.write(row, 2, '', category_format)
            row += 1
        
        # Новая подкатегория
        if subcat != current_subcategory:
            current_subcategory = subcat
            
            subcategory_counter[cat] += 1
            subcat_num = f"{category_counter[cat]:02d}.{subcategory_counter[cat]:02d}. {subcat}"
            worksheet.write(row, 0, subcat_num, subcategory_format)
            worksheet.write(row, 1, '', subcategory_format)
            worksheet.write(row, 2, '', subcategory_format)
            row += 1
        
        # Товар
        name = item['name'] if pd.notna(item['name']) else ''
        unit = item['unit'] if pd.notna(item['unit']) else ''
        
        # Цена (округляем до 2 знаков)
        try:
            price = round(float(str(item['price']).replace(',', '.').replace(' ', '')), 2) if pd.notna(item['price']) else 0
        except:
            price = 0
        
        worksheet.write(row, 0, name, cell_format)
        worksheet.write(row, 1, unit, unit_format)
        worksheet.write(row, 2, price, price_format)
        row += 1
    
    # Закрепляем первую строку
    worksheet.freeze_panes(1, 0)
    
    workbook.close()
    print(f"\nГотово! Сохранено в: {output_file}")

if __name__ == "__main__":
    main()