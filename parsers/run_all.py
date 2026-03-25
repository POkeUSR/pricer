# -*- coding: utf-8 -*-
"""
Скрипт для запуска всех парсеров и объединения результатов в один файл
"""
import os
import sys
import importlib
import pandas as pd

def main():
    # Список парсеров (имена файлов .py без расширения)
    parser_names = [
        "01_ankom",
        "02_argo_bakaleya", 
        "03_argo_zamorozka",
        "04_argo_frov",
        "05_prodstarl",
        "06_td_trio",
        "07_jupiter"
    ]
    
    # Соответствие парсеров и их входных файлов
    input_files = {
        "01_ankom": "in/Анком.xls",
        "02_argo_bakaleya": "in/АРГО Бакалея.xls",
        "03_argo_zamorozka": "in/АРГО заморозка.xls",
        "04_argo_frov": "in/АРГО ФРОВ.xls",
        "05_prodstarl": "in/Продстар.xlsx",
        "06_td_trio": "in/ТД ТРИО.xlsx",
        "07_jupiter": "in/Юпитер Холл.xlsx",
    }
    
    # Определяем директорию, где лежит этот скрипт (parsers/)
    parsers_dir = os.path.dirname(os.path.abspath(__file__))
    sys.path.insert(0, parsers_dir)
    
    all_results = []
    
    for parser_name in parser_names:
        print(f">>> Обработка: {parser_name}")
        try:
            # Динамический импорт модуля
            module = importlib.import_module(parser_name)
            
            # Формируем полный путь к файлу Excel
            input_file = os.path.join(parsers_dir, input_files[parser_name])
            source_name = os.path.basename(input_files[parser_name])
            
            if not os.path.exists(input_file):
                print(f"  [!] Файл не найден: {input_file}")
                continue

            # Вызываем функцию parse из модуля
            results = module.parse(input_file, source_name)
            print(f"  [+] Получено товаров: {len(results)}")
            all_results.extend(results)
            
        except Exception as e:
            print(f"  [!!!] Ошибка в парсере {parser_name}: {e}")
            # Не прерываем общий цикл, идем к следующему парсеру
    
    if not all_results:
        print("\nНет данных для сохранения.")
        return

    print(f"\nИтого собрано товаров: {len(all_results)}")
    
    # Создаем DataFrame
    df = pd.DataFrame(all_results)
    
    # Гарантируем наличие всех нужных колонок (даже если какой-то парсер их не выдал)
    target_columns = ['category', 'subcategory', 'name', 'price', 'unit', 'source']
    for col in target_columns:
        if col not in df.columns:
            df[col] = ""
            
    # Фильтруем и упорядочиваем колонки
    df = df[target_columns]
    
    # Сохраняем в папку parsers/out
    out_dir = os.path.join(parsers_dir, "out")
    os.makedirs(out_dir, exist_ok=True)
    
    output_file = os.path.join(out_dir, "all_out.csv")
    
    # Сохранение
    df.to_csv(output_file, index=False, encoding='utf-8-sig')
    
    # Дополнительно сохраним в Excel для удобства просмотра
    output_excel = os.path.join(out_dir, "all_out.xlsx")
    df.to_excel(output_excel, index=False)
    
    print(f"\nСборка завершена!")
    print(f"Файлы созданы в папке out: \n - {output_file}\n - {output_excel}")

if __name__ == "__main__":
    main()