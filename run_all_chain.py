# -*- coding: utf-8 -*-
"""
Главный скрипт запуска всей цепочки обработки
"""
import subprocess
import sys

def run_step(name, command):
    print(f"\n{'='*50}")
    print(f"ШАГ: {name}")
    print(f"{'='*50}")
    result = subprocess.run(command, shell=True, cwd='.')
    if result.returncode != 0:
        print(f"Ошибка на шаге: {name}")
        sys.exit(1)
    print(f"Шаг {name} завершён успешно")

def main():
    print("ЗАПУСК ЦЕПОЧКИ ОБРАБОТКИ")
    print("=" * 50)
    
    # Шаг 1: Запуск парсеров
    run_step("1. Парсинг файлов поставщиков", "python parsers/run_all.py")
    
    # Шаг 2: Применение маппинга
    run_step("2. Применение маппинга категорий", "python apply_mapping.py")
    
    # Шаг 3: Дедупликация
    run_step("3. Дедупликация товаров", "python deduplicate.py")
    
    # Шаг 4: Создание визуального прайса
    run_step("4. Создание визуального прайса", "python create_price_list.py")
    
    print("\n" + "=" * 50)
    print("ЦЕПОЧКА ОБРАБОТКИ ЗАВЕРШЕНА")
    print("=" * 50)
    print("\nРезультаты:")
    print("  - parsers/out/all_out.csv")
    print("  - Final_Catalog.xlsx")
    print("  - Final_Catalog_Deduplicated.xlsx")
    print("  - Price_List_Visual.xlsx")

if __name__ == "__main__":
    main()