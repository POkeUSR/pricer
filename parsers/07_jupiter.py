# -*- coding: utf-8 -*-
"""
Парсер для Юпитер Холл.xlsx
Устойчивый к грязным данным с универсальным определением категорий
"""
import pandas as pd
import sys
import re
sys.stdout.reconfigure(encoding='utf-8')

def clean_text(text):
    """Очистка текста: убираем переносы строк, лишние пробелы"""
    if pd.isna(text):
        return ""
    text = str(text)
    # Убираем переносы строк
    text = text.replace('\n', ' ').replace('\r', ' ')
    # Убираем двойные пробелы
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def parse_price(price_val):
    """Конвертация цены в float"""
    if pd.isna(price_val):
        return None
    try:
        # Удаляем пробелы, заменяем запятую на точку
        price_str = str(price_val).replace(' ', '').replace(',', '.')
        price = float(price_str)
        return price if price > 0 else None
    except (ValueError, TypeError):
        return None


def clean_category_name(text):
    """Очистка названия категории: убираем префикс "01. " и т.д."""
    text = clean_text(text)
    # Убираем все паттерны вида "YY. " или "YY.YY. " или "YY.YY " в начале
    # Повторяем несколько раз чтобы убрать вложенные паттерны
    for _ in range(5):
        text = re.sub(r'^\d{1,2}\.\d{0,2}\.?', '', text)
    return text.strip()


def is_category(text):
    """Проверка: строка это категория (например "01. ..." или "02. ...")"""
    return bool(re.match(r'^\d{2}\.\s*', text))


def is_subcategory(text):
    """Проверка: строка это подкатегория (например "01.01. ...")"""
    return bool(re.match(r'^\d{2}\.\d{2}\.\s*', text))


def is_valid_row(name, price):
    """Проверка валидности строки товара"""
    # Имя слишком короткое - пропускаем
    if len(name) < 5:
        return False
    # Нет цены или цена <= 0 - пропускаем
    if price is None or price <= 0:
        return False
    return True


def get_safe_value(df, row_idx, col_idx, default=""):
    """Безопасное получение значения из DataFrame"""
    try:
        if row_idx >= len(df):
            return default
        if col_idx >= df.shape[1]:
            return default
        val = df.iloc[row_idx, col_idx]
        return val if pd.notna(val) else default
    except:
        return default


def parse(filepath, source_name):
    results = []
    df = pd.read_excel(filepath, header=None)
    
    current_category = "Юпитер Холл"
    current_subcategory = ""
    
    # Счетчики для логирования
    total_rows = 0
    skipped_empty = 0
    skipped_short = 0
    skipped_no_price = 0
    processed = 0
    
    for i in range(15, len(df)):
        total_rows += 1
        
        # Безопасное получение значений
        name_raw = get_safe_value(df, i, 4, "")
        price_raw = get_safe_value(df, i, 17, None)
        unit_raw = get_safe_value(df, i, 15, "")
        
        # Очищаем name
        name = clean_text(name_raw)
        
        # Пропускаем пустые имена
        if not name:
            skipped_empty += 1
            continue
        
        # Пропускаем слишком короткие имена (вероятно не товар)
        if len(name) < 5:
            skipped_short += 1
            continue
        
        # Проверяем на категорию
        if is_category(name):
            current_category = clean_category_name(name)
            current_subcategory = ""  # Сброс подкатегории при новой категории
            continue
        
        # Проверяем на подкатегорию
        if is_subcategory(name):
            current_subcategory = clean_category_name(name)
            continue
        
        # Обрабатываем цену
        price = parse_price(price_raw)
        
        # Пропускаем строки без валидной цены
        if price is None:
            skipped_no_price += 1
            continue
        
        # Обрабатываем unit
        unit = clean_text(unit_raw).lower() if unit_raw else "шт"
        if not unit:
            unit = "шт"
        
        # Проверяем валидность строки
        if not is_valid_row(name, price):
            continue
        
        processed += 1
        
        results.append({
            'category': current_category,
            'subcategory': current_subcategory,
            'name': name,
            'price': price,
            'unit': unit,
            'source': source_name
        })
    
    # Логирование
    print(f"Логирование:")
    print(f"  Всего обработано строк: {total_rows}")
    print(f"  Пропущено (пустое имя): {skipped_empty}")
    print(f"  Пропущено (короткое имя): {skipped_short}")
    print(f"  Пропущено (нет цены): {skipped_no_price}")
    print(f"  Успешно обработано: {processed}")
    
    return results


if __name__ == "__main__":
    import os
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    input_file = os.path.join(base_dir, "in", "Юпитер Холл.xlsx")
    output_excel = os.path.join(base_dir, "out", "07_jupiter.xlsx")
    output_csv = os.path.join(base_dir, "out", "07_jupiter.csv")
    
    results = parse(input_file, "Юпитер Холл.xlsx")
    print(f"\nЮпитер Холл.xlsx: {len(results)} товаров")
    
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
        print(f"  [{r['category'][:20]}] [{r['subcategory'][:20]}] {r['name'][:30]} | {r['price']} | {r['unit']}")

