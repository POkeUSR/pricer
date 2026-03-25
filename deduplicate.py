# -*- coding: utf-8 -*-
import pandas as pd
import re
from thefuzz import fuzz

# =========================
# ГРУППЫ-ИСКЛЮЧЕНИЯ (КОНФЛИКТЫ)
# =========================
# Если товары содержат РАЗНЫЕ слова из ОДНОЙ группы — это разные SKU (100% не дубли)
CONFLICT_GROUPS = [
    
    # Рыба
    {"сардина", "скумбрия", "тунец", "сайра", "шпроты"},
    
    # Макароны
    {"перья", "ракушки", "рожки", "спирали", "вермишель", "спагетти", "улитки"},

    # Сиропы 
    {"банан", "бузина", "ваниль", "вишня", "гренадин", "гуава", "дыня", "банан", "бузина", "ваниль", "гренадин", "гуава", "дыня", "лаванда", "личи", "миндаль", "мята"},
    
    # Рис 
    {"длинный", "круглый", "пропаренный", "басмати"},

    # Овощи
    {"желтый", "красный", "зеленый", "морковь", "свекла", "лук", "чеснок", "картофель"},
    
    # Фрукты, ягоды и основные вкусы (для соков, йогуртов, сиропов)
    {"апельсин", "яблоко", "вишня", "клубника", "малина", "персик", "манго", "лимон", "лайм", 
     "кола", "cola", "тархун", "байкал", "мультифрут", "барбарис", "груша", "дюшес", "банан", 
     "абрикос", "черника", "клюква", "ананас", "грейпфрут", "дыня", "ежевика", "гранат"},
    
    # Специи, соусы и добавки к чипсам/намазкам
    {"бекон", "сыр", "краб", "сметана", "зелень", "лук", "шашлык", "паприка", "стейк", 
     "грибы", "сливочный", "чеснок", "хрен", "татарский", "аджика", "кавказский", "болгарский",
     "орехи", "салями", "трюфель", "инжир", "горчица", "васаби"},
    
    # Бакалея: крупы и зерновые (чтобы не путать булгур, нут и рис)
    {"булгур", "кускус", "нут", "маш", "рис", "греча", "гречневая", "пшено", "чечевица", 
     "фасоль", "манка", "перловка", "ячневая", "пшеничная", "кукурузная"},
    
    # Типы мяса и птицы
    {"говядина", "говяжий", "свинина", "свиной", "курица", "куриный", "индейка", "баранина", "телятина", "гусиный", "утиный"},
    
    # Состояние и форма (важно для теста и специй)
    {"дрожжевое", "бездрожжевое"},
    {"молотый", "целый", "горошек", "дробленый", "нарезка", "филе", "тушка", "голень", "крыло"},
    
    # Напитки
    {"газ", "негазированная", "н/газ", "газированная"}
]

# =========================
# ИЗВЛЕЧЕНИЕ АТРИБУТОВ
# =========================
def extract_features(text):
    features = {
        'percents': None,   # Жирность
        'volume': None,     # Вес в граммах/мл
        'size': None,       # S, M, L, XL
        'egg_cat': None,    # Категория яиц (С0, С1...)
    }
    
    text_lower = text.lower()

    # 1. Категория яиц (С0, С1, С2, СВ)
    egg_match = re.search(r'\b(с0|с1|с2|св|в)\b', text_lower)
    if egg_match: features['egg_cat'] = egg_match.group(1)

    # 2. Жирность (напр. 2.5% или 15 %)
    fat = re.search(r'(\d+[.,]?\d*)\s*%', text_lower)
    if fat: features['percents'] = fat.group(1).replace(',', '.')

    # 3. Вес/Объем (переводим всё в граммы/миллилитры)
    vol_match = re.search(r'(\d+[.,]?\d*)\s*(кг|kg|л|l|г|g|гр|мл|ml)', text_lower)
    if vol_match:
        val = float(vol_match.group(1).replace(',', '.'))
        unit = vol_match.group(2)
        if unit in ['кг', 'kg', 'л', 'l']: val *= 1000
        features['volume'] = round(val, 0)

    # 4. Размер (отдельно стоящие L, M, S, XL, XXL)
    size = re.search(r'\b(s|m|l|xl|xxl)\b', text_lower)
    if size: features['size'] = size.group(1)
   
    return features

# =========================
# НОРМАЛИЗАЦИЯ
# =========================
def normalize(text):
    if pd.isna(text): return ""
    text = str(text).lower().replace('ё', 'е')
    # Убираем всё кроме букв, цифр и знака %
    text = re.sub(r'[^a-zа-я0-9% ]', ' ', text)
    return " ".join(text.split())

# =========================
# ПРОВЕРКА КОНФЛИКТОВ
# =========================
def has_conflict(n1, n2):
    # Разбиваем названия на слова
    words1 = set(normalize(n1).split())
    words2 = set(normalize(n2).split())
    
    for group in CONFLICT_GROUPS:
        intersect1 = group.intersection(words1)
        intersect2 = group.intersection(words2)
        
        # Если в обоих названиях найдены слова из одной группы конфликтов, 
        # но эти слова разные — это конфликт (например, "апельсин" vs "яблоко")
        if intersect1 and intersect2 and intersect1 != intersect2:
            return True
    return False

# =========================
# СРАВНЕНИЕ ТОВАРОВ
# =========================
def compare_items(name1, name2, price1, price2):
    n1_raw = str(name1).lower()
    n2_raw = str(name2).lower()
   
    # 1. Извлекаем и сверяем жесткие атрибуты
    feat1 = extract_features(n1_raw)
    feat2 = extract_features(n2_raw)
   
    # Если атрибуты указаны в обоих товарах и они не равны — это разные товары
    if feat1['percents'] and feat2['percents'] and feat1['percents'] != feat2['percents']: return "no", 0, 0
    if feat1['volume'] and feat2['volume'] and abs(feat1['volume'] - feat2['volume']) > 1: return "no", 0, 0
    if feat1['size'] and feat2['size'] and feat1['size'] != feat2['size']: return "no", 0, 0
    if feat1['egg_cat'] and feat2['egg_cat'] and feat1['egg_cat'] != feat2['egg_cat']: return "no", 0, 0

    # 2. Проверяем конфликты вкусов/типов (Апельсин vs Яблоко)
    if has_conflict(n1_raw, n2_raw):
        return "no", 0, 0

    # 3. Fuzzy match (игнорируем порядок слов)
    n1_norm = normalize(name1)
    n2_norm = normalize(name2)
    score = fuzz.token_sort_ratio(n1_norm, n2_norm)

    # 4. Считаем разницу в цене
    try:
        p1, p2 = float(price1), float(price2)
        price_diff = abs(p1 - p2) / max(p1, p2) if max(p1, p2) > 0 else 0
    except:
        price_diff = 0

    # =====================
    # ЛОГИКА РЕШЕНИЙ
    # =====================
    # Порог Match поднят до 98%, так как пищевые SKU очень похожи
    if score >= 98 and price_diff < 0.15:
        return "match", score, price_diff
   
    # Если сходство выше 85% и нет явных конфликтов — это кандидат на проверку
    if score >= 85 and price_diff < 0.30:
        return "maybe", score, price_diff
   
    return "no", score, price_diff

# =========================
# ДЕДУПЛИКАЦИЯ ГРУППЫ
# =========================
def deduplicate_category(group):
    if len(group) <= 1:
        return group, []

    items = group.to_dict('records')
    unique_items = []
    used_indices = set()
    logs = []

    for i, item in enumerate(items):
        if i in used_indices: continue

        similar_group = [item]
        used_indices.add(i)

        for j, other_item in enumerate(items):
            if j <= i or j in used_indices: continue

            status, score, p_diff = compare_items(
                item['name'], other_item['name'],
                item['price'], other_item['price']
            )

            if status == "match":
                similar_group.append(other_item)
                used_indices.add(j)
           
            if status != "no":
                logs.append({
                    "name1": item['name'],
                    "name2": other_item['name'],
                    "price1": item['price'],
                    "price2": other_item['price'],
                    "similarity": score,
                    "price_diff": round(p_diff, 3),
                    "status": status
                })

        # ВЫБОР ВЫЖИВШЕГО: Оставляем товар с самым длинным названием 
        # (оно обычно содержит максимум информации о бренде и фасовке)
        similar_group.sort(key=lambda x: len(str(x['name'])), reverse=True)
        unique_items.append(similar_group[0])

    return pd.DataFrame(unique_items), logs

# =========================
# ОСНОВНОЙ ЗАПУСК
# =========================
def main():
    excel_file = "Final_Catalog.xlsx"
    output_file = "Final_Catalog_Deduplicated.xlsx"
    debug_file = "dedup_debug.xlsx"

    print("Загрузка данных...")
    try:
        df = pd.read_excel(excel_file)
    except Exception as e:
        print(f"Ошибка при открытии файла: {e}")
        return
   
    result_dfs = []
    all_logs = []

    # Группируем по подкатегориям (важно: не сравниваем молоко с перчатками)
    if 'master_subcategory' not in df.columns:
        df['master_subcategory'] = 'Общее'

    subcategories = df['master_subcategory'].unique()

    for subcat in subcategories:
        subcat_name = subcat if pd.notna(subcat) else "Прочее"
        group = df[df['master_subcategory'] == subcat].copy()
       
        dedup_df, logs = deduplicate_category(group)
        result_dfs.append(dedup_df)
        all_logs.extend(logs)
        print(f"Обработана подкатегория: {subcat_name}")

    # Сохраняем результат
    final_df = pd.concat(result_dfs, ignore_index=True)
    final_df.to_excel(output_file, index=False)
   
    # Сохраняем лог подозрительных позиций
    if all_logs:
        pd.DataFrame(all_logs).to_excel(debug_file, index=False)
        print(f"Debug-лог подозрительных товаров: {debug_file}")
   
    print("-" * 30)
    print(f"ГОТОВО!")
    print(f"Было строк: {len(df)}")
    print(f"Стало строк: {len(final_df)}")
    print(f"Удалено дубликатов: {len(df) - len(final_df)}")

if __name__ == "__main__":
    main()