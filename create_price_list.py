# -*- coding: utf-8 -*-
"""
Скрипт для формирования Excel-прайса с интерактивными раскрывающимися категориями
"""

import pandas as pd
import xlsxwriter
import os


def main():
    # Читаем данные
    input_file = "Final_Catalog_Deduplicated.xlsx"
    output_file = "Price_List_Interactive.xlsx"

    # Процент изменения цены берём из env.
    # Пример: +10 означает "увеличить цену на 10%".
    # Используется web-интерфейсом.
    price_adjust_percent_raw = os.getenv("PRICE_ADJUST_PERCENT", "0")
    try:
        price_adjust_percent = float(price_adjust_percent_raw)
    except Exception:
        price_adjust_percent = 0.0
    price_multiplier = 1.0 + price_adjust_percent / 100.0

    print("Загрузка данных...")
    df = pd.read_excel(input_file)
    print(f"Загружено {len(df)} записей")

    # Сортируем по master_category и master_subcategory
    df = df.sort_values(["master_category", "master_subcategory"]).reset_index(
        drop=True
    )

    # Создаём Excel с xlsxwriter
    workbook = xlsxwriter.Workbook(output_file, {"vba": True})
    worksheet = workbook.add_worksheet()

    # Форматы
    header_format = workbook.add_format(
        {
            "bold": True,
            "border": 1,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#FFFFFF",
        }
    )

    # Формат для категории (жирный, серый фон)
    category_format = workbook.add_format(
        {
            "bold": True,
            "bg_color": "#A6A6A6",
            "border": 1,
            "align": "left",
            "valign": "vcenter",
            "font_color": "#000000",
        }
    )

    # Формат для подкатегории (жирный, светло-серый фон)
    subcategory_format = workbook.add_format(
        {
            "bold": True,
            "bg_color": "#D9D9D9",
            "border": 1,
            "align": "left",
            "valign": "vcenter",
            "indent": 1,
            "font_color": "#333333",
        }
    )

    cell_format = workbook.add_format(
        {"border": 1, "align": "left", "valign": "vcenter", "text_wrap": True}
    )

    unit_format = workbook.add_format(
        {"border": 1, "align": "center", "valign": "vcenter"}
    )

    price_format = workbook.add_format(
        {"border": 1, "align": "right", "valign": "vcenter", "num_format": "#,##0.00"}
    )

    # Ширина колонок
    worksheet.set_column("A:A", 80)  # НАИМЕНОВАНИЕ
    worksheet.set_column("B:B", 15)  # Единицы
    worksheet.set_column("C:C", 15)  # Цена

    # Заголовок
    worksheet.write("A1", "НАИМЕНОВАНИЕ", header_format)
    worksheet.write("B1", "Единицы", header_format)
    worksheet.write("C1", "Цена", header_format)

    # Счётчик строк
    row = 1
    current_category = None
    current_subcategory = None
    category_counter = {}
    subcategory_counter = {}

    # Для хранения диапазонов групп
    category_rows = []  # [(start_row, end_row, category_name)]
    subcategory_rows = []  # [(start_row, end_row, subcategory_name, parent_category)]

    # Записываем данные
    for idx, item in df.iterrows():
        cat = item["master_category"] if pd.notna(item["master_category"]) else "Прочее"
        subcat = (
            item["master_subcategory"]
            if pd.notna(item["master_subcategory"])
            else "Прочее"
        )

        # Новая категория
        if cat != current_category:
            # Закрываем предыдущую подкатегорию
            if current_subcategory is not None and subcategory_rows:
                last_sub = subcategory_rows[-1]
                if last_sub[1] is None:
                    subcategory_rows[-1] = (last_sub[0], row, last_sub[2], last_sub[3])

            # Закрываем предыдущую категорию
            if current_category is not None and category_rows:
                last_cat = category_rows[-1]
                if last_cat[1] is None:
                    category_rows[-1] = (last_cat[0], row, last_cat[2])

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
            worksheet.write(row, 1, "", category_format)
            worksheet.write(row, 2, "", category_format)

            # Начинаем новую группу категории
            category_rows.append((row, None, cat))

            row += 1

        # Новая подкатегория
        if subcat != current_subcategory:
            # Закрываем предыдущую подкатегорию
            if current_subcategory is not None and subcategory_rows:
                last_sub = subcategory_rows[-1]
                if last_sub[1] is None:
                    subcategory_rows[-1] = (last_sub[0], row, last_sub[2], last_sub[3])

            current_subcategory = subcat

            subcategory_counter[cat] += 1
            subcat_num = (
                f"{category_counter[cat]:02d}.{subcategory_counter[cat]:02d}. {subcat}"
            )
            worksheet.write(row, 0, subcat_num, subcategory_format)
            worksheet.write(row, 1, "", subcategory_format)
            worksheet.write(row, 2, "", subcategory_format)

            # Начинаем новую группу подкатегории
            subcategory_rows.append((row, None, subcat, cat))

            row += 1

        # Товар
        name = item["name"] if pd.notna(item["name"]) else ""
        unit = item["unit"] if pd.notna(item["unit"]) else ""

        # Цена (округляем до 2 знаков)
        try:
            price = (
                round(float(str(item["price"]).replace(",", ".").replace(" ", "")), 2)
                if pd.notna(item["price"])
                else 0
            )
        except:
            price = 0

        # Применяем корректировку цены на выходе
        price = round(price * price_multiplier, 2)

        worksheet.write(row, 0, name, cell_format)
        worksheet.write(row, 1, unit, unit_format)
        worksheet.write(row, 2, price, price_format)
        row += 1

    # Закрываем последнюю подкатегорию
    if subcategory_rows:
        last_sub = subcategory_rows[-1]
        if last_sub[1] is None:
            subcategory_rows[-1] = (last_sub[0], row, last_sub[2], last_sub[3])

    # Закрываем последнюю категорию
    if category_rows:
        last_cat = category_rows[-1]
        if last_cat[1] is None:
            category_rows[-1] = (last_cat[0], row, last_cat[2])

    # Применяем группировку (outline)
    # Категории - уровень 1 (видимые)
    for start, end, name in category_rows:
        if end is not None and end > start:
            # Категория видима, уровень 1
            worksheet.set_row(start, None, None, {"level": 1, "hidden": False})

    # Подкатегории - уровень 2 (скрыты по умолчанию)
    for start, end, name, parent_cat in subcategory_rows:
        if end is not None and end > start:
            # Подкатегория скрыта по умолчанию
            worksheet.set_row(start, None, None, {"level": 2, "hidden": True})

    # Товары - уровень 3 (скрыты по умолчанию)
    for start, end, name, parent_cat in subcategory_rows:
        if end is not None and end > start:
            for r in range(start + 1, end):
                worksheet.set_row(r, None, None, {"level": 3, "hidden": True})

    # Настраиваем параметры outline (авто-символы +/-)
    worksheet.outline_settings(True, False, 0, True)

    # Закрепляем первую строку
    worksheet.freeze_panes(1, 0)

    # Добавляем VBA-макрос для кнопок "Развернуть все" / "Свернуть все"
    vba_code = """' VBA Macros for Price List
' Сохраните этот код в модуле Excel (Alt+F11)

Sub ExpandAll()
    ' Развернуть все категории и подкатегории
    Dim ws As Worksheet
    Set ws = ActiveSheet
    On Error Resume Next
    ws.Outline.ShowLevels RowLevels:=3
    ws.Outline.ShowLevels RowLevels:=2
    ws.Outline.ShowLevels RowLevels:=1
    On Error GoTo 0
End Sub

Sub CollapseAll()
    ' Свернуть все подкатегории (оставить только категории)
    Dim ws As Worksheet
    Set ws = ActiveSheet
    On Error Resume Next
    ws.Outline.ShowLevels RowLevels:=1
    On Error GoTo 0
End Sub

Sub ToggleCategory()
    ' Переключить состояние текущей группы
    Dim ws As Worksheet
    Dim targetRow As Long
    Set ws = ActiveSheet
    targetRow = ActiveCell.Row
    If targetRow > 1 Then
        On Error Resume Next
        ws.Rows(targetRow).OutlineLevel = ws.Rows(targetRow).OutlineLevel
        On Error GoTo 0
    End If
End Sub
"""

    # Сохраняем VBA код в файл
    vba_file = output_file.replace(".xlsx", "_vba.bas")
    with open(vba_file, "w", encoding="utf-8") as f:
        f.write(vba_code)

    workbook.close()
    print(f"\nГотово! Сохранено в: {output_file}")
    print(f"VBA макрос сохранён в: {vba_file}")
    print("\n=== Инструкция по использованию ===")
    print("1. Откройте файл в Excel")
    print("2. Все категории свернуты и показываются только заголовки")
    print("3. Нажмите на + слева от категории чтобы развернуть её")
    print("4. Нажмите на - чтобы снова свернуть категорию")
    print("5. Состояние раскрытых категорий запоминается автоматически")
    print("\nДля добавления кнопок 'Развернуть все' / 'Свернуть все':")
    print("а) В Excel перейдите на вкладку 'Разработчик'")
    print("б) Вставка -> Кнопка (элемент управления формы)")
    print("в) Нарисуйте кнопку и назначьте ей макрос ExpandAll/CollapseAll")
    print(
        "   (или используйте VBA-редактор: Alt+F11, импортируйте {0})".format(vba_file)
    )


if __name__ == "__main__":
    main()
