# -*- coding: utf-8 -*-
import sys

sys.stdout.reconfigure(encoding="utf-8")
import pandas as pd

files = [
    ("in/Анком.xls", "xls"),
    ("in/АРГО Бакалея.xls", "xls"),
    ("in/АРГО заморозка.xls", "xls"),
    ("in/АРГО ФРОВ.xls", "xls"),
    ("in/Продстар.xlsx", "xlsx"),
    о("in/ТД ТРИО.xlsx", "xlsx"),
    ("in/Юпитер Холл.xlsx", "xlsx"),
]

total_items = 0
total_sum = 0
details = []

for filepath, ext in files:
    try:
        if ext == "xls":
            df = pd.read_excel(filepath, header=None, engine="xlrd")
        else:
            df = pd.read_excel(filepath, header=None)

        items = 0
        prices = []
        name = filepath.split("/")[-1]

        if "Анком" in name:
            for i in range(4, len(df)):
                price_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ""
                name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
                if name_val and str(name_val) not in ["-", ""]:
                    try:
                        price = float(str(price_val).replace(" ", "").replace(",", "."))
                        if (
                            price > 0
                            and str(price_val)
                            .replace(".", "")
                            .replace("-", "")
                            .isdigit()
                        ):
                            items += 1
                            prices.append(price)
                    except:
                        pass

        elif "Бакалея" in name:
            for i in range(11, len(df)):
                price_val = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else ""
                name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
                if name_val:
                    try:
                        price = float(str(price_val).replace(" ", ""))
                        if price > 0:
                            items += 1
                            prices.append(price)
                    except:
                        pass

        elif "заморозка" in name:
            for i in range(11, len(df)):
                price_val = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else ""
                name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
                if name_val:
                    try:
                        price = float(str(price_val).replace(" ", ""))
                        if price > 0:
                            items += 1
                            prices.append(price)
                    except:
                        pass

        elif "ФРОВ" in name:
            for i in range(11, len(df)):
                price_val = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else ""
                name_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
                if name_val:
                    try:
                        price = float(str(price_val).replace(" ", ""))
                        if price > 0:
                            items += 1
                            prices.append(price)
                    except:
                        pass

        elif "Продстар" in name:
            for i in range(2, len(df)):
                price_val = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else ""
                if str(price_val).strip():
                    try:
                        price = float(str(price_val).replace(" ", "").replace(",", "."))
                        if price > 0:
                            items += 1
                            prices.append(price)
                    except:
                        pass

        elif "ТРИО" in name:
            for i in range(11, len(df)):
                price_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ""
                if str(price_val).strip():
                    try:
                        price = float(str(price_val).replace(" ", "").replace(",", "."))
                        if price > 0:
                            items += 1
                            prices.append(price)
                    except:
                        pass

        elif "Юпитер" in name:
            for i in range(12, len(df)):
                name_val = df.iloc[i, 4] if pd.notna(df.iloc[i, 4]) else ""
                price_val = df.iloc[i, 17] if pd.notna(df.iloc[i, 17]) else ""
                if name_val:
                    try:
                        p = (
                            str(price_val)
                            .replace(" ", "")
                            .replace(",", ".")
                            .replace("=", "")
                        )
                        if p.replace(".", "").isdigit():
                            price = float(p)
                            if price > 0 and "01." not in str(name_val):
                                items += 1
                                prices.append(price)
                    except:
                        pass

        file_total = sum(prices)
        details.append((name, items, file_total))
        total_items += items
        total_sum += file_total

    except Exception as e:
        print(f"Error {filepath}: {e}")

print("=" * 60)
print("RESULTATS:")
print("=" * 60)
for name, items, total in details:
    print(f"{name}|{items}|{total:.2f}")
print(f"TOTAL|{total_items}|{total_sum:.2f}")
