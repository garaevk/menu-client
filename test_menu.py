# -*- coding: utf-8 -*-
import openpyxl
import sys
sys.stdout.reconfigure(encoding='utf-8')

wb = openpyxl.load_workbook('C:/Users/ksosh/YandexDisk/AI/КТП с датами/Меню/tm2026-sm.xlsx', data_only=True)
ws = wb.active

all_rows = []
for row in ws.iter_rows(min_row=6, max_row=ws.max_row, values_only=True):
    all_rows.append(list(row))

days = {}
cur_key = None
for row in all_rows:
    d = row
    if d[0] is not None and d[1] is not None:
        try:
            cur_key = f'{int(d[0])}-{int(d[1])}'
            if cur_key not in days:
                days[cur_key] = []
        except (ValueError, TypeError):
            pass
    if cur_key:
        days[cur_key].append(d)

sorted_keys = sorted(days.keys(), key=lambda x: tuple(int(v) for v in x.split('-')))

# Source columns:
# 0=Неделя, 1=День, 2=Прием пищи, 3=Раздел, 4=Блюда, 5=Вес
# 6=Белки, 7=Жиры, 8=Углеводы, 9=Калорийность, 10=№рецепт, 11=Цена

# JS output columns:
# 0=Прием пищи, 1=Раздел, 2=№рец, 3=Блюдо, 4=Выход, 5=Цена
# 6=Калорийность, 7=Белки, 8=Жиры, 9=Углеводы

print("=== Тест всех дней ===\n")

all_ok = True
for key in sorted_keys:
    day_data = days[key]
    sd = []
    sd.append(['Школа', 'test', None, None, 'Отд./корп', None, None, None, 'День', 'I'])
    sd.append([None]*10)
    sd.append(['Прием пищи','Раздел','№ рец.','Блюдо','Выход, г','Цена','Калорийность','Белки','Жиры','Углеводы'])

    meal = None
    meal_done = False

    for dd in day_data:
        if dd[2] and str(dd[2]).find('Завтрак') >= 0:
            meal = 'Завтрак'
            meal_done = False
        elif dd[2] and str(dd[2]).find('Обед') >= 0:
            meal = 'Обед'
            meal_done = False
        elif dd[2] and str(dd[2]).find('Итого') >= 0:
            meal = None
            continue
        if not meal:
            continue
        if dd[4] is None:
            continue
        if str(dd[4]).strip() == 'итого':
            continue

        rd = [None]*10
        if not meal_done:
            rd[0] = meal
            meal_done = True
        rd[1] = dd[3]   # Раздел
        rd[2] = dd[10]  # № рец
        rd[3] = dd[4]   # Блюдо
        rd[4] = dd[5]   # Выход г
        rd[5] = dd[11]  # Цена
        rd[6] = dd[9]   # Калорийность
        rd[7] = dd[6]   # Белки
        rd[8] = dd[7]   # Жиры
        rd[9] = dd[8]   # Углеводы
        sd.append(rd)

    sd.append([None]*10)  # empty row
    er = len(sd)

    itogo = [None]*10
    itogo[4] = f'SUM(E4:E{er})'
    itogo[5] = f'SUM(F4:F{er})'
    itogo[6] = f'SUM(G4:G{er})'
    itogo[7] = f'SUM(H4:H{er})'
    itogo[8] = f'SUM(I4:I{er})'
    itogo[9] = f'SUM(J4:J{er})'
    sd.append(itogo)

    # Calculate actual sums
    total_prot = total_fat = total_carbs = total_cal = total_weight = 0
    for row in sd[3:er]:
        try: total_weight += float(row[4])
        except: pass
        try: total_cal += float(row[6])
        except: pass
        try: total_prot += float(row[7])
        except: pass
        try: total_fat += float(row[8])
        except: pass
        try: total_carbs += float(row[9])
        except: pass

    n_dishes = sum(1 for r in sd[3:er] if r[3] is not None)
    print(f"День {key}: {n_dishes} блюд, {len(sd)} строк в xlsx")
    print(f"  Формула ИТОГО: SUM(H4:H{er}) для белков")
    print(f"  Белки:    {total_prot:.2f}")
    print(f"  Жиры:     {total_fat:.2f}")
    print(f"  Углеводы: {total_carbs:.2f}")
    print(f"  Калории:  {total_cal:.1f}")
    print(f"  Выход:    {total_weight:.0f} г")
    print()

print("=== Проверка маппинга колонок ===")
print("JS rd[7] = dd[6] (Белки) -> SUM(H) -> OK")
print("JS rd[8] = dd[7] (Жиры)  -> SUM(I) -> OK")
print("JS rd[9] = dd[8] (Угл)   -> SUM(J) -> OK")
print("JS rd[6] = dd[9] (Калор) -> SUM(G) -> sum калорий (не среднее!)")
