from decimal import Decimal
import re

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd


df_proj = pd.read_csv('prolongations.csv')
df_fin = pd.read_csv('financial_data.csv')


def clean_number(value):
    """Преобразует значение из ячейки в Decimal и возвращает статус."""
    if pd.isna(value):
        return None, 'stop'
    value_str = str(value).strip().lower()
    if value_str in ('стоп', 'end') or value_str == '':
        return None, 'stop'
    elif value_str == 'в ноль':
        return Decimal('0'), 'zero'
    try:
        cleaned = re.sub(r'\s+', '', value_str)
        cleaned = cleaned.replace(',', '.')
        return Decimal(cleaned), 'normal'
    except Exception:
        return None, 'stop'


def get_shipment_info(df_fin, project_id, month_name):
    """Возвращает сумму отгрузки, был ли активен для проекта за месяц."""
    total = Decimal('0')
    is_active = False
    for _, row in df_fin.iterrows():
        if row['id'] == project_id:
            amount, status = clean_number(row[month_name])
            if status == 'stop':
                continue
            elif status == 'zero':
                is_active = True
            elif status == 'normal':
                total += amount
                is_active = True
    return total, is_active


months_pairs = (
    ('Декабрь 2022', 'Январь 2023'),
    ('Январь 2023', 'Февраль 2023'),
    ('Февраль 2023', 'Март 2023'),
    ('Март 2023', 'Апрель 2023'),
    ('Апрель 2023', 'Май 2023'),
    ('Май 2023', 'Июнь 2023'),
    ('Июнь 2023', 'Июль 2023'),
    ('Июль 2023', 'Август 2023'),
    ('Август 2023', 'Сентябрь 2023'),
    ('Сентябрь 2023', 'Октябрь 2023'),
    ('Октябрь 2023', 'Ноябрь 2023'),
    ('Ноябрь 2023', 'Декабрь 2023'),
)
additional_months = ('Ноябрь 2022', 'Декабрь 2022')
all_managers = sorted(df_proj['AM'].unique())


def calc_k1_for_month(df_proj, df_fin, last_month, next_month):
    """Расчет коэффициента для проектов, пролонгированных в первый месяц."""
    projects = df_proj[df_proj['month'] == last_month.lower()]
    if len(projects) == 0:
        return {'total': 0}
    total_last = Decimal('0')
    total_next = Decimal('0')
    manager_last = {}
    manager_next = {}
    for _, line in projects.iterrows():
        manager = line['AM']
        last_amount, last_active = get_shipment_info(
            df_fin, line['id'], last_month
        )
        next_amount, next_active = get_shipment_info(
            df_fin, line['id'], next_month
        )
        if last_active:
            total_last += last_amount
            manager_last[manager] = manager_last.get(
                manager, Decimal('0')
            ) + last_amount
            if next_active:
                total_next += next_amount
                manager_next[manager] = manager_next.get(
                    manager, Decimal('0')
                ) + next_amount
    result = {
        'total': float(total_next / total_last * 100) if total_last > 0 else 0
    }
    for manager in all_managers:
        if manager_last.get(manager, 0) > 0:
            result[manager] = float(
                manager_next.get(manager, 0) / manager_last[manager] * 100
            )
        else:
            result[manager] = 0
    return result


def calc_k2_for_month(df_proj, df_fin, target_month, index):
    """Расчет коэффициента для проектов, пролонгированных во второй месяц."""
    if index == 0:
        month_completed = additional_months[index]
        month_check = additional_months[index+1]
    elif index == 1:
        month_completed = additional_months[index]
        month_check = months_pairs[index-1][1]
    else:
        month_completed = months_pairs[index-2][0]
        month_check = months_pairs[index-1][0]
    projects = df_proj[df_proj['month'] == month_completed.lower()]
    if len(projects) == 0:
        return {'total': 0}
    total_last = Decimal('0')
    total_next = Decimal('0')
    manager_last = {}
    manager_next = {}
    for _, line in projects.iterrows():
        manager = line['AM']
        _, first_active = get_shipment_info(df_fin, line['id'], month_check)
        if first_active:
            continue
        last_amount, last_active = get_shipment_info(
            df_fin, line['id'], month_completed
        )
        next_amount, next_active = get_shipment_info(
            df_fin, line['id'], target_month
        )
        if last_active:
            total_last += last_amount
            manager_last[manager] = manager_last.get(
                manager, Decimal('0')
            ) + last_amount
            if next_active:
                total_next += next_amount
                manager_next[manager] = manager_next.get(
                    manager, Decimal('0')
                ) + next_amount
    result = {
        'total': float(total_next / total_last * 100) if total_last > 0 else 0
    }
    for manager in all_managers:
        if manager_last.get(manager, 0) > 0:
            result[manager] = float(
                manager_next.get(manager, 0) / manager_last[manager] * 100
            )
        else:
            result[manager] = 0
    return result


def calc_yearly_k1(df_proj, df_fin):
    """Расчет первого годового коэффициента."""
    total_last = Decimal('0')
    total_next = Decimal('0')
    manager_last = {}
    manager_next = {}
    for last_month, next_month in months_pairs:
        projects = df_proj[df_proj['month'] == last_month.lower()]
        for _, line in projects.iterrows():
            manager = line['AM']
            last_amount, last_active = get_shipment_info(
                df_fin, line['id'], last_month
            )
            next_amount, next_active = get_shipment_info(
                df_fin, line['id'], next_month
            )
            if last_active:
                total_last += last_amount
                manager_last[manager] = manager_last.get(
                    manager, Decimal('0')
                ) + last_amount
                if next_active:
                    total_next += next_amount
                    manager_next[manager] = manager_next.get(
                        manager, Decimal('0')
                    ) + next_amount
    result = {
        'total': float(total_next / total_last * 100) if total_last > 0 else 0
    }
    for manager in all_managers:
        if manager_last.get(manager, 0) > 0:
            result[manager] = float(
                manager_next.get(manager, 0) / manager_last[manager] * 100
            )
        else:
            result[manager] = 0
    return result


def calc_yearly_k2(df_proj, df_fin):
    """Расчет второго годового коэффициента."""
    total_last = Decimal('0')
    total_next = Decimal('0')
    manager_last = {}
    manager_next = {}
    for index, (last_month, next_month) in enumerate(months_pairs):
        if index < 2:
            continue
        month_completed = months_pairs[index-2][0]
        month_check = months_pairs[index-1][0]
        projects = df_proj[df_proj['month'] == month_completed.lower()]
        for _, line in projects.iterrows():
            manager = line['AM']
            _, first_active = get_shipment_info(
                df_fin, line['id'], month_check
            )
            if first_active:
                continue
            last_amount, last_active = get_shipment_info(
                df_fin, line['id'], month_completed
            )
            next_amount, next_active = get_shipment_info(
                df_fin, line['id'], next_month
            )
            if last_active:
                total_last += last_amount
                manager_last[manager] = manager_last.get(
                    manager, Decimal('0')
                ) + last_amount
                if next_active:
                    total_next += next_amount
                    manager_next[manager] = manager_next.get(
                        manager, Decimal('0')
                    ) + next_amount
    result = {
        'total': float(total_next / total_last * 100) if total_last > 0 else 0
    }
    for manager in all_managers:
        if manager_last.get(manager, 0) > 0:
            result[manager] = float(
                manager_next.get(manager, 0) / manager_last[manager] * 100
            )
        else:
            result[manager] = 0
    return result


monthly_k1 = []
monthly_k2 = []
for index, (last_month, next_month) in enumerate(months_pairs):
    k1 = calc_k1_for_month(df_proj, df_fin, last_month, next_month)
    k2 = calc_k2_for_month(df_proj, df_fin, next_month, index)
    monthly_k1.append({'month': next_month, **k1})
    monthly_k2.append({'month': next_month, **k2})
yearly_k1 = calc_yearly_k1(df_proj, df_fin)
yearly_k2 = calc_yearly_k2(df_proj, df_fin)

# ==================== СОЗДАНИЕ EXCEL ОТЧЕТА ====================
wb = Workbook()

# ==================== ЛИСТ 1: ГЛАВНЫЙ ДАШБОРД ====================
ws_dash = wb.active
ws_dash.title = 'Главный дашборд'

# Заголовок
ws_dash.merge_cells('A1:G1')
ws_dash['A1'] = 'ОТЧЕТ ПО ПРОЛОНГАЦИЯМ ЗА 2023 ГОД'
ws_dash['A1'].font = Font(size=16, bold=True)
ws_dash['A1'].alignment = Alignment(horizontal='center')

# Ключевые показатели
ws_dash['A3'] = 'КЛЮЧЕВЫЕ ПОКАЗАТЕЛИ ОТДЕЛА'
ws_dash['A3'].font = Font(bold=True, size=12)
ws_dash['A5'] = 'Годовой К1 (пролонгация в первый месяц):'
ws_dash['B5'] = f'{yearly_k1["total"]:.1f}%'
ws_dash['B5'].font = Font(bold=True, color='0066CC')
ws_dash['A6'] = 'Годовой К2 (пролонгация во второй месяц):'
ws_dash['B6'] = f'{yearly_k2["total"]:.1f}%'
ws_dash['B6'].font = Font(bold=True, color='0066CC')
ws_dash['A8'] = 'Лучший менеджер по К1:'
ws_dash['B8'] = max(
    yearly_k1.items(), key=lambda x: x[1] if x[0] != 'total' else 0
)[0]
ws_dash['A9'] = 'Лучший менеджер по К2:'
ws_dash['B9'] = max(
    yearly_k2.items(), key=lambda x: x[1] if x[0] != 'total' else 0
)[0]

# ==================== ЛИСТ 2: ПОМЕСЯЧНАЯ ДИНАМИКА ====================
ws_monthly = wb.create_sheet('Помесячная динамика')

# Заголовки
headers = ['Месяц пролонгации', 'К1 (%)', 'К2 (%)']
for column, header in enumerate(headers, 1):
    cell = ws_monthly.cell(row=1, column=column, value=header)
    cell.font = Font(bold=True)
    cell.fill = PatternFill(
        start_color='366092', end_color='366092', fill_type='solid'
    )
    cell.font = Font(color='FFFFFF', bold=True)

# Данные
for index, month in enumerate(monthly_k1, 2):
    ws_monthly.cell(row=index, column=1, value=month['month'])
    ws_monthly.cell(row=index, column=2, value=month['total'])
    ws_monthly.cell(row=index, column=3, value=monthly_k2[index-2]['total'])

# График динамики
chart = LineChart()
chart.title = 'Динамика коэффициентов пролонгации'
chart.y_axis.title = 'Проценты (%)'
chart.x_axis.title = 'Месяц'
data = Reference(
    ws_monthly, min_col=2, max_col=3, min_row=1, max_row=len(monthly_k1)+1
)
categories = Reference(
    ws_monthly, min_col=1, min_row=2, max_row=len(monthly_k1)+1
)
chart.add_data(data, titles_from_data=True)
chart.set_categories(categories)
ws_monthly.add_chart(chart, 'E2')

# ==================== ЛИСТ 3: РЕЙТИНГ МЕНЕДЖЕРОВ ====================
ws_rating = wb.create_sheet('Рейтинг менеджеров')

# Заголовки
rating_headers = ['Место', 'Менеджер', 'Годовой К1 (%)', 'Годовой К2 (%)']
for column, header in enumerate(rating_headers, 1):
    cell = ws_rating.cell(row=1, column=column, value=header)
    cell.font = Font(bold=True)
    cell.fill = PatternFill(
        start_color='366092', end_color='366092', fill_type='solid'
    )
    cell.font = Font(color='FFFFFF', bold=True)

# Сортировка по К1
managers_k1 = [
    (
        manager, yearly_k1.get(manager, 0)
    ) for manager in all_managers if yearly_k1.get(manager, 0) > 0
]
managers_k1.sort(key=lambda x: x[1], reverse=True)
for index, (manager, k1) in enumerate(managers_k1, 2):
    ws_rating.cell(row=index, column=1, value=index-1)
    ws_rating.cell(row=index, column=2, value=manager)
    ws_rating.cell(row=index, column=3, value=k1)
    ws_rating.cell(row=index, column=4, value=yearly_k2.get(manager, 0))

# ==================== ЛИСТ 4: К1 ПО МЕНЕДЖЕРАМ И МЕСЯЦАМ ====================
ws_k1 = wb.create_sheet('К1 по менеджерам')

# Заголовки
ws_k1.cell(row=1, column=1, value='Менеджер').font = Font(bold=True)
for index, month in enumerate(monthly_k1, 2):
    ws_k1.cell(row=1, column=index, value=month['month']).font = Font(
        bold=True
    )
ws_k1.cell(row=1, column=len(monthly_k1)+2, value='ГОД').font = Font(bold=True)

# Данные
for row, manager in enumerate(all_managers, 2):
    ws_k1.cell(row=row, column=1, value=manager)
    for column, month in enumerate(monthly_k1, 2):
        val = month.get(manager, 0)
        ws_k1.cell(row=row, column=column, value=val)
        if val >= 70:
            ws_k1.cell(row=row, column=column).fill = PatternFill(
                start_color='92D050', end_color='92D050', fill_type='solid'
            )
        elif val <= 30 and val > 0:
            ws_k1.cell(row=row, column=column).fill = PatternFill(
                start_color='FFC000', end_color='FFC000', fill_type='solid'
            )
        elif val == 0:
            ws_k1.cell(row=row, column=column).fill = PatternFill(
                start_color='FF0000', end_color='FF0000', fill_type='solid'
            )
    ws_k1.cell(
        row=row, column=len(monthly_k1)+2, value=yearly_k1.get(manager, 0)
    )

# ==================== ЛИСТ 5: К2 ПО МЕНЕДЖЕРАМ И МЕСЯЦАМ ====================
ws_k2 = wb.create_sheet('К2 по менеджерам')
ws_k2.cell(row=1, column=1, value='Менеджер').font = Font(bold=True)
for index, month in enumerate(monthly_k2, 2):
    ws_k2.cell(row=1, column=index, value=month['month']).font = Font(
        bold=True
    )
ws_k2.cell(row=1, column=len(monthly_k2)+2, value='ГОД').font = Font(bold=True)
for row, manager in enumerate(all_managers, 2):
    ws_k2.cell(row=row, column=1, value=manager)
    for column, month in enumerate(monthly_k2, 2):
        val = month.get(manager, 0)
        ws_k2.cell(row=row, column=column, value=val)
        if val >= 70:
            ws_k2.cell(row=row, column=column).fill = PatternFill(
                start_color='92D050', end_color='92D050', fill_type='solid'
            )
    ws_k2.cell(
        row=row, column=len(monthly_k2)+2, value=yearly_k2.get(manager, 0)
    )

# ==================== ЛИСТ 6: ИТОГОВАЯ ТАБЛИЦА ====================
ws_summary = wb.create_sheet('Итоговая таблица')
summary_headers = ['Менеджер', 'Годовой К1 (%)', 'Годовой К2 (%)', 'Оценка']
for column, header in enumerate(summary_headers, 1):
    cell = ws_summary.cell(row=1, column=column, value=header)
    cell.font = Font(bold=True)
    cell.fill = PatternFill(
        start_color='366092', end_color='366092', fill_type='solid'
    )
    cell.font = Font(color='FFFFFF', bold=True)

for index, manager in enumerate(all_managers, 2):
    k1 = yearly_k1.get(manager, 0)
    k2 = yearly_k2.get(manager, 0)
    ws_summary.cell(row=index, column=1, value=manager)
    ws_summary.cell(row=index, column=2, value=k1)
    ws_summary.cell(row=index, column=3, value=k2)
    if k1 >= 70:
        ws_summary.cell(row=index, column=4, value='Отлично')
        ws_summary.cell(row=index, column=4).fill = PatternFill(
            start_color='92D050', end_color='92D050', fill_type='solid'
        )
    elif k1 >= 50:
        ws_summary.cell(row=index, column=4, value='Хорошо')
        ws_summary.cell(row=index, column=4).fill = PatternFill(
            start_color='FFC000', end_color='FFC000', fill_type='solid'
        )
    elif k1 > 0:
        ws_summary.cell(row=index, column=4, value='Требует внимания')
        ws_summary.cell(row=index, column=4).fill = PatternFill(
            start_color='FFA07A', end_color='FFA07A', fill_type='solid'
        )
    else:
        ws_summary.cell(row=index, column=4, value='Нет данных')
        ws_summary.cell(row=index, column=4).fill = PatternFill(
            start_color='FF0000', end_color='FF0000', fill_type='solid'
        )

# Добавляем строку с итогом по отделу
row = len(all_managers) + 2
ws_summary.cell(row=row, column=1, value='ВСЕГО ПО ОТДЕЛУ').font = Font(
    bold=True
)
ws_summary.cell(row=row, column=2, value=yearly_k1['total']).font = Font(
    bold=True
)
ws_summary.cell(row=row, column=3, value=yearly_k2['total']).font = Font(
    bold=True
)
for ws in [ws_dash, ws_monthly, ws_rating, ws_k1, ws_k2, ws_summary]:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, (int, float)) and cell.column > 1:
                cell.number_format = '0.0"%"'

# Автоширина колонок
for ws in [ws_dash, ws_monthly, ws_rating, ws_k1, ws_k2, ws_summary]:
    for column in ws.columns:
        max_length = 0
        col_letter = None
        for cell in column:
            if hasattr(cell, 'column_letter'):
                col_letter = cell.column_letter
                if cell.value:
                    cell_length = len(str(cell.value))
                    if cell_length > max_length:
                        max_length = cell_length
        if col_letter:
            adjusted_width = min(max_length + 2, 40)
            ws.column_dimensions[col_letter].width = adjusted_width
wb.save('prolongation_report_2023.xlsx')
