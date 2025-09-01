import pandas as pd
import numpy as np
from datetime import datetime
import re
import os
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import glob

def normalize_fio(fio):
    """Нормализация ФИО для корректного сопоставления"""
    if pd.isna(fio):
        return ""
    
    # Приводим к единому регистру и убираем лишние пробелы
    normalized = str(fio).strip().upper()
    # Убираем множественные пробелы
    normalized = re.sub(r'\s+', ' ', normalized)
    return normalized

def normalize_unique_code(code, is_snils=False):
    """Нормализация уникального кода (учитывает СНИЛС отдельно)"""
    if pd.isna(code):
        return ""
    
    # Преобразуем в строку и убираем ".0" в конце (проблема pandas с float)
    code_str = str(code)
    if code_str.endswith('.0'):
        code_str = code_str[:-2]
    
    if is_snils:
        # Для СНИЛС убираем только дефисы и пробелы, оставляем цифры
        normalized = re.sub(r'[-\s]', '', code_str)
        return normalized
    else:
        # Для обычных кодов убираем все символы кроме цифр
        normalized = re.sub(r'[^0-9]', '', code_str)
        return normalized

def is_our_university(destination):
    """Проверка, подано ли согласие в наш вуз"""
    if pd.isna(destination):
        return False
    return 'ФГБОУ ВО ПГУТИ' in str(destination).upper()

def read_files():
    """Чтение необходимых файлов"""
    files = {}
    
    # Файл из 1С
    file_1c_name = "выгрузка_1с_согласия.xlsx"
    print(f"Читаем файл из 1С: {file_1c_name}")
    files['1c'] = pd.read_excel(file_1c_name)
    
    # Файл согласий из СуперСервиса
    ss_consent_files = glob.glob("Согласия_*.xlsx")
    if not ss_consent_files:
        raise FileNotFoundError("Не найден файл с согласиями из СуперСервиса")
    file_ss_consent = ss_consent_files[0]
    print(f"Читаем файл согласий из СС: {file_ss_consent}")
    files['ss_consent'] = pd.read_excel(file_ss_consent)
    
    return files

def process_1c_data(df_1c):
    """Обработка данных из 1С"""
    # Нормализуем ФИО
    df_1c['ФИО_норм'] = df_1c['ФизическоеЛицо'].apply(normalize_fio)
    
    # Преобразуем дату
    df_1c['Период'] = pd.to_datetime(df_1c['Период'], errors='coerce')
    
    # Фильтруем только записи после 19 июня 2025
    cutoff_date = pd.to_datetime('2025-06-19')
    df_1c = df_1c[df_1c['Период'] > cutoff_date].copy()
    
    # Убираем записи без уникального кода
    df_1c_filtered = df_1c[df_1c['УникальныйКод'].notna()].copy()
    
    # Нормализуем уникальные коды
    df_1c_filtered['УникальныйКод_норм'] = df_1c_filtered['УникальныйКод'].apply(normalize_unique_code)
    
    # Для каждого уникального кода берем последнюю запись
    df_1c_latest = df_1c_filtered.sort_values('Период').groupby('УникальныйКод_норм').last().reset_index()
    
    return df_1c_latest

def process_ss_consent_data(df_ss):
    """Обработка данных согласий из СуперСервиса"""
    # Нормализуем ФИО
    df_ss['ФИО_норм'] = df_ss['ФИО абитуриента'].apply(normalize_fio)
    
    # Фильтруем аспирантуру
    df_ss_filtered = df_ss[df_ss['Группа уровней образования'] != 'Аспирантура'].copy()
    
    # Убираем записи без уникального кода
    df_ss_filtered = df_ss_filtered[df_ss_filtered['Уник.код абитуриента'].notna()].copy()
    
    # Нормализуем уникальные коды
    df_ss_filtered['УникальныйКод_норм'] = df_ss_filtered['Уник.код абитуриента'].apply(lambda x: normalize_unique_code(x, False))
    
    # Преобразуем дату
    df_ss_filtered['Дата подачи/отзыва'] = pd.to_datetime(df_ss_filtered['Дата подачи/отзыва'], format='%d.%m.%Y %H:%M', errors='coerce')
    
    # Добавляем флаг "у нас"
    df_ss_filtered['У_нас'] = df_ss_filtered['Куда подано'].apply(is_our_university)
    
    # Для каждого уникального кода берем последнюю запись
    df_ss_latest = df_ss_filtered.sort_values('Дата подачи/отзыва').groupby('УникальныйКод_норм').last().reset_index()
    
    return df_ss_latest

def detect_conflicts(df_1c, df_ss_consent):
    """Выявление конфликтов между системами"""
    conflicts = []
    ok_cases = []  # Случаи без конфликтов
    
    # Сначала найдем точные совпадения по нормализованным кодам
    processed_codes_1c = set()
    processed_codes_ss = set()
    
    # Этап 1: Обработка записей с совпадающими нормализованными кодами
    common_codes = set(df_1c['УникальныйКод_норм'].unique()) & set(df_ss_consent['УникальныйКод_норм'].unique())
    common_codes = {code for code in common_codes if code != ''}
    
    for code in common_codes:
        person_1c = df_1c[df_1c['УникальныйКод_норм'] == code]
        person_ss = df_ss_consent[df_ss_consent['УникальныйКод_норм'] == code]
        
        if not person_1c.empty and not person_ss.empty:
            result = process_person_conflict(person_1c.iloc[0], person_ss, person_1c.iloc[0]['УникальныйКод'])
            if result['Тип_конфликта']:
                if result['is_ok_case']:
                    ok_cases.append(result)
                else:
                    conflicts.append(result)
            
            processed_codes_1c.add(code)
            processed_codes_ss.add(code)
    
    # Этап 2: Поиск по ФИО для оставшихся записей
    processed_fio = set()
    
    # Обработка оставшихся записей из 1С (ищем по ФИО в СС)
    remaining_1c = df_1c[~df_1c['УникальныйКод_норм'].isin(processed_codes_1c)]
    
    for _, row_1c in remaining_1c.iterrows():
        fio_norm = row_1c['ФИО_норм']
        if fio_norm in processed_fio or not fio_norm:
            continue
            
        # Ищем этого человека в СС по ФИО
        person_ss = df_ss_consent[df_ss_consent['ФИО_норм'] == fio_norm]
        
        result = process_person_conflict(row_1c, person_ss, row_1c['УникальныйКод'])
        if result['Тип_конфликта']:
            if result['is_ok_case']:
                ok_cases.append(result)
            else:
                conflicts.append(result)
        
        processed_fio.add(fio_norm)
        # Помечаем коды СС как обработанные
        if not person_ss.empty:
            for ss_code in person_ss['УникальныйКод_норм'].unique():
                processed_codes_ss.add(ss_code)
    
    # Этап 3: Обработка оставшихся записей из СС
    remaining_ss = df_ss_consent[~df_ss_consent['УникальныйКод_норм'].isin(processed_codes_ss)]
    
    for fio_norm in remaining_ss['ФИО_норм'].unique():
        if fio_norm in processed_fio or not fio_norm:
            continue
            
        person_ss = remaining_ss[remaining_ss['ФИО_норм'] == fio_norm]
        
        # Создаем пустую запись для 1С
        empty_1c = pd.Series({
            'ФизическоеЛицо': '',
            'ФИО_норм': fio_norm,
            'Состояние': '',
            'ТипДоставки': '',
            'Период': None,
            'УникальныйКод': '',
            'ЭтоСНИЛС': ''
        })
        
        result = process_person_conflict(empty_1c, person_ss, person_ss.iloc[0]['Уник.код абитуриента'])
        if result['Тип_конфликта']:
            if result['is_ok_case']:
                ok_cases.append(result)
            else:
                conflicts.append(result)
        
        processed_fio.add(fio_norm)
    
    return conflicts, ok_cases

def process_person_conflict(row_1c, person_ss, primary_code):
    """Обработка конфликта для одного человека"""
    conflict_info = {
        'ФИО': '',
        'ФИО_оригинал': '',
        'Ссылка': '',
        'Уровень': '',
        'Тип_конфликта': '',
        'Состояние_1С': '',
        'Тип_доставки_1С': '',
        'Статус_СС': '',
        'Способ_подачи_СС': '',
        'Куда_подано': '',
        'Период_1С': '',
        'Дата_СС': '',
        'УникальныйКод': primary_code,
        'ЭтоСНИЛС': '',
        'Цвет': 'white',
        'is_ok_case': False
    }
    
    # Заполняем данные из 1С
    has_1c = not pd.isna(row_1c['ФизическоеЛицо']) and row_1c['ФизическоеЛицо'] != ''
    if has_1c:
        conflict_info['ФИО_оригинал'] = row_1c['ФизическоеЛицо']
        conflict_info['ФИО'] = row_1c['ФИО_норм']
        conflict_info['Состояние_1С'] = row_1c['Состояние']
        conflict_info['Тип_доставки_1С'] = row_1c['ТипДоставки']
        conflict_info['Период_1С'] = row_1c['Период']
        conflict_info['ЭтоСНИЛС'] = row_1c['ЭтоСНИЛС']
        
        # Если это СНИЛС, показываем это в отдельном поле, а в УникальныйКод оставляем исходный код
        if row_1c['ЭтоСНИЛС'] == 'Да':
            # Ищем оригинальный уникальный код в СС, если найден по ФИО
            if not person_ss.empty:
                conflict_info['УникальныйКод'] = person_ss.iloc[0]['Уник.код абитуриента']
            else:
                conflict_info['УникальныйКод'] = f"СНИЛС: {primary_code}"
    
    # Заполняем данные из СС
    has_ss = not person_ss.empty
    if has_ss:
        # Сначала ищем запись у нас, если нет - берем любую
        ss_our = person_ss[person_ss['У_нас'] == True]
        ss_other = person_ss[person_ss['У_нас'] == False]
        
        if not ss_our.empty:
            row_ss = ss_our.iloc[0]
        elif not ss_other.empty:
            row_ss = ss_other.iloc[0]
        else:
            row_ss = person_ss.iloc[0]
        
        # Заполняем недостающие данные из СС
        if not conflict_info['ФИО_оригинал']:
            conflict_info['ФИО_оригинал'] = row_ss['ФИО абитуриента']
            conflict_info['ФИО'] = row_ss['ФИО_норм']
        
        # Уровень образования
        if 'Базовые уровни ВО' in str(row_ss['Группа уровней образования']):
            conflict_info['Уровень'] = 'Бакалавр'
        elif 'Специализированные уровни ВО' in str(row_ss['Группа уровней образования']):
            conflict_info['Уровень'] = 'Магистр'
        else:
            conflict_info['Уровень'] = row_ss['Группа уровней образования']
        
        # Генерируем ссылку на основе Id абитуриента
        if not pd.isna(row_ss['Id абитуриента']):
            conflict_info['Ссылка'] = f"http://10.3.60.2/vo/cabinets/university/entrants-and-applications/entrants/{row_ss['Id абитуриента']}/info/agreements"
        
        # Заполняем УникальныйКод из СС, если не был заполнен из 1С
        if not has_1c or conflict_info['УникальныйКод'] == primary_code:
            conflict_info['УникальныйКод'] = row_ss['Уник.код абитуриента']
        
        conflict_info['Статус_СС'] = row_ss['Подано/отозвано']
        conflict_info['Способ_подачи_СС'] = row_ss['Способ подачи']
        conflict_info['Куда_подано'] = row_ss['Куда подано']
        conflict_info['Дата_СС'] = row_ss['Дата подачи/отзыва']
    
    # Определяем конфликты с новой логикой
    if has_1c and has_ss:
        # Определяем где подано согласие в СС
        ss_our_records = person_ss[person_ss['У_нас'] == True]
        ss_other_records = person_ss[person_ss['У_нас'] == False]
        
        # Проверяем есть ли активные согласия НЕ у нас
        active_other = ss_other_records[ss_other_records['Подано/отозвано'] == 'Подано']
        
        if not active_other.empty:
            # СЕРЬЕЗНЫЕ КОНФЛИКТЫ: согласие подано НЕ у нас, а в 1С у нас
            if row_1c['Состояние'] == 'Подано':
                other_row = active_other.iloc[0]
                if other_row['Способ подачи'] == 'Очно в вуз':
                    conflict_info['Тип_конфликта'] = 'СЕРЬЕЗНЫЙ: Подано очно НЕ у нас, в 1С подано'
                    conflict_info['Цвет'] = 'red1'
                else:  # Онлайн через ЕПГУ
                    conflict_info['Тип_конфликта'] = 'СЕРЬЕЗНЫЙ: Подано онлайн НЕ у нас, в 1С подано'
                    conflict_info['Цвет'] = 'red2'
        
        elif not ss_our_records.empty:
            # Есть записи у нас - проверяем их статус
            our_active = ss_our_records[ss_our_records['Подано/отозвано'] == 'Подано']
            
            if not our_active.empty:
                our_row = our_active.iloc[0]
                
                if row_1c['Состояние'] == 'Подано':
                    if our_row['Способ подачи'] == 'Очно в вуз' and row_1c['ТипДоставки'] == 'Лично':
                        # ВСЕ ОКЕЙ: очно у нас в СС и лично в 1С
                        conflict_info['Тип_конфликта'] = 'ВСЕ ОКЕЙ: Подано очно у нас в СС и лично в 1С'
                        conflict_info['Цвет'] = 'lightgreen1'
                        conflict_info['is_ok_case'] = True
                    elif our_row['Способ подачи'] == 'Онлайн через ЕПГУ' and row_1c['ТипДоставки'] == 'Суперсервис':
                        # ВСЕ ОКЕЙ: онлайн у нас в СС и онлайн в 1С
                        conflict_info['Тип_конфликта'] = 'ВСЕ ОКЕЙ: Подано онлайн у нас в СС и онлайн в 1С'
                        conflict_info['Цвет'] = 'lightgreen2'
                        conflict_info['is_ok_case'] = True
                    elif our_row['Способ подачи'] == 'Очно в вуз':
                        # ЛАЙТОВЫЕ КОНФЛИКТЫ: в СС очно у нас, но разные способы в 1С
                        conflict_info['Тип_конфликта'] = 'ЛАЙТОВЫЙ: Подано очно у нас в СС, онлайн в 1С'
                        conflict_info['Цвет'] = 'lightgreen3'
                    else:  # Онлайн через ЕПГУ
                        # СРЕДНИЕ КОНФЛИКТЫ: в СС онлайн у нас, но лично в 1С
                        conflict_info['Тип_конфликта'] = 'СРЕДНИЙ: Подано онлайн у нас в СС, лично в 1С'
                        conflict_info['Цвет'] = 'yellow2'
                
                elif row_1c['Состояние'] == 'Отозвано':
                    # Подано в СС у нас, но отозвано в 1С
                    if our_row['Способ подачи'] == 'Очно в вуз':
                        conflict_info['Тип_конфликта'] = 'ЛАЙТОВЫЙ: Подано очно у нас в СС, отозвано в 1С'
                        conflict_info['Цвет'] = 'lightgreen4'
                    else:
                        conflict_info['Тип_конфликта'] = 'СРЕДНИЙ: Подано онлайн у нас в СС, отозвано в 1С'
                        conflict_info['Цвет'] = 'yellow3'
            
            else:
                # Все записи у нас отозваны в СС
                if row_1c['Состояние'] == 'Подано':
                    conflict_info['Тип_конфликта'] = 'СРЕДНИЙ: Отозвано у нас в СС, подано в 1С'
                    conflict_info['Цвет'] = 'yellow4'
        
        else:
            # Есть записи в СС, проверяем статус "Подано в другой вуз"
            if row_1c['Состояние'] == 'Подано':
                ss_row = person_ss.iloc[0]
                if ss_row['Подано/отозвано'] == 'Подано в другой вуз':
                    if ss_row['Способ подачи'] == 'Очно в вуз':
                        conflict_info['Тип_конфликта'] = 'СЕРЬЕЗНЫЙ: Подано очно в другой вуз в СС, подано в 1С'
                        conflict_info['Цвет'] = 'red3'
                    else:  # Онлайн через ЕПГУ
                        conflict_info['Тип_конфликта'] = 'СЕРЬЕЗНЫЙ: Подано онлайн в другой вуз в СС, подано в 1С'
                        conflict_info['Цвет'] = 'red4'
                elif ss_row['Подано/отозвано'] == 'Отозвано':
                    conflict_info['Тип_конфликта'] = 'СРЕДНИЙ: Отозвано в СС, подано в 1С'
                    conflict_info['Цвет'] = 'yellow5'
    
    elif has_ss and not has_1c:
        # Есть в СС, нет в 1С
        ss_our = person_ss[person_ss['У_нас'] == True]
        ss_other = person_ss[person_ss['У_нас'] == False]
        
        if not ss_our.empty:
            our_active = ss_our[ss_our['Подано/отозвано'] == 'Подано']
            if not our_active.empty:
                our_row = our_active.iloc[0]
                if our_row['Способ подачи'] == 'Очно в вуз':
                    conflict_info['Тип_конфликта'] = 'ЛАЙТОВЫЙ: Подано очно у нас в СС, не найдено в 1С'
                    conflict_info['Цвет'] = 'lightgreen5'
                else:
                    conflict_info['Тип_конфликта'] = 'СРЕДНИЙ: Подано онлайн у нас в СС, не найдено в 1С'
                    conflict_info['Цвет'] = 'yellow6'
        
        elif not ss_other.empty:
            other_active = ss_other[ss_other['Подано/отозвано'] == 'Подано']
            if not other_active.empty:
                other_row = other_active.iloc[0]
                if other_row['Способ подачи'] == 'Очно в вуз':
                    conflict_info['Тип_конфликта'] = 'СЕРЬЕЗНЫЙ: Подано очно НЕ у нас в СС, не найдено в 1С'
                    conflict_info['Цвет'] = 'red5'
                else:
                    conflict_info['Тип_конфликта'] = 'СЕРЬЕЗНЫЙ: Подано онлайн НЕ у нас в СС, не найдено в 1С'
                    conflict_info['Цвет'] = 'red6'
        
        else:
            # Проверяем статус "Подано в другой вуз"
            ss_row = person_ss.iloc[0]
            if ss_row['Подано/отозвано'] == 'Подано в другой вуз':
                if ss_row['Способ подачи'] == 'Очно в вуз':
                    conflict_info['Тип_конфликта'] = 'СЕРЬЕЗНЫЙ: Подано очно в другой вуз в СС, не найдено в 1С'
                    conflict_info['Цвет'] = 'red7'
                else:  # Онлайн через ЕПГУ
                    conflict_info['Тип_конфликта'] = 'СЕРЬЕЗНЫЙ: Подано онлайн в другой вуз в СС, не найдено в 1С'
                    conflict_info['Цвет'] = 'red8'
    
    elif has_1c and not has_ss:
        # Есть в 1С, нет в СС
        if row_1c['Состояние'] == 'Подано':
            if row_1c['ТипДоставки'] == 'Лично':
                conflict_info['Тип_конфликта'] = 'СРЕДНИЙ: Подано лично в 1С, не найдено в СС'
                conflict_info['Цвет'] = 'orange1'
            else:
                conflict_info['Тип_конфликта'] = 'СРЕДНИЙ: Подано онлайн в 1С, не найдено в СС'
                conflict_info['Цвет'] = 'orange2'
    
    return conflict_info

def format_worksheet(ws, data, sheet_name):
    """Форматирование листа Excel"""
    # Определяем цвета заливки
    colors = {
        # Серьезные конфликты (красные)
        'red1': PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid'),    # Ярко-красный
        'red2': PatternFill(start_color='DC143C', end_color='DC143C', fill_type='solid'),    # Темно-красный
        'red3': PatternFill(start_color='B22222', end_color='B22222', fill_type='solid'),    # Огненный красный
        'red4': PatternFill(start_color='8B0000', end_color='8B0000', fill_type='solid'),    # Темно-красный
        'red5': PatternFill(start_color='CD5C5C', end_color='CD5C5C', fill_type='solid'),    # Индийский красный
        'red6': PatternFill(start_color='F08080', end_color='F08080', fill_type='solid'),    # Светло-коралловый
        'red7': PatternFill(start_color='FA8072', end_color='FA8072', fill_type='solid'),    # Лососевый
        'red8': PatternFill(start_color='E9967A', end_color='E9967A', fill_type='solid'),    # Темно-лососевый
        
        # Средние конфликты (желтые/оранжевые)
        'yellow1': PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid'),  # Желтый
        'yellow2': PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid'),  # Золотой
        'yellow3': PatternFill(start_color='FFA500', end_color='FFA500', fill_type='solid'),  # Оранжевый
        'yellow4': PatternFill(start_color='FF8C00', end_color='FF8C00', fill_type='solid'),  # Темно-оранжевый
        'yellow5': PatternFill(start_color='FFFF99', end_color='FFFF99', fill_type='solid'),  # Светло-желтый
        'yellow6': PatternFill(start_color='FFFFCC', end_color='FFFFCC', fill_type='solid'),  # Кремовый
        'orange1': PatternFill(start_color='FF7F50', end_color='FF7F50', fill_type='solid'),  # Коралловый
        'orange2': PatternFill(start_color='FF6347', end_color='FF6347', fill_type='solid'),  # Томатный
        
        # Лайтовые конфликты и ОК случаи (зеленые)
        'lightgreen1': PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid'),  # Светло-зеленый
        'lightgreen2': PatternFill(start_color='98FB98', end_color='98FB98', fill_type='solid'),  # Бледно-зеленый
        'lightgreen3': PatternFill(start_color='7CFC00', end_color='7CFC00', fill_type='solid'),  # Лаймово-зеленый
        'lightgreen4': PatternFill(start_color='9AFF9A', end_color='9AFF9A', fill_type='solid'),  # Мятно-зеленый
        'lightgreen5': PatternFill(start_color='00FA9A', end_color='00FA9A', fill_type='solid'),  # Средне-весенне-зеленый
        
        # Служебные
        'white': PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid'),
        'lightgray': PatternFill(start_color='F5F5F5', end_color='F5F5F5', fill_type='solid')
    }
    
    if data.empty:
        ws.cell(row=1, column=1, value="Данных нет")
        return
    
    # Записываем заголовки
    for col_num, column_title in enumerate(data.columns, 1):
        if column_title == 'Цвет':  # Пропускаем служебную колонку
            continue
        cell = ws.cell(row=1, column=col_num)
        cell.value = column_title
        cell.font = Font(bold=True, color='FFFFFF')
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.fill = PatternFill(start_color='4A90E2', end_color='4A90E2', fill_type='solid')
    
    # Записываем данные
    for row_num, (_, row) in enumerate(data.iterrows(), 2):
        color = row.get('Цвет', 'white')
        fill = colors.get(color, colors['white'])
        
        col_num = 1
        for column_name in data.columns:
            if column_name == 'Цвет':  # Пропускаем служебную колонку
                continue
                
            cell = ws.cell(row=row_num, column=col_num)
            cell.value = row[column_name]
            cell.fill = fill
            cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
            
            # Делаем ссылку кликабельной
            if column_name == 'Ссылка' and row[column_name]:
                cell.hyperlink = row[column_name]
                cell.font = Font(color='0000FF', underline='single')
            
            col_num += 1
    
    # Настраиваем ширину столбцов
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        
        # Особые случаи для ширины столбцов
        if any('Ссылка' in str(cell.value) for cell in column):
            ws.column_dimensions[column_letter].width = 15
            continue
        elif any('ФИО' in str(cell.value) for cell in column):
            max_length = 25
        elif any('Тип конфликта' in str(cell.value) for cell in column):
            max_length = 60
        elif any('Куда подано' in str(cell.value) for cell in column):
            max_length = 45
        else:
            # Автоматическое определение ширины
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            max_length = min(max_length + 2, 70)
        
        ws.column_dimensions[column_letter].width = max_length
    
    # Добавляем границы
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'), 
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = thin_border

def create_excel_report(conflicts, ok_cases, df_1c, df_ss_consent):
    """Создание Excel отчета"""
    # Создаем книгу Excel
    wb = Workbook()
    
    # Лист 1: Конфликты
    ws_conflicts = wb.active
    ws_conflicts.title = "Конфликты"
    
    if conflicts:
        df_conflicts = pd.DataFrame(conflicts)
        
        # Убираем дубли по основным полям (исключая "Это СНИЛС")
        dedup_columns = ['ФИО_оригинал', 'Ссылка', 'УникальныйКод', 'Тип_конфликта', 
                        'Состояние_1С', 'Тип_доставки_1С', 'Статус_СС', 
                        'Способ_подачи_СС', 'Куда_подано']
        df_conflicts = df_conflicts.drop_duplicates(subset=dedup_columns)
        
        # Сортируем по важности конфликтов
        color_priority = {
            # Серьезные (красные)
            'red1': 1, 'red2': 2, 'red3': 3, 'red4': 4, 'red5': 5, 'red6': 6, 'red7': 7, 'red8': 8,
            # Средние (желтые/оранжевые)  
            'yellow1': 9, 'yellow2': 10, 'yellow3': 11, 'yellow4': 12, 'yellow5': 13, 'yellow6': 14,
            'orange1': 15, 'orange2': 16,
            # Лайтовые (зеленые)
            'lightgreen3': 17, 'lightgreen4': 18, 'lightgreen5': 19,
            'white': 20
        }
        
        df_conflicts['Приоритет'] = df_conflicts['Цвет'].map(color_priority)
        df_conflicts = df_conflicts.sort_values('Приоритет').drop('Приоритет', axis=1)
        
        # Подготавливаем данные для вывода
        output_columns = ['ФИО_оригинал', 'Ссылка', 'УникальныйКод', 'ЭтоСНИЛС', 'Уровень', 'Тип_конфликта',
                         'Состояние_1С', 'Тип_доставки_1С', 'Статус_СС', 'Способ_подачи_СС', 'Куда_подано', 
                         'Период_1С', 'Дата_СС']
        
        display_names = ['ФИО', 'Ссылка', 'Уникальный код', 'Это СНИЛС', 'Уровень', 'Тип конфликта',
                        'Состояние 1С', 'Тип доставки 1С', 'Статус СС', 'Способ подачи СС', 'Куда подано',
                        'Период 1С', 'Дата СС']
        
        df_output_conflicts = df_conflicts[output_columns + ['Цвет']].copy()
        df_output_conflicts.columns = display_names + ['Цвет']
        
        format_worksheet(ws_conflicts, df_output_conflicts, "Конфликты")
        
        print(f"Всего конфликтов: {len(df_output_conflicts)}")
        
        # Статистика по типам конфликтов
        conflict_stats = df_output_conflicts['Тип конфликта'].value_counts()
        print("\nСтатистика конфликтов:")
        for conflict_type, count in conflict_stats.items():
            print(f"  {conflict_type}: {count}")
    else:
        ws_conflicts.cell(row=1, column=1, value="Конфликтов не найдено!")
    
    # Лист 2: ВСЕ ОКЕЙ случаи
    ws_ok = wb.create_sheet("ВСЕ ОКЕЙ")
    
    if ok_cases:
        df_ok = pd.DataFrame(ok_cases)
        
        # Убираем дубли по основным полям (исключая "Это СНИЛС")
        df_ok = df_ok.drop_duplicates(subset=dedup_columns)
        
        # Подготавливаем данные для вывода
        output_columns = ['ФИО_оригинал', 'Ссылка', 'УникальныйКод', 'ЭтоСНИЛС', 'Уровень', 'Тип_конфликта',
                         'Состояние_1С', 'Тип_доставки_1С', 'Статус_СС', 'Способ_подачи_СС', 'Куда_подано', 
                         'Период_1С', 'Дата_СС']
        
        display_names = ['ФИО', 'Ссылка', 'Уникальный код', 'Это СНИЛС', 'Уровень', 'Тип конфликта',
                        'Состояние 1С', 'Тип доставки 1С', 'Статус СС', 'Способ подачи СС', 'Куда подано',
                        'Период 1С', 'Дата СС']
        
        df_output_ok = df_ok[output_columns + ['Цвет']].copy()
        df_output_ok.columns = display_names + ['Цвет']
        
        format_worksheet(ws_ok, df_output_ok, "ВСЕ ОКЕЙ")
        
        print(f"Случаев ВСЕ ОКЕЙ: {len(df_output_ok)}")
        
        # Статистика по типам ОК случаев
        ok_stats = df_output_ok['Тип конфликта'].value_counts()
        print("\nСтатистика ВСЕ ОКЕЙ:")
        for ok_type, count in ok_stats.items():
            print(f"  {ok_type}: {count}")
    else:
        ws_ok.cell(row=1, column=1, value="Случаев ВСЕ ОКЕЙ не найдено!")
    
    # Создаем имя файла с датой
    today = datetime.now().strftime("%d.%m.%Y")
    filename = f"Сверка согласий {today}.xlsx"
    
    # Перезаписываем файл если существует
    if os.path.exists(filename):
        os.remove(filename)
    
    wb.save(filename)
    print(f"Отчет сохранен: {filename}")

def main():
    """Основная функция"""
    try:
        print("Начинаем упрощенную сверку согласий...")
        
        # Читаем файлы
        files = read_files()
        print(f"Загружено файлов: {len(files)}")
        
        # Обрабатываем данные из 1С
        df_1c_processed = process_1c_data(files['1c'])
        print(f"После обработки 1С: {len(df_1c_processed)} записей (после 19.06.2025)")
        
        # Обрабатываем данные согласий из СС
        df_ss_consent_processed = process_ss_consent_data(files['ss_consent'])
        print(f"После обработки согласий СС: {len(df_ss_consent_processed)} записей")
        
        # Выявляем конфликты и ОК случаи
        conflicts, ok_cases = detect_conflicts(df_1c_processed, df_ss_consent_processed)
        
        # Создаем отчет
        create_excel_report(conflicts, ok_cases, df_1c_processed, df_ss_consent_processed)
        
        print("Упрощенная сверка завершена успешно!")
        
    except Exception as e:
        print(f"Ошибка при выполнении сверки: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()
