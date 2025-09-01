#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ТОЧНЫЙ рабочий код пользователя + только безопасные оптимизации + ИСПРАВЛЕНИЕ БАГов актуальности и КГ
ВСЯ логика сохранена, добавлены:
- кэширование стилей Excel
- фильтрация по актуальности заявлений (кроме анализа статусов)
- исключение КГ со статусом "Отозвано" из всех подсчетов КГ
"""

import os
import glob
import csv
import logging
import shutil
import time
from datetime import datetime, timedelta
from functools import lru_cache
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ===================================
# КОНФИГУРАЦИЯ И КОНСТАНТЫ v4.2
# ===================================

class Config:
    """Центральная конфигурация приложения v4.2."""
    
    # Основные настройки
    UNIVERSITY_NAME = "ФГБОУ ВО ПГУТИ"
    EXCLUDED_FILES = ["новые люди.xlsx", "анализ статусов.xlsx", "подробный отчет.xlsx"]
    
    # Файлы результатов
    OUTPUT_FILES = {
        'filtered': "новые люди.xlsx",
        'analysis': "анализ статусов.xlsx", 
        'detailed': "подробный отчет.xlsx"
    }
    
    # Категории выгрузок
    CATEGORIES = {
        'bachelors': 'бакалавры',
        'masters': 'магистры'
    }
    
    # Столбцы для фильтрации
    REQUIRED_COLUMNS = ['ФИО', 'Пол', 'Актуальность', 'Источник', 'Вид заявления', 'Вид мест', 'Форма обучения']
    
    # Временные пороги (в часах)
    TIME_THRESHOLDS = {
        'fresh': 2,
        'attention': 24, 
        'delay': 36,
        'critical': 48
    }
    
    # Приоритетные статусы
    PRIORITY_STATUSES = {
        'Новое': 'красный',
        'Получено вузом': 'желтый',
        'На рассмотрении': 'зеленый', 
        'Ожидание результатов ВИ': 'синий',
        'Отозвано': 'серый'
    }
    
    # Кодировки для чтения файлов
    ENCODINGS = ['utf-8', 'cp1251', 'utf-8-sig']

class ExcelStyles:
    """Централизованные стили для Excel + ТОЛЬКО безопасное кэширование."""
    
    # Цветовая палитра
    COLORS = {
        'header': 'D0D0D0',
        'red': 'FFCCCB', 
        'yellow': 'FFFFE0',
        'green': 'E0FFE0',
        'blue': 'E0E6FF',
        'gray': 'D3D3D3',
        'gold': 'FFD700',
        'light_blue': 'F0F8FF',
        'light_yellow': 'FFFACD',
        'light_red': 'FFF0F0',
        'white': 'FFFFFF',
        'other': 'F0F0F0'
    }
    
    # Размеры шрифтов
    FONT_SIZES = {
        'title': 14,
        'subtitle': 12, 
        'header': 12,
        'data': 12,
        'small': 10
    }
    
    # БЕЗОПАСНАЯ ОПТИМИЗАЦИЯ: Кэшируем только стили
    @staticmethod
    @lru_cache(maxsize=32)
    def get_border():
        """Кэшированная граница для ячеек."""
        thin_border = Side(border_style="thin", color="000000")
        return Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
    
    @staticmethod
    @lru_cache(maxsize=64)
    def get_font(size_key='data', bold=False, color='000000'):
        """Кэшированный шрифт."""
        return Font(
            name='Times New Roman', 
            size=ExcelStyles.FONT_SIZES[size_key], 
            bold=bold,
            color=color
        )
    
    @staticmethod
    @lru_cache(maxsize=16)
    def get_alignment(horizontal='center', vertical='center'):
        """Кэшированное выравнивание."""
        return Alignment(horizontal=horizontal, vertical=vertical)
    
    @staticmethod
    @lru_cache(maxsize=32)
    def get_fill(color_key):
        """Кэшированная заливка."""
        color = ExcelStyles.COLORS.get(color_key, ExcelStyles.COLORS['white'])
        return PatternFill(start_color=color, end_color=color, fill_type='solid')

# ===================================
# ЛОГИРОВАНИЕ
# ===================================

def setup_logging():
    """Настройка логирования."""
    logging.basicConfig(
        level=logging.INFO,
        format='%(levelname)s: %(message)s',
        handlers=[logging.StreamHandler()]
    )
    return logging.getLogger(__name__)

def show_important_warnings():
    """Показывает важные предупреждения пользователю."""
    print("\n" + "="*80)
    print("🚨 " + " "*25 + "ВАЖНЫЕ ПРЕДУПРЕЖДЕНИЯ" + " "*25 + " 🚨")
    print("="*80)
    print("🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴")
    print()
    print("    ⚠️  ПЕРЕД ЗАПУСКОМ ПРОГРАММЫ ОБЯЗАТЕЛЬНО:")
    print()
    print("    1️⃣  ОБНОВИТЕ ФАЙЛЫ ВЫГРУЗКИ!")
    print("        📊 Скачайте самые свежие .xlsx файлы с данными")
    print("        📅 Убедитесь, что данные актуальные")
    print()
    print("    2️⃣  ЗАГРУЗИТЕ СПИСОК ФИО!")
    print("        📄 Обновите .txt файл со списком исключений")
    print("        ✅ Проверьте корректность написания ФИО")
    print()
    print("🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴 🔴")
    print("="*80)
    print()
    
    try:
        response = input("✅ Файлы обновлены? Продолжить? (y/n): ").strip().lower()
        if response not in ['y', 'yes', 'да', 'д']:
            print("🛑 Программа остановлена. Обновите файлы и перезапустите.")
            return False
    except KeyboardInterrupt:
        print("\n🛑 Программа остановлена пользователем.")
        return False
    
    return True

logger = setup_logging()

# ===================================
# НОВЫЕ УТИЛИТЫ v4.2 (ТОЧНО КАК У ВАС)
# ===================================

class FileNameAnalyzer:
    """Класс для анализа имен файлов."""
    
    @staticmethod
    def get_file_date(filename):
        """Получает дату файла (из времени создания или текущую)."""
        try:
            # Берем дату создания файла
            if os.path.exists(filename):
                creation_time = os.path.getctime(filename)
                file_date = datetime.fromtimestamp(creation_time)
                logger.info(f"📅 Дата создания файла '{filename}': {file_date.strftime('%d.%m.%Y')}")
                return file_date
            
        except Exception as e:
            logger.warning(f"⚠️  Не удалось получить дату файла '{filename}': {e}")
        
        # Если ничего не получилось, возвращаем текущую дату
        current_date = datetime.now()
        logger.info(f"📅 Используется текущая дата: {current_date.strftime('%d.%m.%Y')}")
        return current_date
    
    @staticmethod
    def analyze_filename_structure(filename):
        """Анализирует структуру имени файла."""
        base_name = filename.replace('.xlsx', '').replace('.xls', '')
        
        info = {
            'original': filename,
            'base_name': base_name,
            'file_date': FileNameAnalyzer.get_file_date(filename)
        }
        
        return info

class DirectoryManager:
    """Класс для управления структурой папок."""
    
    @staticmethod
    def create_work_structure(base_date=None):
        """Создает структуру рабочих папок."""
        if base_date is None:
            base_date = datetime.now()
        
        # Создаем папку с датой
        date_folder = base_date.strftime("%Y-%m-%d_выгрузка")
        
        # Создаем подпапки
        bachelors_folder = os.path.join(date_folder, Config.CATEGORIES['bachelors'])
        masters_folder = os.path.join(date_folder, Config.CATEGORIES['masters'])
        
        # Создаем все папки
        for folder in [date_folder, bachelors_folder, masters_folder]:
            os.makedirs(folder, exist_ok=True)
            logger.info(f"📁 Создана папка: {folder}")
        
        return {
            'base': date_folder,
            'bachelors': bachelors_folder,
            'masters': masters_folder
        }
    
    @staticmethod
    def move_file_to_category_folder(file_path, category_folder):
        """Перемещает файл в папку категории."""
        filename = os.path.basename(file_path)
        destination = os.path.join(category_folder, filename)
        
        try:
            shutil.copy2(file_path, destination)
            logger.info(f"📋 Файл скопирован: {filename} → {category_folder}")
            return destination
        except Exception as e:
            logger.error(f"❌ Ошибка копирования файла: {e}")
            return None

class FileTypeDetector:
    """Класс для подсчета строк в Excel файлах."""
    
    @staticmethod
    def count_rows_in_excel(file_path):
        """Подсчитывает количество строк с данными в Excel файле."""
        try:
            wb = load_workbook(file_path)
            ws = wb.active
            
            # Считаем строки с данными (пропускаем заголовок)
            data_rows = 0
            for row in ws.iter_rows(min_row=2, values_only=True):
                if any(row):  # Если в строке есть хотя бы одно значение
                    data_rows += 1
            
            return data_rows
        except Exception as e:
            logger.warning(f"⚠️  Ошибка подсчета строк в {file_path}: {e}")
            return 0
    
    @staticmethod
    def ask_user_for_file_and_category(files_info):
        """Спрашивает пользователя о выборе файла и его категории."""
        print(f"\n📋 Найдено файлов: {len(files_info)}")
        
        if len(files_info) == 1:
            # Один файл - спрашиваем только категорию
            file_info = files_info[0]
            print(f"📊 Файл: {file_info['name']} ({file_info['rows']} строк)")
            category = FileTypeDetector._ask_category()
            if category:
                return [(file_info, category)]
        else:
            # Несколько файлов - спрашиваем какие обрабатывать
            print("\n📊 Доступные файлы:")
            for i, file_info in enumerate(files_info, 1):
                print(f"   {i}. {file_info['name']} ({file_info['rows']} строк)")
            
            print("\n📋 Выберите файлы для обработки:")
            print("   a - Обработать все файлы")
            print("   1,2,3 - Номера конкретных файлов (через запятую)")
            print("   1 - Только один файл")
            
            try:
                choice = input("Ваш выбор: ").strip()
                
                if choice.lower() == 'a':
                    # Обрабатываем все файлы
                    selected_files = []
                    for file_info in files_info:
                        print(f"\n📊 Файл: {file_info['name']}")
                        category = FileTypeDetector._ask_category()
                        if category:
                            selected_files.append((file_info, category))
                    return selected_files
                else:
                    # Обрабатываем выбранные файлы
                    indices = [int(x.strip()) - 1 for x in choice.split(',')]
                    selected_files = []
                    
                    for idx in indices:
                        if 0 <= idx < len(files_info):
                            file_info = files_info[idx]
                            print(f"\n📊 Файл: {file_info['name']}")
                            category = FileTypeDetector._ask_category()
                            if category:
                                selected_files.append((file_info, category))
                    
                    return selected_files
                    
            except (ValueError, IndexError):
                print("❌ Неверный выбор. Обрабатывается первый файл.")
                file_info = files_info[0]
                category = FileTypeDetector._ask_category()
                if category:
                    return [(file_info, category)]
        
        return []
    
    @staticmethod
    def _ask_category():
        """Спрашивает категорию у пользователя."""
        print("📚 Уровень образования:")
        print("   1. Бакалавры") 
        print("   2. Магистры")
        
        while True:
            try:
                choice = input("Выберите уровень (1 или 2): ").strip()
                if choice == '1':
                    return 'bachelors'
                elif choice == '2':
                    return 'masters'
                else:
                    print("❌ Пожалуйста, введите 1 или 2")
            except KeyboardInterrupt:
                print("\n🛑 Процесс прерван пользователем")
                return None

# ===================================
# ОБНОВЛЕННЫЕ КЛАССЫ v4.2 (С ФИЛЬТРАЦИЕЙ ПО АКТУАЛЬНОСТИ И СТАТУСУ КГ)
# ===================================

class ExcelFormatter:
    """Класс для централизованного форматирования Excel."""
    
    @staticmethod
    def apply_cell_style(cell, font_size='data', bold=False, bg_color='white', 
                        h_align='center', v_align='center', add_border=True):
        """Применяет стиль к ячейке."""
        cell.font = ExcelStyles.get_font(font_size, bold)
        cell.alignment = ExcelStyles.get_alignment(h_align, v_align)
        cell.fill = ExcelStyles.get_fill(bg_color)
        if add_border:
            cell.border = ExcelStyles.get_border()
    
    @staticmethod
    def format_header_row(ws, row_num, headers, start_col=1):
        """Форматирует строку заголовков."""
        for col_idx, header in enumerate(headers, start_col):
            cell = ws.cell(row=row_num, column=col_idx, value=header)
            ExcelFormatter.apply_cell_style(cell, 'header', bold=True, bg_color='header')
    
    @staticmethod
    def format_data_row(ws, row_num, data, start_col=1, bg_color='white'):
        """Форматирует строку с данными."""
        for col_idx, value in enumerate(data, start_col):
            cell = ws.cell(row=row_num, column=col_idx, value=value)
            ExcelFormatter.apply_cell_style(cell, 'data', bg_color=bg_color)
    
    @staticmethod
    def format_title(ws, row_num, title, merge_range):
        """Форматирует заголовок листа."""
        ws.cell(row=row_num, column=1, value=title)
        ws.merge_cells(merge_range)
        cell = ws.cell(row=row_num, column=1)
        ExcelFormatter.apply_cell_style(cell, 'title', bold=True)
    
    @staticmethod
    def format_summary_cell(ws, row_num, col_num, value, font_size='data', bold=False, bg_color='white'):
        """Форматирует отдельную ячейку с полным стилем."""
        cell = ws.cell(row=row_num, column=col_num, value=value)
        ExcelFormatter.apply_cell_style(cell, font_size, bold, bg_color)
        return cell
    
    @staticmethod
    def auto_adjust_columns(ws, max_width=50):
        """Автоматически подбирает ширину столбцов (безопасно для объединенных ячеек)."""
        for col_num in range(1, ws.max_column + 1):
            max_length = 0
            column_letter = get_column_letter(col_num)
            
            # Проходим по всем строкам в этом столбце
            for row_num in range(1, ws.max_row + 1):
                try:
                    cell = ws.cell(row=row_num, column=col_num)
                    if hasattr(cell, 'value') and cell.value is not None:
                        cell_length = len(str(cell.value))
                        max_length = max(max_length, cell_length)
                except:
                    # Пропускаем проблемные ячейки (например, объединенные)
                    continue
            
            # Устанавливаем ширину с разумными ограничениями
            if max_length > 0:
                adjusted_width = min(max_length + 2, max_width)
            else:
                adjusted_width = 15  # Минимальная ширина по умолчанию
            
            ws.column_dimensions[column_letter].width = adjusted_width

class DataProcessor:
    """Класс для обработки данных с фильтрацией по актуальности."""
    
    @staticmethod
    def filter_by_actual_applications(data):
        """
        🆕 НОВАЯ ФУНКЦИЯ: Фильтрует данные по актуальности заявлений.
        
        Логика:
        1. Группируем записи по ФИО
        2. Для каждого человека проверяем, есть ли у него хотя бы одно действующее заявление
        3. Если есть - оставляем только действующие записи этого человека
        4. Если у человека ВСЕ заявления отозваны - исключаем его полностью
        """
        if not data:
            return []
        
        logger.info("🔍 Фильтрация по актуальности заявлений...")
        
        # Группируем записи по ФИО
        people_records = {}
        for row in data:
            fio = str(row.get('ФИО', '')).strip()
            if fio:
                if fio not in people_records:
                    people_records[fio] = []
                people_records[fio].append(row)
        
        filtered_data = []
        excluded_people = 0
        excluded_records = 0
        
        for fio, person_records in people_records.items():
            # Проверяем, есть ли у человека хотя бы одно действующее заявление
            has_actual_application = any(
                str(row.get('Актуальность', '')).strip().lower() == 'действующее' 
                for row in person_records
            )
            
            if has_actual_application:
                # Оставляем только действующие записи этого человека
                actual_records = [
                    row for row in person_records 
                    if str(row.get('Актуальность', '')).strip().lower() == 'действующее'
                ]
                filtered_data.extend(actual_records)
                excluded_records += len(person_records) - len(actual_records)
            else:
                # У человека нет действующих заявлений - исключаем полностью
                excluded_people += 1
                excluded_records += len(person_records)
        
        logger.info(f"✅ Фильтрация завершена:")
        logger.info(f"   📊 Исходных записей: {len(data)}")
        logger.info(f"   ✅ Оставлено записей: {len(filtered_data)}")
        logger.info(f"   ❌ Исключено записей: {excluded_records}")
        logger.info(f"   👤 Исключено людей без актуальных заявлений: {excluded_people}")
        
        return filtered_data
    
    @staticmethod
    def filter_by_kg_status(data):
        """
        🆕 НОВАЯ ФУНКЦИЯ: Фильтрует КГ по статусу (исключает КГ со статусом "Отозвано").
        
        Логика:
        - Исключаем записи где поле "Статус" == "Отозвано"
        - Это отдельная фильтрация от актуальности заявлений
        """
        if not data:
            return []
        
        logger.info("🔍 Фильтрация КГ по статусу (исключение отозванных КГ)...")
        
        filtered_data = []
        excluded_kg = 0
        
        for row in data:
            kg_status = str(row.get('Статус', '')).strip().lower()
            
            if kg_status != 'отозвано':
                filtered_data.append(row)
            else:
                excluded_kg += 1
        
        logger.info(f"✅ Фильтрация КГ завершена:")
        logger.info(f"   📊 Исходных КГ: {len(data)}")
        logger.info(f"   ✅ Оставлено КГ: {len(filtered_data)}")
        logger.info(f"   ❌ Исключено отозванных КГ: {excluded_kg}")
        
        return filtered_data
    
    @staticmethod
    def remove_full_duplicates(data):
        """Удаляет полностью идентичные строки (с оптимизацией)."""
        if not data:
            return []
        
        logger.info(f"Удаление дубликатов из {len(data)} записей...")
        
        # Используем множество для быстрого поиска
        seen_signatures = set()
        unique_data = []
        
        for row in data:
            # Создаем хэш-подпись строки для быстрого сравнения
            row_items = []
            for key in sorted(row.keys()):
                value = row[key]
                if value is None:
                    value = "None"
                row_items.append(f"{key}:{str(value)}")
            
            row_signature = "|".join(row_items)
            
            if row_signature not in seen_signatures:
                seen_signatures.add(row_signature)
                unique_data.append(row)
        
        removed_count = len(data) - len(unique_data)
        if removed_count > 0:
            logger.info(f"✅ Удалено полных дубликатов: {removed_count}")
        else:
            logger.info("ℹ️  Полных дубликатов не найдено")
        
        return unique_data
    
    @staticmethod
    def remove_duplicates_by_fio(data):
        """Удаляет дубликаты по ФИО (оставляет первое вхождение)."""
        seen_fio = set()
        unique_data = []
        
        for row in data:
            fio = str(row.get('ФИО', '')).strip()
            if fio and fio not in seen_fio:
                seen_fio.add(fio)
                unique_data.append(row)
        
        return unique_data
    
    @staticmethod
    def remove_duplicates_by_output_fields(data, output_fields):
        """Удаляет дубликаты по конкретным полям, которые будут выводиться в таблицу."""
        if not data or not output_fields:
            return data
        
        seen_signatures = set()
        unique_data = []
        
        for row in data:
            # Создаем подпись только по полям, которые будут выводиться
            row_signature = "|".join([
                f"{field}:{str(row.get(field, ''))}" for field in output_fields
            ])
            
            if row_signature not in seen_signatures:
                seen_signatures.add(row_signature)
                unique_data.append(row)
        
        removed_count = len(data) - len(unique_data)
        if removed_count > 0:
            logger.info(f"✅ Удалено дубликатов по выводимым полям: {removed_count}")
        
        return unique_data
    
    @staticmethod
    def get_time_difference_hours(date_value):
        """Возвращает разность в часах от указанной даты до текущего момента."""
        parsed_date = DateParser.parse_date(date_value)
        if not parsed_date:
            return None
        
        now = datetime.now()
        diff = now - parsed_date
        return diff.total_seconds() / 3600
    
    @staticmethod
    def format_time_difference(date_value):
        """Форматирует разность времени для отображения."""
        hours_diff = DataProcessor.get_time_difference_hours(date_value)
        if hours_diff is None:
            return "Нет данных"
        
        if hours_diff < 1:
            minutes = int(hours_diff * 60)
            return f"{minutes} минут"
        elif hours_diff < 24:
            return f"{hours_diff:.1f} часов"
        else:
            days = hours_diff / 24
            return f"{days:.1f} дней"

class DateParser:
    """Класс для парсинга дат."""
    
    DATE_FORMATS = [
        '%Y-%m-%d %H:%M:%S',
        '%d.%m.%Y %H:%M:%S',
        '%d.%m.%Y %H:%M',
        '%Y-%m-%d',
        '%d.%m.%Y',
        '%d/%m/%Y %H:%M:%S',
        '%d/%m/%Y'
    ]
    
    @staticmethod
    def parse_date(date_value):
        """Парсит дату из различных форматов с улучшенной обработкой пустых значений."""
        if not date_value or date_value in ['', 'None', None]:
            return None
        
        if isinstance(date_value, datetime):
            return date_value
        
        # Очищаем и проверяем строку
        date_str = str(date_value).strip()
        if not date_str or date_str.lower() in ['none', 'nan', 'null', '']:
            return None
        
        for fmt in DateParser.DATE_FORMATS:
            try:
                return datetime.strptime(date_str, fmt)
            except ValueError:
                continue
        
        # Если не удалось распарсить, логируем и возвращаем None
        logger.warning(f"Не удалось распарсить дату: '{date_str}'")
        return None
    
    @staticmethod
    def format_date_for_display(date_value):
        """Форматирует дату для отображения в Excel."""
        parsed_date = DateParser.parse_date(date_value)
        if parsed_date:
            return parsed_date.strftime('%d.%m.%Y %H:%M')
        return "Нет данных"
    
    @staticmethod
    def format_date_short(date_value):
        """Форматирует дату в короткий формат."""
        parsed_date = DateParser.parse_date(date_value)
        if parsed_date:
            return parsed_date.strftime('%d.%m.%Y')
        return "Нет данных"

class FileManager:
    """Класс для работы с файлами v4.2."""
    
    @staticmethod
    def find_excel_files_in_directory():
        """Находит Excel файлы в текущей папке."""
        logger.info("🔍 Поиск Excel файлов...")
        
        excel_files = glob.glob("*.xlsx")
        excel_files = [f for f in excel_files if f not in Config.EXCLUDED_FILES]
        
        if not excel_files:
            raise FileNotFoundError("Excel файлы с данными не найдены в текущей папке")
        
        # Анализируем каждый файл
        files_info = []
        for file_path in excel_files:
            file_info = {
                'path': file_path,
                'name': os.path.basename(file_path),
                'rows': FileTypeDetector.count_rows_in_excel(file_path),
                'filename_analysis': FileNameAnalyzer.analyze_filename_structure(file_path)
            }
            files_info.append(file_info)
        
        return files_info
    
    @staticmethod
    def find_fio_file_in_directory():
        """Находит TXT файл со списком ФИО."""
        txt_files = glob.glob("*.txt")
        
        if not txt_files:
            raise FileNotFoundError("TXT файл со списком ФИО не найден в текущей папке")
        elif len(txt_files) > 1:
            logger.info("Найдено несколько TXT файлов:")
            for i, file in enumerate(txt_files):
                logger.info(f"   {i+1}. {file}")
            try:
                choice = input("Выберите номер файла: ")
                txt_file = txt_files[int(choice)-1]
            except (ValueError, IndexError):
                txt_file = txt_files[0]
                logger.info(f"Используется первый файл: {txt_file}")
        else:
            txt_file = txt_files[0]
        
        logger.info(f"✅ Найден TXT файл: {txt_file}")
        return txt_file
    
    @staticmethod
    def read_excel_file(file_path):
        """Читает Excel файл с валидацией."""
        try:
            logger.info(f"📖 Чтение Excel файла: {file_path}")
            wb = load_workbook(file_path)
            ws = wb.active
            
            if ws is None:
                raise ValueError("Не найден активный лист в Excel файле")
            
            # Получаем заголовки
            headers = []
            for cell in ws[1]:
                if cell.value:
                    headers.append(str(cell.value).strip())
                else:
                    headers.append("")
            
            if not headers:
                raise ValueError("Не найдены заголовки в Excel файле")
            
            # Читаем данные
            data = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if any(row):  # Пропускаем пустые строки
                    row_dict = {}
                    for i, value in enumerate(row):
                        if i < len(headers):
                            row_dict[headers[i]] = value
                    data.append(row_dict)
            
            logger.info(f"✅ Прочитано {len(data)} записей с {len(headers)} столбцами")
            return data, headers
            
        except Exception as e:
            logger.error(f"❌ Ошибка чтения Excel файла: {e}")
            raise
    
    @staticmethod
    def read_fio_list(file_path):
        """Читает список ФИО из текстового файла."""
        fio_set = set()
        
        logger.info(f"📖 Чтение списка ФИО: {file_path}")
        
        # Пробуем разные кодировки
        for encoding in Config.ENCODINGS:
            try:
                with open(file_path, 'r', encoding=encoding) as f:
                    for line in f:
                        fio = line.strip()
                        if fio:
                            fio_set.add(fio.strip())  # Двойной strip для надежности
                logger.info(f"✅ Прочитано {len(fio_set)} ФИО (кодировка: {encoding})")
                return fio_set
            except UnicodeDecodeError:
                continue
        
        # Если все кодировки не подошли
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            for line in f:
                fio = line.strip()
                if fio:
                    fio_set.add(fio.strip())
        
        logger.warning(f"⚠️  Использована кодировка utf-8 с игнорированием ошибок")
        logger.info(f"✅ Прочитано {len(fio_set)} ФИО")
        return fio_set

# ===================================
# АНАЛИТИЧЕСКИЕ КЛАССЫ (БЕЗ ИЗМЕНЕНИЙ ДЛЯ АНАЛИЗА СТАТУСОВ)
# ===================================

class StatusAnalyzer:
    """Класс для анализа статусов заявлений - БЕЗ ФИЛЬТРАЦИИ ПО АКТУАЛЬНОСТИ."""
    
    def __init__(self, data):
        self.data = data  # Используем ВСЕ данные без фильтрации!
        self.analysis_result = None
    
    def analyze(self):
        """Выполняет полный анализ статусов."""
        logger.info("📊 Анализ статусов заявлений (ВСЕ данные, без фильтрации по актуальности)...")
        
        status_counts = {}
        time_analysis = {
            'less_2h': {'count': 0, 'rows': []},
            'more_2h': {'count': 0, 'rows': []},
            'more_24h': {'count': 0, 'rows': []},
            'more_36h': {'count': 0, 'rows': []},
            'more_48h': {'count': 0, 'rows': []}
        }
        
        critical_statuses = ['Новое', 'Получено вузом']
        
        for row in self.data:
            status = row.get('Статус', '')
            if status:
                status_counts[status] = status_counts.get(status, 0) + 1
                
                # Анализ времени только для критичных статусов
                if status in critical_statuses:
                    self._analyze_timing(row, time_analysis)
        
        self.analysis_result = {
            'status_counts': status_counts,
            'priority_statuses': Config.PRIORITY_STATUSES,
            'time_analysis': time_analysis
        }
        
        logger.info(f"✅ Проанализировано {len(self.data)} заявлений")
        return self.analysis_result
    
    def _analyze_timing(self, row, time_analysis):
        """Анализирует временные характеристики заявления."""
        edit_date = row.get('Дата изменения') or row.get('Дата редактирования')
        create_date = (row.get('Дата регистрации') or 
                      row.get('Дата создания') or 
                      row.get('Дата создания заявления'))
        
        target_date = edit_date if edit_date else create_date
        hours_diff = DataProcessor.get_time_difference_hours(target_date)
        
        if hours_diff is not None:
            if hours_diff < Config.TIME_THRESHOLDS['fresh']:
                time_analysis['less_2h']['count'] += 1
                time_analysis['less_2h']['rows'].append(row)
            elif hours_diff < Config.TIME_THRESHOLDS['attention']:
                time_analysis['more_2h']['count'] += 1
                time_analysis['more_2h']['rows'].append(row)
            elif hours_diff < Config.TIME_THRESHOLDS['delay']:
                time_analysis['more_24h']['count'] += 1
                time_analysis['more_24h']['rows'].append(row)
            elif hours_diff < Config.TIME_THRESHOLDS['critical']:
                time_analysis['more_36h']['count'] += 1
                time_analysis['more_36h']['rows'].append(row)
            else:
                time_analysis['more_48h']['count'] += 1
                time_analysis['more_48h']['rows'].append(row)

class DetailedAnalyzer:
    """Класс для подробного анализа данных - С ФИЛЬТРАЦИЕЙ ПО АКТУАЛЬНОСТИ И СТАТУСУ КГ."""
    
    def __init__(self, data):
        # 🆕 ПРИМЕНЯЕМ ДВОЙНУЮ ФИЛЬТРАЦИЮ для подробного отчета:
        # 1. Фильтрация по актуальности заявлений
        filtered_by_actuality = DataProcessor.filter_by_actual_applications(data)
        # 2. Фильтрация по статусу КГ (исключаем отозванные КГ)
        self.data = DataProcessor.filter_by_kg_status(filtered_by_actuality)
    
    def analyze_sources(self):
        """Анализирует источники поступления."""
        sources_count = {}
        sources_people = {}
        seen_people = set()
        
        for row in self.data:
            source = row.get('Источник', 'Не указано')
            fio = str(row.get('ФИО', '')).strip()
            
            # По КГ
            sources_count[source] = sources_count.get(source, 0) + 1
            
            # По людям
            if fio and fio not in seen_people:
                seen_people.add(fio)
                sources_people[source] = sources_people.get(source, 0) + 1
        
        return {
            'kg_stats': sources_count,
            'people_stats': sources_people,
            'total_kg': sum(sources_count.values()),
            'total_people': len(seen_people)
        }
    
    def analyze_places(self):
        """Анализирует виды мест."""
        places_count = {}
        places_people = {}
        seen_people = set()
        
        for row in self.data:
            place_type = row.get('Вид мест', 'Не указано')
            fio = str(row.get('ФИО', '')).strip()
            
            places_count[place_type] = places_count.get(place_type, 0) + 1
            
            if fio and fio not in seen_people:
                seen_people.add(fio)
                places_people[place_type] = places_people.get(place_type, 0) + 1
        
        return {
            'kg_stats': places_count,
            'people_stats': places_people,
            'total_kg': sum(places_count.values()),
            'total_people': len(seen_people)
        }
    
    def analyze_programs(self):
        """Анализирует направления и программы с разбивкой по видам мест."""
        directions_first_priority = {}  # ДОБАВЛЕНО: подсчет КГ по 1 приоритету
        directions_count = {}
        programs_count = {}
        directions_by_place_type = {}
        programs_by_place_type = {}
        
        # Собираем все уникальные виды мест
        place_types = set()
        
        for row in self.data:
            direction = row.get('НПС/УГСН', 'Не указано')
            program = row.get('Обр.программа', 'Не указано')
            place_type = row.get('Вид мест', 'Не указано')
            
            priority = str(row.get('Приоритет', '')).strip()
            if priority == '1':
                directions_first_priority[direction] = directions_first_priority.get(direction, 0) + 1
            
            place_types.add(place_type)
            
            # Общий подсчет
            directions_count[direction] = directions_count.get(direction, 0) + 1
            programs_count[program] = programs_count.get(program, 0) + 1
            
            # Подсчет по видам мест для направлений
            if direction not in directions_by_place_type:
                directions_by_place_type[direction] = {}
            directions_by_place_type[direction][place_type] = directions_by_place_type[direction].get(place_type, 0) + 1
            
            # Подсчет по видам мест для программ
            if program not in programs_by_place_type:
                programs_by_place_type[program] = {}
            programs_by_place_type[program][place_type] = programs_by_place_type[program].get(place_type, 0) + 1
        
        return {
            'directions': directions_count,
            'programs': programs_count,
            'directions_by_place_type': directions_by_place_type,
            'programs_by_place_type': programs_by_place_type,
            'directions_first_priority': directions_first_priority,
            'place_types': sorted(list(place_types))
        }
    
    def analyze_agreements_our_university(self):
        """Анализирует согласия в наш вуз."""
        online_agreements = []
        offline_agreements = []
        seen_fio = set()
        
        for row in self.data:
            agreement_place = str(row.get('Куда подано согласие', '')).strip()
            fio = str(row.get('ФИО', '')).strip()
            
            if Config.UNIVERSITY_NAME in agreement_place and fio and fio not in seen_fio:
                seen_fio.add(fio)
                
                online = str(row.get('Согласие подано онлайн', '')).lower() in ['true', 'истина', '1', 'да']
                offline = str(row.get('Согласие подано очно', '')).lower() in ['true', 'истина', '1', 'да']
                
                if online:
                    online_agreements.append(row)
                if offline:
                    offline_agreements.append(row)
        
        return {
            'online': online_agreements,
            'offline': offline_agreements,
            'total': len(seen_fio)
        }
    
    def analyze_agreements_other_universities(self):
        """Анализирует согласия в другие вузы."""
        other_agreements = []
        seen_fio = set()
        
        for row in self.data:
            agreement_place = str(row.get('Куда подано согласие', '')).strip()
            fio = str(row.get('ФИО', '')).strip()
            
            if (agreement_place and 
                agreement_place not in ['', 'None', 'Не указано'] and 
                Config.UNIVERSITY_NAME not in agreement_place and 
                fio and fio not in seen_fio):
                
                seen_fio.add(fio)
                other_agreements.append(row)
        
        return other_agreements
    
    def analyze_agreement_methods(self):
        """Анализирует способы подачи согласий."""
        online_people = set()
        offline_people = set()
        both_people = set()
        our_agreements_people = set()
        all_people = set()
        
        # Собираем всех людей и тех, кто подал согласие в ПГУТИ
        for row in self.data:
            agreement_place = str(row.get('Куда подано согласие', '')).strip()
            fio = str(row.get('ФИО', '')).strip()
            
            if fio:
                all_people.add(fio)
                
                # Если согласие подано в наш вуз
                if Config.UNIVERSITY_NAME in agreement_place:
                    our_agreements_people.add(fio)
                    
                    online = str(row.get('Согласие подано онлайн', '')).lower() in ['true', 'истина', '1', 'да']
                    offline = str(row.get('Согласие подано очно', '')).lower() in ['true', 'истина', '1', 'да']
                    
                    if online and offline:
                        both_people.add(fio)
                    elif online:
                        online_people.add(fio)
                    elif offline:
                        offline_people.add(fio)
        
        # Убираем пересечения
        online_only = online_people - both_people
        offline_only = offline_people - both_people
        
        # Люди, которые НЕ подали согласие в ПГУТИ вообще
        none_people = all_people - our_agreements_people
        
        return {
            'online_only': len(online_only),
            'offline_only': len(offline_only),
            'both': len(both_people),
            'none': len(none_people),  # Теперь это правильное количество
            'total': len(our_agreements_people)
        }
    
    def analyze_no_agreements(self):
        """Анализирует людей, которые не подали согласий вообще никуда."""
        no_agreements = []
        seen_fio = set()
        
        for row in self.data:
            agreement_place = str(row.get('Куда подано согласие', '')).strip()
            fio = str(row.get('ФИО', '')).strip()
            
            # Люди, у которых вообще нет согласий или пустое поле
            if (fio and fio not in seen_fio and 
                (not agreement_place or 
                 agreement_place in ['', 'None', 'Не указано', 'ЛОЖЬ', 'FALSE', 'false'])):
                
                seen_fio.add(fio)
                no_agreements.append(row)
        
        return no_agreements
    
    def analyze_dormitory_needs(self):
        """Анализирует потребность в общежитии."""
        # Находим всех, кому нужно общежитие
        dormitory_needed = []
        for row in self.data:
            needs_dormitory = str(row.get('Необходимость в общежитии', '')).lower() in ['true', 'истина', '1', 'да']
            if needs_dormitory:
                dormitory_needed.append(row)
        
        # Подсчитываем уникальных людей и статистику
        unique_people = set()
        forms_count = {}
        cities_count = {}
        
        for row in dormitory_needed:
            fio = str(row.get('ФИО', '')).strip()
            if fio:
                unique_people.add(fio)
                
                # Статистика по формам обучения
                form = row.get('Форма обучения', 'Не указано')
                forms_count[form] = forms_count.get(form, 0) + 1
                
                # Статистика по городам
                city = str(row.get('Место рождения', '')).strip()
                if city:
                    if ',' in city:
                        city_name = city.split(',')[-1].strip()
                    else:
                        city_name = city.split()[-1] if city.split() else city
                    cities_count[city_name] = cities_count.get(city_name, 0) + 1
        
        return {
            'records': dormitory_needed,  # Не удаляем дубликаты здесь!
            'unique_people_count': len(unique_people),
            'forms_stats': forms_count,
            'cities_stats': cities_count
        }
    
    def analyze_foreign_citizens(self):
        """Анализирует иностранных граждан."""
        foreigners = []
        seen_fio = set()
        
        for row in self.data:
            country = str(row.get('Страна выдачи', '')).strip().upper()
            fio = str(row.get('ФИО', '')).strip()
            
            if (country and 
                country not in ['РОССИЯ', 'RUSSIA', '', 'None', 'Не указано'] and 
                fio and fio not in seen_fio):
                
                foreigners.append(row)
                seen_fio.add(fio)
        
        return foreigners
    
    def analyze_study_forms(self):
        """Анализирует формы обучения."""
        forms_count = {}
        forms_people = {}
        seen_people = set()
        
        for row in self.data:
            form = row.get('Форма обучения', 'Не указано')
            fio = str(row.get('ФИО', '')).strip()
            
            forms_count[form] = forms_count.get(form, 0) + 1
            
            if fio and fio not in seen_people:
                seen_people.add(fio)
                forms_people[form] = forms_people.get(form, 0) + 1
        
        return {
            'kg_stats': forms_count,
            'people_stats': forms_people,
            'total_kg': sum(forms_count.values()),
            'total_people': len(seen_people)
        }

# ===================================
# ПОСТРОИТЕЛИ ОТЧЕТОВ (ТОЧНО КАК У ВАС)
# ===================================

class AnalysisReportBuilder:
    """Класс для создания аналитического отчета по статусам."""
    
    def __init__(self, data, output_file, category_label=""):
        self.data = data  # БЕЗ ФИЛЬТРАЦИИ для анализа статусов!
        self.output_file = output_file
        self.category_label = category_label
        self.analyzer = StatusAnalyzer(data)  # StatusAnalyzer НЕ фильтрует данные
    
    def create_report(self):
        """Создает полный аналитический отчет."""
        logger.info(f"📊 Создание аналитического отчета {self.category_label}...")
        
        analysis = self.analyzer.analyze()
        wb = Workbook()
        wb.remove(wb.active)
        
        # Создаем листы
        self._create_status_summary_sheet(wb, analysis)
        self._create_time_analysis_sheet(wb, analysis, 'less_2h', 'Меньше 2 часов', 
                                       f'Заявления {self.category_label} обработанные недавно (< 2 часов)', 'green')
        self._create_time_analysis_sheet(wb, analysis, 'more_2h', '2-24 часа',
                                       f'Заявления {self.category_label} требующие внимания (2-24 часа)', 'yellow')
        self._create_time_analysis_sheet(wb, analysis, 'more_24h', '24-36 часов',
                                       f'Заявления {self.category_label} с задержкой (24-36 часов)', 'gold')
        self._create_critical_delays_sheet(wb, analysis)
        
        wb.save(self.output_file)
        logger.info(f"✅ Аналитический отчет сохранен: {self.output_file}")
    
    def _create_status_summary_sheet(self, wb, analysis):
        """Создает лист со сводкой по статусам."""
        ws = wb.create_sheet("Статистика статусов")
        
        # Заголовок с категорией
        title = f"АНАЛИЗ СТАТУСОВ ЗАЯВЛЕНИЙ {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, 1, title, 'A1:D1')
        
        # Общая статистика
        total = sum(analysis['status_counts'].values()) if analysis['status_counts'] else 1
        ExcelFormatter.format_summary_cell(ws, 2, 1, f"Общее количество заявлений: {total}", 
                                         'subtitle', bold=True, bg_color='light_blue')
        ws.merge_cells('A2:D2')
        
        # Заголовки таблицы
        headers = ['Статус', 'Количество', 'Процент', 'Цветовая маркировка']
        ExcelFormatter.format_header_row(ws, 4, headers)
        
        # Данные
        status_counts = analysis['status_counts']
        priority_statuses = analysis['priority_statuses']
        
        row = 5
        
        # Приоритетные статусы с правильными цветами
        status_color_mapping = {
            'Новое': 'red',
            'Получено вузом': 'yellow', 
            'На рассмотрении': 'green',
            'Ожидание результатов ВИ': 'blue',
            'Отозвано': 'gray'
        }
        
        for status, color_name in priority_statuses.items():
            count = status_counts.get(status, 0)
            percent = (count / total) * 100
            
            data = [status, count, f"{percent:.1f}%", color_name.upper()]
            bg_color = status_color_mapping.get(status, 'white')
            ExcelFormatter.format_data_row(ws, row, data, bg_color=bg_color)
            row += 1
        
        # Остальные статусы
        for status, count in status_counts.items():
            if status not in priority_statuses:
                percent = (count / total) * 100
                data = [status, count, f"{percent:.1f}%", "ДРУГИЕ"]
                ExcelFormatter.format_data_row(ws, row, data, bg_color='other')
                row += 1
        
        # Итого
        data = ["ИТОГО:", total, "100.0%", ""]
        ExcelFormatter.format_data_row(ws, row + 1, data, bg_color='gold')
        
        # Применяем жирный шрифт к итоговой строке
        for col in range(1, 5):
            cell = ws.cell(row=row + 1, column=col)
            cell.font = ExcelStyles.get_font('data', bold=True)
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_time_analysis_sheet(self, wb, analysis, time_key, sheet_name, title, bg_color):
        """Создает лист с анализом по времени."""
        ws = wb.create_sheet(sheet_name)
        
        # Заголовок
        ExcelFormatter.format_title(ws, 1, title, 'A1:F1')
        
        # Статистика
        count = analysis['time_analysis'][time_key]['count']
        rows_data = analysis['time_analysis'][time_key]['rows']
        
        ws.cell(row=3, column=1, value="Количество заявлений:")
        ws.cell(row=3, column=2, value=count)
        ws.cell(row=4, column=1, value="Статусы:")
        ws.cell(row=4, column=2, value="Новое, Получено вузом")
        
        # Форматирование статистики
        for row_num in range(3, 5):
            for col in range(1, 3):
                cell = ws.cell(row=row_num, column=col)
                ExcelFormatter.apply_cell_style(cell, 'data', bg_color=bg_color)
        
        # Детализация
        if rows_data:
            ws.cell(row=6, column=1, value="ДЕТАЛИЗАЦИЯ ЗАЯВЛЕНИЙ:")
            ExcelFormatter.apply_cell_style(ws.cell(row=6, column=1), 'subtitle', bold=True)
            ws.merge_cells('A6:F6')
            
            headers = ['ФИО', 'Статус', 'Дата регистрации', 'Дата изменения', 'Источник', 'Время с момента изменения']
            ExcelFormatter.format_header_row(ws, 8, headers)
            
            for row_idx, row_data in enumerate(rows_data, 9):
                # Получаем даты с улучшенной обработкой
                edit_date = row_data.get('Дата изменения') or row_data.get('Дата редактирования')
                reg_date = row_data.get('Дата регистрации') or row_data.get('Дата создания')
                target_date = edit_date if edit_date else reg_date
                
                # Форматируем данные для отображения
                fio = str(row_data.get('ФИО', '')).strip() or "Не указано"
                status = str(row_data.get('Статус', '')).strip() or "Не указано"
                reg_date_str = DateParser.format_date_for_display(reg_date)
                edit_date_str = DateParser.format_date_for_display(edit_date)
                source = str(row_data.get('Источник', '')).strip() or "Не указано"
                time_diff_str = DataProcessor.format_time_difference(target_date)
                
                data = [fio, status, reg_date_str, edit_date_str, source, time_diff_str]
                
                # Цвет в зависимости от критичности
                hours_diff = DataProcessor.get_time_difference_hours(target_date)
                row_bg_color = bg_color
                if hours_diff and hours_diff > 48:
                    row_bg_color = 'red'
                elif hours_diff and hours_diff > 24:
                    row_bg_color = 'gold'
                
                ExcelFormatter.format_data_row(ws, row_idx, data, bg_color=row_bg_color)
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_critical_delays_sheet(self, wb, analysis):
        """Создает лист с критичными задержками."""
        ws = wb.create_sheet("Критичные задержки")
        
        title = f"КРИТИЧНЫЕ ЗАДЕРЖКИ {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, 1, title, 'A1:F1')
        
        # Статистика по задержкам
        count_36_48 = analysis['time_analysis']['more_36h']['count']
        count_48_plus = analysis['time_analysis']['more_48h']['count']
        rows_36_48 = analysis['time_analysis']['more_36h']['rows']
        rows_48_plus = analysis['time_analysis']['more_48h']['rows']
        
        data_stats = [
            ["36-48 часов", count_36_48],
            ["Более 48 часов", count_48_plus],
            ["ИТОГО КРИТИЧНЫХ:", count_36_48 + count_48_plus]
        ]
        
        colors = ['gold', 'red', 'red']
        
        for i, (period, count) in enumerate(data_stats):
            data = [period, count]
            ExcelFormatter.format_data_row(ws, 3 + i, data, bg_color=colors[i])
        
        # Объединенная таблица критичных заявлений
        all_critical_rows = rows_36_48 + rows_48_plus
        
        if all_critical_rows:
            table_start_row = 8
            ws.cell(row=table_start_row, column=1, value="🚨 КРИТИЧНЫЕ ЗАЯВЛЕНИЯ (требуют немедленного внимания):")
            ExcelFormatter.apply_cell_style(ws.cell(row=table_start_row, column=1), 'subtitle', bold=True)
            ws.merge_cells(f'A{table_start_row}:F{table_start_row}')
            
            headers = ['ФИО', 'Статус', 'Дата регистрации', 'Дата изменения', 'Источник', 'Задержка']
            ExcelFormatter.format_header_row(ws, table_start_row + 2, headers)
            
            # Сортируем по времени задержки
            all_critical_rows.sort(key=lambda x: DataProcessor.get_time_difference_hours(
                x.get('Дата изменения') or x.get('Дата регистрации') or x.get('Дата создания')
            ) or 0, reverse=True)
            
            for row_idx, row_data in enumerate(all_critical_rows, table_start_row + 3):
                edit_date = row_data.get('Дата изменения') or row_data.get('Дата редактирования')
                reg_date = row_data.get('Дата регистрации') or row_data.get('Дата создания')
                target_date = edit_date if edit_date else reg_date
                
                # Улучшенное форматирование данных
                fio = str(row_data.get('ФИО', '')).strip() or "Не указано"
                status = str(row_data.get('Статус', '')).strip() or "Не указано"
                reg_date_str = DateParser.format_date_for_display(reg_date)
                edit_date_str = DateParser.format_date_for_display(edit_date)
                source = str(row_data.get('Источник', '')).strip() or "Не указано"
                
                # Формируем строку задержки
                hours_diff = DataProcessor.get_time_difference_hours(target_date)
                if hours_diff is not None:
                    days = hours_diff / 24
                    delay_str = f"{days:.1f} дней ({hours_diff:.0f} часов)"
                else:
                    delay_str = "Нет данных"
                
                data = [fio, status, reg_date_str, edit_date_str, source, delay_str]
                
                ExcelFormatter.format_data_row(ws, row_idx, data, bg_color='red')
        
        ExcelFormatter.auto_adjust_columns(ws)

class DetailedReportBuilder:
    """Класс для создания подробного отчета."""
    
    def __init__(self, data, output_file, category_label=""):
        self.data = data  # Данные будут отфильтрованы внутри DetailedAnalyzer
        self.output_file = output_file
        self.category_label = category_label
        self.analyzer = DetailedAnalyzer(data)  # DetailedAnalyzer применяет фильтрацию
    
    def create_report(self):
        """Создает подробный отчет."""
        logger.info(f"📈 Создание подробного отчета {self.category_label}...")
        
        wb = Workbook()
        wb.remove(wb.active)
        
        # Создаем все листы
        self._create_sources_sheet(wb)
        self._create_places_sheet(wb)
        self._create_programs_sheet(wb)
        self._create_agreements_our_university_sheet(wb)
        self._create_agreements_other_universities_sheet(wb)
        self._create_agreement_methods_sheet(wb)
        self._create_no_agreements_sheet(wb)  # НОВЫЙ ЛИСТ
        self._create_dormitory_sheet(wb)
        self._create_foreign_citizens_sheet(wb)
        self._create_study_forms_sheet(wb)
        
        wb.save(self.output_file)
        logger.info(f"✅ Подробный отчет сохранен: {self.output_file}")
    
    def _create_dual_analysis_table(self, ws, title, kg_stats, people_stats, 
                                  total_kg, total_people, start_row=1, color_mapping=None):
        """Создает двойную таблицу (КГ + люди) с форматированием."""
        
        # Заголовок с категорией
        full_title = f"{title} {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, start_row, full_title, 'A1:G1')
        
        # Таблица 1: По КГ
        ws.cell(row=start_row + 2, column=1, value="ПО КОНКУРСНЫМ ГРУППАМ (КГ)")
        ExcelFormatter.apply_cell_style(ws.cell(row=start_row + 2, column=1), 'subtitle', bold=True)
        ws.merge_cells(f'A{start_row + 2}:C{start_row + 2}')
        
        kg_headers = ["Категория", "Количество КГ", "Процент"]
        ExcelFormatter.format_header_row(ws, start_row + 3, kg_headers)
        
        row_num = start_row + 4
        for item, count in sorted(kg_stats.items(), key=lambda x: x[1], reverse=True):
            percent = (count / total_kg) * 100 if total_kg > 0 else 0
            data = [item, count, f"{percent:.1f}%"]
            
            # Определяем цвет
            bg_color = 'white'
            if color_mapping:
                for key, color in color_mapping.items():
                    if key.lower() in str(item).lower():
                        bg_color = color
                        break
            
            ExcelFormatter.format_data_row(ws, row_num, data, bg_color=bg_color)
            row_num += 1
        
        # Итого КГ
        data = ["ИТОГО КГ:", total_kg, "100.0%"]
        ExcelFormatter.format_data_row(ws, row_num + 1, data, bg_color='gold')
        
        # Таблица 2: По людям
        ws.cell(row=start_row + 2, column=5, value="ПО УНИКАЛЬНЫМ ЛЮДЯМ (ФИО)")
        ExcelFormatter.apply_cell_style(ws.cell(row=start_row + 2, column=5), 'subtitle', bold=True)
        ws.merge_cells(f'E{start_row + 2}:G{start_row + 2}')
        
        people_headers = ["Категория", "Количество людей", "Процент"]
        ExcelFormatter.format_header_row(ws, start_row + 3, people_headers, start_col=5)
        
        row_num = start_row + 4
        for item, count in sorted(people_stats.items(), key=lambda x: x[1], reverse=True):
            percent = (count / total_people) * 100 if total_people > 0 else 0
            data = [item, count, f"{percent:.1f}%"]
            
            # Определяем цвет
            bg_color = 'white'
            if color_mapping:
                for key, color in color_mapping.items():
                    if key.lower() in str(item).lower():
                        bg_color = color
                        break
            
            ExcelFormatter.format_data_row(ws, row_num, data, start_col=5, bg_color=bg_color)
            row_num += 1
        
        # Итого люди
        data = ["ИТОГО ЛЮДЕЙ:", total_people, "100.0%"]
        ExcelFormatter.format_data_row(ws, row_num + 1, data, start_col=5, bg_color='gold')
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_sources_sheet(self, wb):
        """Создает лист анализа источников."""
        ws = wb.create_sheet("Анализ источников")
        analysis = self.analyzer.analyze_sources()
        
        color_mapping = {'епгу': 'green'}
        
        self._create_dual_analysis_table(
            ws, "АНАЛИЗ ИСТОЧНИКОВ ПОСТУПЛЕНИЯ ЗАЯВЛЕНИЙ",
            analysis['kg_stats'], analysis['people_stats'],
            analysis['total_kg'], analysis['total_people'],
            color_mapping=color_mapping
        )
    
    def _create_places_sheet(self, wb):
        """Создает лист анализа видов мест."""
        ws = wb.create_sheet("Анализ видов мест")
        analysis = self.analyzer.analyze_places()
        
        color_mapping = {
            'бюджет': 'green',
            'платн': 'yellow',
            'контракт': 'yellow',
            'квот': 'blue',
            'цел': 'light_blue'
        }
        
        self._create_dual_analysis_table(
            ws, "АНАЛИЗ ПО ВИДАМ МЕСТ",
            analysis['kg_stats'], analysis['people_stats'],
            analysis['total_kg'], analysis['total_people'],
            color_mapping=color_mapping
        )
    
    def _create_programs_sheet(self, wb):
        """Создает лист анализа направлений с разбивкой по видам мест."""
        ws = wb.create_sheet("Анализ направлений")
        analysis = self.analyzer.analyze_programs()
        
        # Определяем количество колонок для правильного merge
        max_col = 2 + len(analysis['place_types'])
        
        title = f"АНАЛИЗ НАПРАВЛЕНИЙ ПОДГОТОВКИ {self.category_label.upper()}"
        merge_range = f'A1:{get_column_letter(max_col)}1'
        ExcelFormatter.format_title(ws, 1, title, merge_range)
        
        # Блок 1: Направления с разбивкой по видам мест
        ws.cell(row=3, column=1, value="НАПРАВЛЕНИЯ ПОДГОТОВКИ (НПС/УГСН)")
        ExcelFormatter.apply_cell_style(ws.cell(row=3, column=1), 'subtitle', bold=True)
        ws.merge_cells(f'A3:{get_column_letter(max_col)}3')
        
        # Формируем заголовки: Направление | Всего КГ | Тип1 | Тип2 | ...
        headers = ["Направление", "Всего КГ", "КГ (1 приоритет)"] + analysis['place_types']
        ExcelFormatter.format_header_row(ws, 4, headers)
        
        row_num = 5
        for direction, total_count in sorted(analysis['directions'].items(), key=lambda x: x[1], reverse=True):
            # Формируем данные строки
            first_priority = analysis['directions_first_priority'].get(direction, 0)
            data = [direction, total_count, first_priority]

            
            # Добавляем количество по каждому виду мест
            for place_type in analysis['place_types']:
                count = analysis['directions_by_place_type'].get(direction, {}).get(place_type, 0)
                data.append(count)
            
            ExcelFormatter.format_data_row(ws, row_num, data)
            row_num += 1
        
        # Блок 2: Программы с разбивкой по видам мест
        start_row = row_num + 3
        ws.cell(row=start_row, column=1, value="ОБРАЗОВАТЕЛЬНЫЕ ПРОГРАММЫ")
        ExcelFormatter.apply_cell_style(ws.cell(row=start_row, column=1), 'subtitle', bold=True)
        ws.merge_cells(f'A{start_row}:{get_column_letter(max_col)}{start_row}')
        
        headers = ["Программа", "Всего КГ"] + analysis['place_types']
        ExcelFormatter.format_header_row(ws, start_row + 1, headers)
        
        row_num = start_row + 2
        for program, total_count in sorted(analysis['programs'].items(), key=lambda x: x[1], reverse=True):
            # Формируем данные строки
            data = [program, total_count]
            
            # Добавляем количество по каждому виду мест
            for place_type in analysis['place_types']:
                count = analysis['programs_by_place_type'].get(program, {}).get(place_type, 0)
                data.append(count)
            
            ExcelFormatter.format_data_row(ws, row_num, data)
            row_num += 1
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_agreements_our_university_sheet(self, wb):
        """Создает лист согласий в наш вуз."""
        ws = wb.create_sheet("Согласия в ПГУТИ")
        analysis = self.analyzer.analyze_agreements_our_university()
        
        title = f"СОГЛАСИЯ В НАШ ВУЗ ({Config.UNIVERSITY_NAME}) - {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, 1, title, 'A1:E1')
        
        ws.cell(row=2, column=1, value=f"Общее количество людей, подавших согласие: {analysis['total']}")
        ExcelFormatter.apply_cell_style(ws.cell(row=2, column=1), 'data', bold=True, bg_color='green')
        
        # Блок 1: Онлайн согласия
        self._create_agreement_block(ws, "СОГЛАСИЯ ПОДАННЫЕ ОНЛАЙН", analysis['online'], 4, 'blue')
        
        # Блок 2: Очные согласия
        start_row = 7 + len(analysis['online']) + 3
        self._create_agreement_block(ws, "СОГЛАСИЯ ПОДАННЫЕ ОЧНО", analysis['offline'], start_row, 'yellow')
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_agreement_block(self, ws, title, data, start_row, bg_color):
        """Создает блок с согласиями."""
        ws.cell(row=start_row, column=1, value=f"{title}: {len(data)}")
        ExcelFormatter.apply_cell_style(ws.cell(row=start_row, column=1), 'subtitle', bold=True, bg_color=bg_color)
        
        if data:
            headers = ['ФИО', 'Статус', 'Телефон', 'Email', 'Дата согласия']
            ExcelFormatter.format_header_row(ws, start_row + 2, headers)
            
            for row_idx, row_data in enumerate(data, start_row + 3):
                # Улучшенное форматирование данных
                fio = str(row_data.get('ФИО', '')).strip() or "Не указано"
                status = str(row_data.get('Статус', '')).strip() or "Не указано"
                phone = str(row_data.get('Телефон', '')).strip() or "Не указано"
                email = str(row_data.get('Почта', '')).strip() or "Не указано"
                
                # Форматируем дату
                reg_date = row_data.get('Дата регистрации')
                date_str = DateParser.format_date_short(reg_date)
                
                agreement_data = [fio, status, phone, email, date_str]
                ExcelFormatter.format_data_row(ws, row_idx, agreement_data, bg_color=bg_color)
    
    def _create_agreements_other_universities_sheet(self, wb):
        """Создает лист согласий в другие вузы."""
        ws = wb.create_sheet("Согласия в другие вузы")
        other_agreements = self.analyzer.analyze_agreements_other_universities()
        
        title = f"СОГЛАСИЯ, ПОДАННЫЕ В ДРУГИЕ ВУЗЫ - {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, 1, title, 'A1:F1')
        
        ws.cell(row=2, column=1, value=f"Количество людей: {len(other_agreements)}")
        ExcelFormatter.apply_cell_style(ws.cell(row=2, column=1), 'data', bold=True, bg_color='red')
        
        if other_agreements:
            headers = ['ФИО', 'Статус', 'Телефон', 'Email', 'Куда подано согласие', 'Дата']
            ExcelFormatter.format_header_row(ws, 4, headers)
            
            for row_idx, row_data in enumerate(other_agreements, 5):
                # Улучшенное форматирование данных
                fio = str(row_data.get('ФИО', '')).strip() or "Не указано"
                status = str(row_data.get('Статус', '')).strip() or "Не указано"
                phone = str(row_data.get('Телефон', '')).strip() or "Не указано"
                email = str(row_data.get('Почта', '')).strip() or "Не указано"
                agreement_place = str(row_data.get('Куда подано согласие', '')).strip() or "Не указано"
                
                # Форматируем дату
                reg_date = row_data.get('Дата регистрации')
                date_str = DateParser.format_date_short(reg_date)
                
                data = [fio, status, phone, email, agreement_place, date_str]
                ExcelFormatter.format_data_row(ws, row_idx, data, bg_color='light_red')
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_agreement_methods_sheet(self, wb):
        """Создает лист анализа способов подачи согласий."""
        ws = wb.create_sheet("Способы подачи согласий")
        analysis = self.analyzer.analyze_agreement_methods()
        
        title = f"АНАЛИЗ СПОСОБОВ ПОДАЧИ СОГЛАСИЙ В НАШ ВУЗ - {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, 1, title, 'A1:C1')
        
        ws.cell(row=2, column=1, value=f"Всего людей подавших согласие в ПГУТИ: {analysis['total']}")
        ExcelFormatter.apply_cell_style(ws.cell(row=2, column=1), 'data', bold=True, bg_color='green')
        
        headers = ["Способ подачи", "Количество людей", "Процент"]
        ExcelFormatter.format_header_row(ws, 4, headers)
        
        methods_data = [
            ("Только онлайн", analysis['online_only'], 'blue'),
            ("Только очно", analysis['offline_only'], 'yellow'),
            ("И онлайн, и очно", analysis['both'], 'green'),
            ("Согласие в ПГУТИ НЕ подано", analysis['none'], 'red')  # ИСПРАВЛЕНО: уточняющий текст
        ]
        
        # Считаем от общего количества людей в базе
        total_people_in_base = analysis['total'] + analysis['none']
        
        for row_idx, (method, count, color) in enumerate(methods_data, 5):
            if method == "Согласие в ПГУТИ НЕ подано":
                # Для людей без согласия в ПГУТИ считаем от общего числа
                percent = (count / total_people_in_base) * 100 if total_people_in_base > 0 else 0
            else:
                # Для остальных считаем от числа подавших согласие в ПГУТИ
                percent = (count / analysis['total']) * 100 if analysis['total'] > 0 else 0
            
            data = [method, count, f"{percent:.1f}%"]
            ExcelFormatter.format_data_row(ws, row_idx, data, bg_color=color)
        
        # Итого
        data = ["ИТОГО ЛЮДЕЙ В БАЗЕ:", total_people_in_base, "100.0%"]
        ExcelFormatter.format_data_row(ws, 5 + len(methods_data) + 1, data, bg_color='gold')
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_dormitory_sheet(self, wb):
        """Создает лист потребности в общежитии."""
        ws = wb.create_sheet("Потребность в общежитии")
        analysis = self.analyzer.analyze_dormitory_needs()
        
        title = f"ПОТРЕБНОСТЬ В ОБЩЕЖИТИИ - {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, 1, title, 'A1:L1')
        
        records_count = len(analysis['records'])
        unique_count = analysis['unique_people_count']
        
        ws.cell(row=2, column=1, value=f"Всего записей: {records_count} | Уникальных людей: {unique_count}")
        ExcelFormatter.apply_cell_style(ws.cell(row=2, column=1), 'data', bold=True, bg_color='yellow')
        
        # Статистика по формам обучения
        ws.cell(row=4, column=1, value="СТАТИСТИКА ПО ФОРМАМ ОБУЧЕНИЯ:")
        ExcelFormatter.apply_cell_style(ws.cell(row=4, column=1), 'subtitle', bold=True)
        
        forms_text = " | ".join([f"{form}: {count}" for form, count in sorted(analysis['forms_stats'].items())])
        ws.cell(row=5, column=1, value=forms_text)
        ExcelFormatter.apply_cell_style(ws.cell(row=5, column=1), 'data')
        ws.merge_cells('A5:F5')
        
        # ТОП городов
        ws.cell(row=7, column=1, value="ТОП-10 ГОРОДОВ:")
        ExcelFormatter.apply_cell_style(ws.cell(row=7, column=1), 'subtitle', bold=True)
        
        top_cities = sorted(analysis['cities_stats'].items(), key=lambda x: x[1], reverse=True)[:10]
        cities_text = " | ".join([f"{city}: {count}" for city, count in top_cities])
        ws.cell(row=8, column=1, value=cities_text)
        ExcelFormatter.apply_cell_style(ws.cell(row=8, column=1), 'data')
        ws.merge_cells('A8:L8')
        
        # Детализированная таблица
        if analysis['records']:
            ws.cell(row=10, column=1, value="ДЕТАЛИЗИРОВАННЫЙ СПИСОК:")
            ExcelFormatter.apply_cell_style(ws.cell(row=10, column=1), 'subtitle', bold=True)
            
            # Поля которые будут выводиться в таблицу
            output_fields = ['ФИО', 'Пол', 'Дата рождения', 'Место рождения', 'Телефон', 'Почта',
                           'СНИЛС', 'Форма обучения', 'Вид мест', 'Статус', 'Источник', 'Дата регистрации']
            
            headers = ['ФИО', 'Пол', 'Дата рождения', 'Место рождения', 'Телефон', 'Email',
                      'СНИЛС', 'Форма обучения', 'Вид мест', 'Статус', 'Источник', 'Дата регистрации']
            ExcelFormatter.format_header_row(ws, 12, headers)
            
            # ИСПРАВЛЕНО: Удаляем дубликаты по ВЫВОДИМЫМ полям на последнем этапе
            unique_records = DataProcessor.remove_duplicates_by_output_fields(analysis['records'], output_fields)
            
            # Сортируем данные
            sorted_data = sorted(unique_records, key=lambda x: (x.get('ФИО', ''), x.get('Форма обучения', '')))
            
            for row_idx, row_data in enumerate(sorted_data, 13):
                # Улучшенное форматирование данных
                fio = str(row_data.get('ФИО', '')).strip() or "Не указано"
                gender = str(row_data.get('Пол', '')).strip() or "Не указано"
                birth_place = str(row_data.get('Место рождения', '')).strip() or "Не указано"
                phone = str(row_data.get('Телефон', '')).strip() or "Не указано"
                email = str(row_data.get('Почта', '')).strip() or "Не указано"
                snils = str(row_data.get('СНИЛС', '')).strip() or "Не указано"
                study_form = str(row_data.get('Форма обучения', '')).strip() or "Не указано"
                place_type = str(row_data.get('Вид мест', '')).strip() or "Не указано"
                status = str(row_data.get('Статус', '')).strip() or "Не указано"
                source = str(row_data.get('Источник', '')).strip() or "Не указано"
                
                # Форматируем даты
                birth_date = row_data.get('Дата рождения')
                birth_date_str = DateParser.format_date_short(birth_date)
                
                reg_date = row_data.get('Дата регистрации')
                reg_date_str = DateParser.format_date_short(reg_date)
                
                data = [fio, gender, birth_date_str, birth_place, phone, email, snils, 
                       study_form, place_type, status, source, reg_date_str]
                
                bg_color = 'light_yellow' if row_idx % 2 == 0 else 'white'
                ExcelFormatter.format_data_row(ws, row_idx, data, bg_color=bg_color)
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_foreign_citizens_sheet(self, wb):
        """Создает лист иностранных граждан."""
        ws = wb.create_sheet("Иностранные граждане")
        foreigners = self.analyzer.analyze_foreign_citizens()
        
        title = f"ИНОСТРАННЫЕ ГРАЖДАНЕ - {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, 1, title, 'A1:K1')
        
        ws.cell(row=2, column=1, value=f"Количество иностранных граждан: {len(foreigners)}")
        ExcelFormatter.apply_cell_style(ws.cell(row=2, column=1), 'data', bold=True, bg_color='blue')
        
        if foreigners:
            headers = ['ФИО', 'Пол', 'Дата рождения', 'Страна выдачи', 'Место рождения',
                      'Телефон', 'Email', 'СНИЛС', 'Статус', 'Источник', 'Дата регистрации']
            ExcelFormatter.format_header_row(ws, 4, headers)
            
            for row_idx, row_data in enumerate(foreigners, 5):
                # Улучшенное форматирование данных
                fio = str(row_data.get('ФИО', '')).strip() or "Не указано"
                gender = str(row_data.get('Пол', '')).strip() or "Не указано"
                country = str(row_data.get('Страна выдачи', '')).strip() or "Не указано"
                birth_place = str(row_data.get('Место рождения', '')).strip() or "Не указано"
                phone = str(row_data.get('Телефон', '')).strip() or "Не указано"
                email = str(row_data.get('Почта', '')).strip() or "Не указано"
                snils = str(row_data.get('СНИЛС', '')).strip() or "Не указано"
                status = str(row_data.get('Статус', '')).strip() or "Не указано"
                source = str(row_data.get('Источник', '')).strip() or "Не указано"
                
                # Форматируем даты
                birth_date = row_data.get('Дата рождения')
                birth_date_str = DateParser.format_date_short(birth_date)
                
                reg_date = row_data.get('Дата регистрации')
                reg_date_str = DateParser.format_date_short(reg_date)
                
                data = [fio, gender, birth_date_str, country, birth_place, phone, 
                       email, snils, status, source, reg_date_str]
                ExcelFormatter.format_data_row(ws, row_idx, data, bg_color='light_blue')
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_no_agreements_sheet(self, wb):
        """Создает лист людей без согласий."""
        ws = wb.create_sheet("Без согласий")
        no_agreements = self.analyzer.analyze_no_agreements()
        
        title = f"ЛЮДИ БЕЗ СОГЛАСИЙ - {self.category_label.upper()}"
        ExcelFormatter.format_title(ws, 1, title, 'A1:D1')
        
        ws.cell(row=2, column=1, value=f"Количество людей без согласий: {len(no_agreements)}")
        ExcelFormatter.apply_cell_style(ws.cell(row=2, column=1), 'data', bold=True, bg_color='red')
        
        if no_agreements:
            headers = ['ФИО', 'Статус', 'Телефон', 'Email']
            ExcelFormatter.format_header_row(ws, 4, headers)
            
            for row_idx, row_data in enumerate(no_agreements, 5):
                # Форматируем данные
                fio = str(row_data.get('ФИО', '')).strip() or "Не указано"
                status = str(row_data.get('Статус', '')).strip() or "Не указано"
                phone = str(row_data.get('Телефон', '')).strip() or "Не указано"
                email = str(row_data.get('Почта', '')).strip() or "Не указано"
                
                data = [fio, status, phone, email]
                ExcelFormatter.format_data_row(ws, row_idx, data, bg_color='light_red')
        else:
            ws.cell(row=4, column=1, value="🎉 Все люди подали согласия!")
            ExcelFormatter.apply_cell_style(ws.cell(row=4, column=1), 'data', bold=True, bg_color='green')
        
        ExcelFormatter.auto_adjust_columns(ws)
    
    def _create_study_forms_sheet(self, wb):
        """Создает лист анализа форм обучения."""
        ws = wb.create_sheet("Формы обучения")
        analysis = self.analyzer.analyze_study_forms()
        
        color_mapping = {
            'очн': 'green',
            'заочн': 'yellow',
            'дистанц': 'blue'
        }
        
        self._create_dual_analysis_table(
            ws, "АНАЛИЗ ФОРМ ОБУЧЕНИЯ",
            analysis['kg_stats'], analysis['people_stats'],
            analysis['total_kg'], analysis['total_people'],
            color_mapping=color_mapping
        )

# ===================================
# ГЛАВНЫЙ ПРОЦЕССОР v4.2 (ТОЧНО КАК У ВАС + ДВОЙНАЯ ФИЛЬТРАЦИЯ)
# ===================================

class ExcelProcessor:
    """Главный класс для обработки Excel файлов v4.2."""
    
    def __init__(self):
        self.work_folders = None
        self.fio_list_file_path = None
        self.files_to_process = []
        self.fio_set = None
    
    def process(self):
        """Выполняет полную обработку файлов."""
        try:
            # ВАЖНЫЕ ПРЕДУПРЕЖДЕНИЯ
            if not show_important_warnings():
                return
            
            logger.info("🚀 Запуск системы обработки Excel файлов v4.2 + полная фильтрация")
            logger.info("🎯 Поддержка магистров/бакалавров с ручным выбором категорий")
            logger.info("⚡ Кэширование стилей Excel для ускорения форматирования")
            logger.info("🆕 Фильтрация по актуальности заявлений для всех отчетов кроме анализа статусов")
            logger.info("🆕 Исключение КГ со статусом 'Отозвано' из всех подсчетов КГ")
            logger.info("=" * 60)
            
            self._show_file_info()
            self._analyze_and_setup_files()
            self._read_fio_list()
            self._process_each_category()
            
            logger.info("=" * 60)
            logger.info("🎉 Система завершена успешно!")
            logger.info(f"📁 Результаты сохранены в: {self.work_folders['base']}")
            
        except Exception as e:
            logger.error(f"❌ Критическая ошибка: {e}")
            import traceback
            traceback.print_exc()
    
    def _show_file_info(self):
        """Показывает информацию о файлах в папке."""
        logger.info("📁 Содержимое текущей папки:")
        
        excel_files = glob.glob("*.xlsx")
        source_files = [f for f in excel_files if f not in Config.EXCLUDED_FILES]
        result_files = [f for f in excel_files if f in Config.EXCLUDED_FILES and os.path.exists(f)]
        
        txt_files = glob.glob("*.txt")
        py_files = glob.glob("*.py")
        
        if source_files:
            logger.info("📊 Исходные Excel файлы:")
            for file in source_files:
                size = os.path.getsize(file)
                rows = FileTypeDetector.count_rows_in_excel(file)
                logger.info(f"   - {file} ({size} байт, {rows} строк)")
        
        if result_files:
            logger.info("📈 Существующие файлы результатов:")
            for file in result_files:
                size = os.path.getsize(file)
                logger.info(f"   - {file} ({size} байт)")
        
        if txt_files:
            logger.info("📄 TXT файлы:")
            for file in txt_files:
                size = os.path.getsize(file)
                logger.info(f"   - {file} ({size} байт)")
        
        logger.info("=" * 60)
    
    def _analyze_and_setup_files(self):
        """Анализирует файлы и настраивает структуру папок."""
        logger.info("🔍 Анализ Excel файлов...")
        
        files_info = FileManager.find_excel_files_in_directory()
        
        # Определяем дату для структуры папок
        base_date = None
        if files_info:
            # Берем дату из первого файла
            first_file_info = files_info[0]
            base_date = first_file_info['filename_analysis']['file_date']
        
        if base_date is None:
            base_date = datetime.now()
        
        # Создаем структуру папок
        self.work_folders = DirectoryManager.create_work_structure(base_date)
        
        # Определяем категории файлов
        self.files_to_process = self._determine_file_categories(files_info)
        
        logger.info("✅ Настройка завершена")
        logger.info("=" * 60)
    
    def _determine_file_categories(self, files_info):
        """Определяет категории файлов через пользовательский выбор."""
        files_to_process = []
        
        # Спрашиваем пользователя какие файлы и какие категории
        selected_files = FileTypeDetector.ask_user_for_file_and_category(files_info)
        
        if not selected_files:
            logger.warning("⚠️  Файлы не выбраны для обработки")
            return files_to_process
        
        # Обрабатываем выбранные файлы
        for file_info, category in selected_files:
            target_folder = self.work_folders[category]
            new_path = DirectoryManager.move_file_to_category_folder(file_info['path'], target_folder)
            
            if new_path:
                files_to_process.append({
                    'category': category,
                    'path': new_path,
                    'folder': target_folder,
                    'label': Config.CATEGORIES[category],
                    'original_info': file_info
                })
                
                logger.info(f"✅ {file_info['name']} → {Config.CATEGORIES[category]}")
        
        return files_to_process
    
    def _read_fio_list(self):
        """Читает список ФИО."""
        fio_file = FileManager.find_fio_file_in_directory()
        self.fio_set = FileManager.read_fio_list(fio_file)
        
        # Копируем TXT файл в каждую папку категории
        for file_info in self.files_to_process:
            target_path = os.path.join(file_info['folder'], os.path.basename(fio_file))
            shutil.copy2(fio_file, target_path)
            logger.info(f"📄 TXT файл скопирован в: {file_info['folder']}")
    
    def _process_each_category(self):
        """Обрабатывает каждую категорию файлов."""
        for file_info in self.files_to_process:
            logger.info("=" * 60)
            logger.info(f"🎯 Обработка категории: {file_info['label'].upper()}")
            logger.info(f"📁 Рабочая папка: {file_info['folder']}")
            logger.info(f"📊 Файл: {os.path.basename(file_info['path'])}")
            logger.info("=" * 60)
            
            # Переходим в папку категории
            original_dir = os.getcwd()
            os.chdir(file_info['folder'])
            
            try:
                # Обрабатываем файл
                self._process_single_category(file_info)
                
            finally:
                # Возвращаемся в исходную папку
                os.chdir(original_dir)
    
    def _process_single_category(self, file_info):
        """Обрабатывает одну категорию файлов."""
        # Читаем данные
        data, headers = FileManager.read_excel_file(os.path.basename(file_info['path']))
        
        # ОТЛАДКА: покажем что мы прочитали
        logger.info(f"📋 Прочитано {len(data)} записей")
        logger.info(f"📝 Заголовки: {headers[:10]}...")  # Первые 10 заголовков
        
        # Создаем отчеты
        analysis_file = Config.OUTPUT_FILES['analysis']
        detailed_file = Config.OUTPUT_FILES['detailed']
        
        # Анализ статусов - БЕЗ ФИЛЬТРАЦИИ ПО АКТУАЛЬНОСТИ
        analysis_builder = AnalysisReportBuilder(data, analysis_file, file_info['label'])
        analysis_builder.create_report()
        
        # Подробный отчет - С ФИЛЬТРАЦИЕЙ ПО АКТУАЛЬНОСТИ
        detailed_builder = DetailedReportBuilder(data, detailed_file, file_info['label'])
        detailed_builder.create_report()
        
        # Фильтруем и сохраняем новых людей - С ФИЛЬТРАЦИЕЙ ПО АКТУАЛЬНОСТИ
        self._filter_and_save_new_people(data, headers, file_info['label'])
        
        logger.info(f"✅ Обработка {file_info['label']} завершена!")
    
    def _filter_and_save_new_people(self, data, headers, category_label):
        """Фильтрует данные и сохраняет новых людей."""
        logger.info(f"🔍 Фильтрация данных {category_label} по списку ФИО...")
        
        # 🆕 ПРИМЕНЯЕМ ДВОЙНУЮ ФИЛЬТРАЦИЮ:
        # 1. Фильтрация по актуальности заявлений
        filtered_by_actuality = DataProcessor.filter_by_actual_applications(data)
        # 2. Фильтрация по статусу КГ (исключаем отозванные КГ)
        filtered_by_kg_status = DataProcessor.filter_by_kg_status(filtered_by_actuality)
        
        # ОТЛАДКА: покажем размер списка ФИО
        logger.info(f"📋 В списке ФИО: {len(self.fio_set)} записей")
        
        # Фильтруем - оставляем тех, кого НЕТ в списке ФИО
        filtered_data = []
        fio_column = 'ФИО'
        
        for row in filtered_by_kg_status:
            if fio_column in row and str(row[fio_column]).strip() not in self.fio_set:
                filtered_data.append(row)
        
        logger.info(f"Исходное количество записей: {len(data)}")
        logger.info(f"Количество записей после фильтрации по актуальности: {len(filtered_by_actuality)}")
        logger.info(f"Количество записей после фильтрации по статусу КГ: {len(filtered_by_kg_status)}")
        logger.info(f"Количество записей после фильтрации по ФИО: {len(filtered_data)}")
        
        # Выбираем нужные столбцы
        missing_columns = [col for col in Config.REQUIRED_COLUMNS if col not in headers]
        if missing_columns:
            logger.warning(f"⚠️  Отсутствуют столбцы: {missing_columns}")
        
        available_columns = [col for col in Config.REQUIRED_COLUMNS if col in headers]
        logger.info(f"📝 Доступные столбцы для вывода: {available_columns}")
        
        # Создаем финальные данные
        final_data = []
        for row in filtered_data:
            final_row = {col: row.get(col, "") for col in available_columns}
            final_data.append(final_row)
        
        # Удаляем полные дубликаты
        logger.info("🧹 Удаление полностью идентичных записей...")
        logger.info(f"Записей до удаления дубликатов: {len(final_data)}")
        
        unique_final_data = DataProcessor.remove_full_duplicates(final_data)
        
        logger.info(f"Записей после удаления дубликатов: {len(unique_final_data)}")
        
        # Сохраняем и форматируем
        self._save_and_format_file(unique_final_data, available_columns, Config.OUTPUT_FILES['filtered'], category_label)
        
        # Финальная статистика
        logger.info(f"📈 Итоговое количество новых людей ({category_label}): {len(unique_final_data)}")
        
        if len(unique_final_data) == 0:
            logger.warning(f"⚠️  В категории {category_label} нет новых записей. Возможно, все люди уже есть в списке ФИО, все заявления отозваны или все КГ отозваны.")
    
    def _save_and_format_file(self, data, headers, file_path, category_label):
        """Сохраняет и форматирует Excel файл."""
        logger.info(f"💾 Сохранение файла: {file_path}")
        
        # Создаем файл
        wb = Workbook()
        ws = wb.active
        ws.title = f"Новые люди - {category_label}"
        
        # Заголовки
        ExcelFormatter.format_header_row(ws, 1, headers)
        
        # Данные
        for row_idx, row_data in enumerate(data, 2):
            row_values = [row_data.get(header, "") for header in headers]
            ExcelFormatter.format_data_row(ws, row_idx, row_values)
        
        # Автоподбор ширины и сохранение
        ExcelFormatter.auto_adjust_columns(ws)
        wb.save(file_path)
        
        logger.info(f"✅ Файл сохранен и отформатирован: {file_path}")

def main():
    """Главная функция программы v4.2."""
    processor = ExcelProcessor()
    processor.process()

if __name__ == "__main__":
    main()
