#!/usr/bin/env python3
"""
Скрипт для экспорта снимка Opinion в Excel формат (.xlsx)
"""

import json
import os
from datetime import datetime
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("❌ Ошибка: не установлена библиотека openpyxl")
    print("Установи: pip install openpyxl")
    input("\nНажми Enter для выхода...")
    exit(1)


def export_to_excel(json_filename: str, xlsx_filename: str = None):
    """
    Экспортирует JSON снимок в Excel файл
    
    Args:
        json_filename: путь к JSON файлу со снимком
        xlsx_filename: путь к выходному Excel файлу (опционально)
    """
    # Загружаем JSON
    print(f"📖 Загружаю {json_filename}...")
    with open(json_filename, 'r', encoding='utf-8') as f:
        snapshot = json.load(f)
    
    # Генерируем имя Excel файла если не указано
    if xlsx_filename is None:
        xlsx_filename = json_filename.replace('.json', '.xlsx')
    
    print(f"📊 Создаю Excel файл...")
    
    # Создаём новую книгу Excel
    wb = Workbook()
    
    # Удаляем стандартный лист
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])
    
    # === ЛИСТ 1: Детальные данные ===
    ws_detailed = wb.create_sheet("Детальные данные")
    
    # Заголовки
    headers = [
        'Market ID',
        'Market Title',
        'Market Type',
        'Market Status',
        'Market Total Volume',
        'Market Volume 7d',
        'Market Volume 24h',
        'Outcome Option',
        'Outcome Volume Total',
        'Outcome Volume 7d',
        'Outcome Volume 24h',
        'Outcome Price',
        'Has Bonus',  # Новая колонка!
        'Market URL'
    ]
    
    # Записываем заголовки
    for col, header in enumerate(headers, 1):
        cell = ws_detailed.cell(1, col, header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal='center')
    
    # Цвет для бонусных исходов
    bonus_fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
    
    # Записываем данные
    row = 2
    for market in snapshot['markets']:
        for outcome in market['outcomes']:
            ws_detailed.cell(row, 1, market['market_id'])
            ws_detailed.cell(row, 2, market['title'])
            ws_detailed.cell(row, 3, market['type'])
            ws_detailed.cell(row, 4, 'Active')
            ws_detailed.cell(row, 5, market['total_volume'])
            ws_detailed.cell(row, 6, market['volume_7d'])
            ws_detailed.cell(row, 7, market['volume_24h'])
            ws_detailed.cell(row, 8, outcome['option'])
            ws_detailed.cell(row, 9, outcome['volume'])
            ws_detailed.cell(row, 10, outcome['volume_7d'])
            ws_detailed.cell(row, 11, outcome['volume_24h'])
            ws_detailed.cell(row, 12, outcome['yes_price'])
            ws_detailed.cell(row, 13, 'Yes' if outcome.get('has_bonus', False) else 'No')
            ws_detailed.cell(row, 14, market['url'])
            
            # Если это бонусный исход → выделяем зелёным
            if outcome.get('has_bonus', False):
                for col in range(1, len(headers) + 1):
                    ws_detailed.cell(row, col).fill = bonus_fill
            
            row += 1
    
    # Автоширина колонок
    for col in range(1, len(headers) + 1):
        ws_detailed.column_dimensions[get_column_letter(col)].width = 15
    
    # Широкие колонки для текста
    ws_detailed.column_dimensions['B'].width = 50  # Title
    ws_detailed.column_dimensions['H'].width = 30  # Outcome
    ws_detailed.column_dimensions['N'].width = 60  # URL
    
    # === ЛИСТ 2: Сводная информация ===
    ws_summary = wb.create_sheet("Сводная информация", 0)
    
    # Заголовки
    summary_headers = [
        'Market ID',
        'Market Title',
        'Type',
        'Total Volume',
        'Volume 7d',
        'Volume 24h',
        'Number of Outcomes',
        'Bonus Status',  # Новая колонка!
        'Labels',
        'URL'
    ]
    
    # Записываем заголовки
    for col, header in enumerate(summary_headers, 1):
        cell = ws_summary.cell(1, col, header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal='center')
    
    # Цвета для бонусных маркетов
    green_fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")  # Все исходы
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")  # Некоторые исходы
    
    # Записываем данные
    for row, market in enumerate(snapshot['markets'], 2):
        ws_summary.cell(row, 1, market['market_id'])
        ws_summary.cell(row, 2, market['title'])
        ws_summary.cell(row, 3, market['type'])
        ws_summary.cell(row, 4, market['total_volume'])
        ws_summary.cell(row, 5, market['volume_7d'])
        ws_summary.cell(row, 6, market['volume_24h'])
        ws_summary.cell(row, 7, len(market['outcomes']))
        
        # Статус бонуса
        bonus_type = market.get('bonus_type', 'none')
        if bonus_type == 'all':
            ws_summary.cell(row, 8, 'All outcomes')
        elif bonus_type == 'some':
            ws_summary.cell(row, 8, f"{market.get('bonus_outcomes_count', 0)}/{len(market['outcomes'])} outcomes")
        else:
            ws_summary.cell(row, 8, 'No bonus')
        
        ws_summary.cell(row, 9, ', '.join(market.get('labels', [])))
        ws_summary.cell(row, 10, market['url'])
        
        # Выделяем цветом в зависимости от типа бонуса
        if bonus_type == 'all':
            # Все исходы с бонусами → зелёный
            for col in range(1, len(summary_headers) + 1):
                ws_summary.cell(row, col).fill = green_fill
        elif bonus_type == 'some':
            # Некоторые исходы с бонусами → жёлтый
            for col in range(1, len(summary_headers) + 1):
                ws_summary.cell(row, col).fill = yellow_fill
    
    # Автоширина колонок
    for col in range(1, len(summary_headers) + 1):
        ws_summary.column_dimensions[get_column_letter(col)].width = 15
    
    # Широкие колонки
    ws_summary.column_dimensions['B'].width = 50  # Title
    ws_summary.column_dimensions['H'].width = 20  # Bonus Status
    ws_summary.column_dimensions['I'].width = 30  # Labels
    ws_summary.column_dimensions['J'].width = 60  # URL
    
    # === НОВЫЙ ЛИСТ: Бонусные исходы ===
    ws_bonus = wb.create_sheet("Бонусные исходы")
    
    # Заголовки
    bonus_headers = [
        'Market ID',
        'Market Title',
        'Outcome Option',
        'Outcome Volume Total',
        'Outcome Volume 7d',
        'Outcome Volume 24h',
        'Outcome Price',
        'Market URL'
    ]
    
    # Записываем заголовки
    for col, header in enumerate(bonus_headers, 1):
        cell = ws_bonus.cell(1, col, header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal='center')
    
    # Цвет для бонусных исходов
    bonus_fill_green = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
    
    # Записываем только бонусные исходы
    row = 2
    for market in snapshot['markets']:
        for outcome in market['outcomes']:
            # Только если у исхода есть бонус
            if outcome.get('has_bonus', False):
                ws_bonus.cell(row, 1, market['market_id'])
                ws_bonus.cell(row, 2, market['title'])
                ws_bonus.cell(row, 3, outcome['option'])
                ws_bonus.cell(row, 4, outcome['volume'])
                ws_bonus.cell(row, 5, outcome['volume_7d'])
                ws_bonus.cell(row, 6, outcome['volume_24h'])
                ws_bonus.cell(row, 7, outcome['yes_price'])
                ws_bonus.cell(row, 8, market['url'])
                
                # Выделяем зелёным всю строку
                for col in range(1, len(bonus_headers) + 1):
                    ws_bonus.cell(row, col).fill = bonus_fill_green
                
                row += 1
    
    # Если нет бонусных исходов - добавляем сообщение
    if row == 2:
        ws_bonus.cell(2, 1, 'Нет бонусных исходов в текущем снимке')
        ws_bonus.cell(2, 1).font = Font(italic=True, color="999999")
        ws_bonus.merge_cells(f'A2:{get_column_letter(len(bonus_headers))}2')
    
    # Автоширина колонок
    for col in range(1, len(bonus_headers) + 1):
        ws_bonus.column_dimensions[get_column_letter(col)].width = 15
    
    # Широкие колонки для текста
    ws_bonus.column_dimensions['B'].width = 50  # Title
    ws_bonus.column_dimensions['C'].width = 30  # Outcome Option
    ws_bonus.column_dimensions['H'].width = 60  # URL
    
    # === ЛИСТ 3: Статистика ===
    ws_stats = wb.create_sheet("Статистика")
    
    # Общая информация
    ws_stats['A1'] = 'СТАТИСТИКА OPINION.TRADE'
    ws_stats['A1'].font = Font(bold=True, size=14)
    
    ws_stats['A3'] = 'Время снимка:'
    ws_stats['B3'] = snapshot['timestamp']
    
    ws_stats['A4'] = 'Источник:'
    ws_stats['B4'] = snapshot['source']
    
    ws_stats['A5'] = 'Время сбора (сек):'
    ws_stats['B5'] = snapshot['collection_time_seconds']
    
    ws_stats['A7'] = 'Всего маркетов:'
    ws_stats['B7'] = snapshot['total_markets']
    ws_stats['B7'].font = Font(bold=True)
    
    # Объёмы
    ws_stats['A9'] = 'ОБЪЁМЫ ТОРГОВЛИ'
    ws_stats['A9'].font = Font(bold=True, size=12)
    
    ws_stats['A11'] = 'Общий объём (all time):'
    ws_stats['B11'] = snapshot['total_volume_all_markets']
    ws_stats['B11'].number_format = '$#,##0.00'
    
    ws_stats['A12'] = 'Объём за 7 дней:'
    ws_stats['B12'] = snapshot['total_volume_7d_all_markets']
    ws_stats['B12'].number_format = '$#,##0.00'
    
    ws_stats['A13'] = 'Объём за 24 часа:'
    ws_stats['B13'] = snapshot['total_volume_24h_all_markets']
    ws_stats['B13'].number_format = '$#,##0.00'
    
    # Средние значения
    ws_stats['A15'] = 'СРЕДНИЕ ЗНАЧЕНИЯ'
    ws_stats['A15'].font = Font(bold=True, size=12)
    
    n_markets = snapshot['total_markets']
    
    ws_stats['A17'] = 'Средний объём на маркет (всего):'
    ws_stats['B17'] = snapshot['total_volume_all_markets'] / n_markets if n_markets > 0 else 0
    ws_stats['B17'].number_format = '$#,##0.00'
    
    ws_stats['A18'] = 'Средний объём на маркет (7д):'
    ws_stats['B18'] = snapshot['total_volume_7d_all_markets'] / n_markets if n_markets > 0 else 0
    ws_stats['B18'].number_format = '$#,##0.00'
    
    ws_stats['A19'] = 'Средний объём на маркет (24ч):'
    ws_stats['B19'] = snapshot['total_volume_24h_all_markets'] / n_markets if n_markets > 0 else 0
    ws_stats['B19'].number_format = '$#,##0.00'
    
    # Автоширина
    ws_stats.column_dimensions['A'].width = 40
    ws_stats.column_dimensions['B'].width = 25
    
    # === ЛИСТ 4: Топ-10 по объёму 24ч ===
    ws_top = wb.create_sheet("Топ-10 (24ч)")
    
    # Заголовок
    ws_top['A1'] = 'ТОП-10 МАРКЕТОВ ПО ОБЪЁМУ 24Ч'
    ws_top['A1'].font = Font(bold=True, size=14)
    
    # Заголовки таблицы
    top_headers = ['#', 'Title', 'Volume 24h', 'Volume 7d', 'Total Volume', 'Type']
    for col, header in enumerate(top_headers, 1):
        cell = ws_top.cell(3, col, header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.font = Font(bold=True, color="FFFFFF")
    
    # Сортируем по volume_24h
    sorted_markets = sorted(snapshot['markets'], key=lambda x: x['volume_24h'], reverse=True)[:10]
    
    for i, market in enumerate(sorted_markets, 1):
        ws_top.cell(3 + i, 1, i)
        ws_top.cell(3 + i, 2, market['title'])
        ws_top.cell(3 + i, 3, market['volume_24h'])
        ws_top.cell(3 + i, 4, market['volume_7d'])
        ws_top.cell(3 + i, 5, market['total_volume'])
        ws_top.cell(3 + i, 6, market['type'])
        
        # Форматирование
        ws_top.cell(3 + i, 3).number_format = '$#,##0.00'
        ws_top.cell(3 + i, 4).number_format = '$#,##0.00'
        ws_top.cell(3 + i, 5).number_format = '$#,##0.00'
    
    # Автоширина
    ws_top.column_dimensions['A'].width = 5
    ws_top.column_dimensions['B'].width = 60
    ws_top.column_dimensions['C'].width = 15
    ws_top.column_dimensions['D'].width = 15
    ws_top.column_dimensions['E'].width = 15
    ws_top.column_dimensions['F'].width = 12
    
    # Сохраняем файл
    wb.save(xlsx_filename)
    
    print(f"\n✅ Excel файл создан: {xlsx_filename}")
    print(f"📊 Листы:")
    print(f"   1. Сводная информация - все маркеты (1 строка = 1 маркет)")
    print(f"   2. Детальные данные - все варианты (1 строка = 1 outcome)")
    print(f"   3. Статистика - общая информация")
    print(f"   4. Топ-10 (24ч) - самые активные маркеты")
    print(f"\nЭкспортировано {len(snapshot['markets'])} маркетов")
    
    return xlsx_filename


def main():
    """Основная функция с интерактивным вводом"""
    print("="*70)
    print("📊 ЭКСПОРТ OPINION SNAPSHOT В EXCEL")
    print("="*70)
    print()
    
    # Спрашиваем имя файла
    while True:
        json_file = input("Введи имя JSON файла (или путь к нему): ").strip()
        
        # Убираем кавычки если пользователь скопировал путь с кавычками
        json_file = json_file.strip('"').strip("'")
        
        # Проверяем существование файла
        if not os.path.exists(json_file):
            print(f"❌ Файл не найден: {json_file}")
            print("Попробуй ещё раз.\n")
            continue
        
        # Проверяем расширение
        if not json_file.endswith('.json'):
            print(f"⚠️  Файл должен иметь расширение .json")
            retry = input("Всё равно попробовать? (y/n): ").lower()
            if retry != 'y':
                continue
        
        break
    
    try:
        # Экспортируем
        xlsx_file = export_to_excel(json_file)
        
        print("\n✨ Готово!")
        print(f"📁 Файл сохранён: {xlsx_file}")
        
    except FileNotFoundError:
        print(f"\n❌ Ошибка: Файл {json_file} не найден")
    except json.JSONDecodeError:
        print(f"\n❌ Ошибка: Файл {json_file} содержит некорректный JSON")
    except Exception as e:
        print(f"\n❌ Ошибка: {e}")
        import traceback
        traceback.print_exc()
    
    # Ждём Enter перед закрытием
    input("\nНажми Enter для выхода...")


if __name__ == "__main__":
    main()
