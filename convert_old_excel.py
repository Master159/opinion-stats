#!/usr/bin/env python3
"""
Скрипт для конвертации старых Excel-файлов Opinion.trade в новый формат.

СТАРЫЙ формат (без колонок Bonus Status / Has Bonus):
- Сводная информация: 9 колонок
- Детальные данные: 13 колонок
- Бонусность определялась цветом (зелёный/жёлтый)

НОВЫЙ формат (с колонками Bonus Status / Has Bonus):
- Сводная информация: 10 колонок, добавлена "Bonus Status"
- Детальные данные: 14 колонок, добавлена "Has Bonus"
- Бонусность записывается в колонки текстом

Использование:
    python convert_old_excel.py

Скрипт автоматически найдёт все старые файлы в папке data/ и сконвертирует их.
"""

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
from pathlib import Path
from collections import defaultdict

def is_green_fill(cell):
    """Проверяет является ли ячейка зелёной (бонусная)"""
    if cell.fill and cell.fill.start_color:
        fill_color = cell.fill.start_color.rgb if hasattr(cell.fill.start_color, 'rgb') else None
        if fill_color and fill_color in ['FF90EE90', '0090EE90', '90EE90']:
            return True
    return False

def is_yellow_fill(cell):
    """Проверяет является ли ячейка жёлтой (частичный бонус)"""
    if cell.fill and cell.fill.start_color:
        fill_color = cell.fill.start_color.rgb if hasattr(cell.fill.start_color, 'rgb') else None
        if fill_color and fill_color in ['FFFFFF00', '00FFFF00', 'FFFF00']:
            return True
    return False

def get_bonus_status_from_color(cell):
    """Определяет статус бонуса по цвету ячейки"""
    if is_green_fill(cell):
        return 'green'
    elif is_yellow_fill(cell):
        return 'yellow'
    else:
        return 'none'

def convert_file(input_path, output_path):
    """Конвертирует один файл из старого формата в новый"""
    
    print(f"\n{'='*60}")
    print(f"Конвертация: {os.path.basename(input_path)}")
    print(f"{'='*60}")
    
    # Загружаем старый файл
    wb = openpyxl.load_workbook(input_path)
    
    # === Сначала собираем информацию о бонусных маркетах ===
    market_bonus_map = {}  # {market_id: 'green'/'yellow'/'none'}
    
    if 'Сводная информация' in wb.sheetnames:
        ws = wb['Сводная информация']
        for row in ws.iter_rows(min_row=2, values_only=False):
            market_id = row[0].value
            if not market_id:
                continue
            
            # Определяем бонусность по цвету строки
            color_status = get_bonus_status_from_color(row[0])
            market_bonus_map[market_id] = color_status
    
    # === 1. Конвертируем "Сводная информация" ===
    if 'Сводная информация' in wb.sheetnames:
        print("\n[1/3] Обрабатываю 'Сводная информация'...")
        ws = wb['Сводная информация']
        
        # Проверяем что это старый формат (9 колонок)
        if ws.max_column == 9:
            # Вставляем новую колонку "Bonus Status" после "Number of Outcomes" (индекс 7)
            ws.insert_cols(8)  # Вставляем на позицию 8 (после колонки 7)
            
            # Устанавливаем заголовок
            ws.cell(1, 8, "Bonus Status")
            # Форматирование заголовка (синий фон, белый шрифт, жирный)
            ws.cell(1, 8).font = Font(bold=True, size=11, name='Calibri', color='00FFFFFF')
            ws.cell(1, 8).fill = PatternFill(start_color='00366092', end_color='00366092', fill_type='solid')
            ws.cell(1, 8).alignment = Alignment(horizontal='center', vertical='center')
            
            # Собираем статистику по маркетам из "Детальные данные"
            market_outcome_stats = {}
            
            if 'Детальные данные' in wb.sheetnames:
                ws_details = wb['Детальные данные']
                
                for row in ws_details.iter_rows(min_row=2, values_only=False):
                    market_id = row[0].value
                    if not market_id:
                        continue
                    
                    if market_id not in market_outcome_stats:
                        market_outcome_stats[market_id] = {'total': 0, 'bonus': 0}
                    
                    market_outcome_stats[market_id]['total'] += 1
                    
                    # Бонусность определяем по маркету из Сводной информации
                    if market_id in market_bonus_map and market_bonus_map[market_id] in ['green', 'yellow']:
                        # Если маркет зелёный - ВСЕ исходы с бонусом
                        # Если маркет жёлтый - нужно проверять отдельно (но в старом формате не было этой инфы)
                        # Поэтому для зелёных считаем все исходы бонусными
                        if market_bonus_map[market_id] == 'green':
                            market_outcome_stats[market_id]['bonus'] += 1
            
            # Заполняем колонку "Bonus Status"
            bonus_count = {'all': 0, 'partial': 0, 'none': 0}
            
            for row in ws.iter_rows(min_row=2, values_only=False):
                market_id = row[0].value
                if not market_id:
                    continue
                
                # Определяем статус по цвету и статистике
                color_status = get_bonus_status_from_color(row[0])
                
                if color_status == 'green':
                    # Зелёный маркет = все исходы с бонусом
                    bonus_status = "All outcomes"
                    bonus_count['all'] += 1
                elif color_status == 'yellow':
                    # Жёлтый маркет = частичный бонус
                    if market_id in market_outcome_stats:
                        stats = market_outcome_stats[market_id]
                        total = stats['total']
                        # Для жёлтых не знаем точно сколько, пишем общее
                        bonus_status = f"Some outcomes"
                    else:
                        bonus_status = "Some outcomes"
                    bonus_count['partial'] += 1
                else:
                    bonus_status = "No bonus"
                    bonus_count['none'] += 1
                
                # Записываем значение
                cell = ws.cell(row[0].row, 8, bonus_status)
                cell.font = Font(size=11, name='Calibri')
                cell.alignment = Alignment(horizontal='left', vertical='center')
                
                # Копируем цвет фона из первой ячейки строки (row[0])
                # Только если это реальный цвет (fill_type='solid')
                if row[0].fill and row[0].fill.fill_type == 'solid' and row[0].fill.start_color:
                    fill_color = row[0].fill.start_color.rgb if hasattr(row[0].fill.start_color, 'rgb') else None
                    # Копируем только если цвет не None и не чёрный
                    if fill_color and fill_color not in ['00000000', 'FF000000']:
                        cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
            
            # Устанавливаем ширину колонок
            ws.column_dimensions['A'].width = 15.0  # Market ID
            ws.column_dimensions['B'].width = 50.0  # Market Title
            ws.column_dimensions['C'].width = 15.0  # Type
            ws.column_dimensions['D'].width = 15.0  # Total Volume
            ws.column_dimensions['E'].width = 15.0  # Volume 7d
            ws.column_dimensions['F'].width = 15.0  # Volume 24h
            ws.column_dimensions['G'].width = 15.0  # Number of Outcomes
            ws.column_dimensions['H'].width = 20.0  # Bonus Status
            ws.column_dimensions['I'].width = 30.0  # Labels
            ws.column_dimensions['J'].width = 60.0  # URL
            
            print(f"  ✓ Добавлена колонка 'Bonus Status'")
            print(f"  ✓ Маркетов с бонусами на все исходы: {bonus_count['all']}")
            print(f"  ✓ Маркетов с частичными бонусами: {bonus_count['partial']}")
            print(f"  ✓ Маркетов без бонусов: {bonus_count['none']}")
        else:
            print(f"  ℹ Пропускаю - уже новый формат ({ws.max_column} колонок)")
    
    # === 2. Конвертируем "Детальные данные" ===
    if 'Детальные данные' in wb.sheetnames:
        print("\n[2/3] Обрабатываю 'Детальные данные'...")
        ws = wb['Детальные данные']
        
        # Проверяем что это старый формат (13 колонок)
        if ws.max_column == 13:
            # Вставляем новую колонку "Has Bonus" после "Outcome Price" (индекс 12)
            ws.insert_cols(13)  # Вставляем на позицию 13 (после колонки 12)
            
            # Устанавливаем заголовок
            ws.cell(1, 13, "Has Bonus")
            # Форматирование заголовка (синий фон, белый шрифт, жирный)
            ws.cell(1, 13).font = Font(bold=True, size=11, name='Calibri', color='00FFFFFF')
            ws.cell(1, 13).fill = PatternFill(start_color='00366092', end_color='00366092', fill_type='solid')
            ws.cell(1, 13).alignment = Alignment(horizontal='center', vertical='center')
            
            # Заполняем колонку "Has Bonus"
            bonus_count = {'yes': 0, 'no': 0}
            
            for row in ws.iter_rows(min_row=2, values_only=False):
                market_id = row[0].value
                if not market_id:
                    continue
                
                # Определяем бонусность по маркету (из Сводной информации)
                if market_id in market_bonus_map:
                    color_status = market_bonus_map[market_id]
                    if color_status == 'green':
                        # Зелёный маркет = все исходы бонусные
                        has_bonus = "Yes"
                        bonus_count['yes'] += 1
                    else:
                        # Жёлтый или нет бонуса
                        # В старом формате не было информации какие конкретно исходы
                        # Поэтому для жёлтых ставим "No" (консервативно)
                        has_bonus = "No"
                        bonus_count['no'] += 1
                else:
                    has_bonus = "No"
                    bonus_count['no'] += 1
                
                # Записываем значение
                ws.cell(row[0].row, 13, has_bonus)
                ws.cell(row[0].row, 13).font = Font(size=11, name='Calibri')
                ws.cell(row[0].row, 13).alignment = Alignment(horizontal='center', vertical='center')
                
                # Применяем зелёную заливку для всей строки если has_bonus = "Yes"
                if has_bonus == "Yes":
                    green_fill = PatternFill(start_color='0090EE90', end_color='0090EE90', fill_type='solid')
                    for col_idx in range(1, 15):  # Все колонки от A до N (14 колонок)
                        ws.cell(row[0].row, col_idx).fill = green_fill
            
            print(f"  ✓ Добавлена колонка 'Has Bonus'")
            print(f"  ✓ Исходов с бонусами: {bonus_count['yes']}")
            print(f"  ✓ Исходов без бонусов: {bonus_count['no']}")
            
            # Устанавливаем ширину колонок
            ws.column_dimensions['A'].width = 15.0   # Market ID
            ws.column_dimensions['B'].width = 50.0   # Market Title
            ws.column_dimensions['C'].width = 15.0   # Market Type
            ws.column_dimensions['D'].width = 15.0   # Market Status
            ws.column_dimensions['E'].width = 15.0   # Market Total Volume
            ws.column_dimensions['F'].width = 15.0   # Market Volume 7d
            ws.column_dimensions['G'].width = 15.0   # Market Volume 24h
            ws.column_dimensions['H'].width = 30.0   # Outcome Option
            ws.column_dimensions['I'].width = 15.0   # Outcome Volume Total
            ws.column_dimensions['J'].width = 15.0   # Outcome Volume 7d
            ws.column_dimensions['K'].width = 15.0   # Outcome Volume 24h
            ws.column_dimensions['L'].width = 15.0   # Outcome Price
            ws.column_dimensions['M'].width = 15.0   # Has Bonus
            ws.column_dimensions['N'].width = 60.0   # Market URL
        else:
            print(f"  ℹ Пропускаю - уже новый формат ({ws.max_column} колонок)")
    
    # === 3. Переименовываем лист "Бонусные поинты" → "Бонусные исходы" ===
    if 'Бонусные поинты' in wb.sheetnames:
        print("\n[3/3] Переименовываю лист 'Бонусные поинты' → 'Бонусные исходы'...")
        ws = wb['Бонусные поинты']
        ws.title = 'Бонусные исходы'
        print("  ✓ Лист переименован")
    
    # Сохраняем
    wb.save(output_path)
    print(f"\n✅ Сохранено: {os.path.basename(output_path)}")
    
    return True

def main():
    """Главная функция - конвертирует все старые файлы в папке data/"""
    
    print("=" * 60)
    print("КОНВЕРТАЦИЯ СТАРЫХ EXCEL-ФАЙЛОВ В НОВЫЙ ФОРМАТ")
    print("=" * 60)
    
    # Папка с файлами
    data_dir = Path('data')
    
    if not data_dir.exists():
        print(f"\n❌ Папка {data_dir} не найдена!")
        print("   Создайте папку 'data' и поместите в неё старые файлы.")
        return
    
    # Ищем все Excel файлы
    excel_files = list(data_dir.glob('opinion_snapshot_*.xlsx'))
    
    if not excel_files:
        print(f"\n❌ В папке {data_dir} не найдено файлов opinion_snapshot_*.xlsx")
        return
    
    print(f"\nНайдено файлов: {len(excel_files)}")
    
    # Создаём папку для конвертированных файлов
    converted_dir = data_dir / 'converted'
    converted_dir.mkdir(exist_ok=True)
    
    # Конвертируем каждый файл
    converted_count = 0
    skipped_count = 0
    
    for file_path in sorted(excel_files):
        # Пропускаем файлы из папки converted
        if 'converted' in str(file_path):
            continue
        
        # Проверяем формат
        try:
            wb = openpyxl.load_workbook(file_path)
            
            # Проверяем сводную информацию
            is_old_format = False
            if 'Сводная информация' in wb.sheetnames:
                ws = wb['Сводная информация']
                if ws.max_column == 9:
                    is_old_format = True
            
            wb.close()
            
            if is_old_format:
                # Конвертируем
                output_path = converted_dir / file_path.name
                convert_file(file_path, output_path)
                converted_count += 1
            else:
                print(f"\n⏩ Пропускаю {file_path.name} - уже новый формат")
                skipped_count += 1
                
        except Exception as e:
            print(f"\n❌ Ошибка при обработке {file_path.name}: {e}")
    
    # Итоги
    print("\n" + "=" * 60)
    print("ИТОГИ")
    print("=" * 60)
    print(f"Сконвертировано: {converted_count}")
    print(f"Пропущено (уже новый формат): {skipped_count}")
    print(f"\nКонвертированные файлы сохранены в: {converted_dir}")
    print("\nВы можете:")
    print("  1. Проверить конвертированные файлы")
    print("  2. Заменить старые файлы на новые (скопировать из converted/)")
    print("  3. Удалить папку converted/ если всё OK")
    print("=" * 60)

if __name__ == '__main__':
    main()
