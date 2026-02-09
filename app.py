#!/usr/bin/env python3
"""
Opinion.trade Dashboard - Веб-интерфейс для работы с маркетами Opinion
"""

from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for
import json
import os
import time
from datetime import datetime
from pathlib import Path
import threading
import openpyxl
from openpyxl.utils import get_column_letter

# Импортируем наши модули
import sys
sys.path.append(os.path.dirname(__file__))

from opinion_api_public import OpinionPublicAPI
from export_to_xlsx import export_to_excel
from order_book_collector import OrderBookCollector

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'data'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max

# Создаём папки если их нет
os.makedirs('data', exist_ok=True)
os.makedirs('templates', exist_ok=True)
os.makedirs('static', exist_ok=True)


# Вспомогательная функция для извлечения даты из имени файла
def extract_datetime_from_filename(filename):
    """
    Извлекает дату и время из имени файла формата:
    opinion_snapshot_20260122_235149.xlsx
    
    Возвращает datetime объект или None если не удалось распарсить
    """
    import re
    
    # Паттерн: opinion_snapshot_YYYYMMDD_HHMMSS
    pattern = r'opinion_snapshot_(\d{8})_(\d{6})'
    match = re.search(pattern, filename)
    
    if match:
        date_str = match.group(1)  # 20260122
        time_str = match.group(2)  # 235149
        
        try:
            # Парсим в datetime
            dt = datetime.strptime(f"{date_str}_{time_str}", "%Y%m%d_%H%M%S")
            return dt
        except:
            return None
    
    return None


def extract_market_ids_from_excel(filepath):
    """
    Извлекает Market ID из Excel файла (лист "Сводная информация")
    
    Args:
        filepath: путь к Excel файлу
        
    Returns:
        Список Market ID или пустой список в случае ошибки
    """
    try:
        wb = openpyxl.load_workbook(filepath, read_only=True)
        
        # Проверяем наличие листа "Сводная информация"
        if 'Сводная информация' not in wb.sheetnames:
            print(f"⚠️  Лист 'Сводная информация' не найден в {filepath}")
            return []
        
        ws = wb['Сводная информация']
        
        # Market ID находится в первой колонке (A)
        # Первая строка - заголовки, данные со 2-й строки
        market_ids = []
        
        for row in range(2, ws.max_row + 1):
            market_id = ws.cell(row, 1).value
            
            # Пропускаем пустые ячейки и нечисловые значения
            if market_id is not None:
                try:
                    market_id = int(market_id)
                    market_ids.append(market_id)
                except (ValueError, TypeError):
                    continue
        
        wb.close()
        return market_ids
        
    except Exception as e:
        print(f"❌ Ошибка чтения Excel файла: {e}")
        return []

# Глобальная переменная для хранения статуса сбора данных
collection_status = {
    'running': False,
    'progress': 0,
    'message': '',
    'error': None,
    'filename': None
}

# Глобальная переменная для статуса сбора стаканов
order_books_status = {
    'running': False,
    'progress': 0,
    'current_market': 0,
    'total_markets': 0,
    'message': '',
    'error': None,
    'filename': None
}


@app.route('/')
def index():
    """Главная страница"""
    # Получаем список файлов
    json_files = sorted([f for f in os.listdir('data') if f.endswith('.json')], reverse=True)
    xlsx_files = sorted([f for f in os.listdir('data') if f.endswith('.xlsx')], reverse=True)
    
    return render_template('index.html', 
                         json_files=json_files,
                         xlsx_files=xlsx_files)


@app.route('/api/list_files')
def list_files():
    """Получить список файлов по типу"""
    file_type = request.args.get('type', 'all')
    
    try:
        all_files = os.listdir('data')
        
        if file_type == 'order_books':
            # Только файлы стаканов
            files = sorted([f for f in all_files if f.startswith('order_books_') and f.endswith('.json')], reverse=True)
        elif file_type == 'json':
            files = sorted([f for f in all_files if f.endswith('.json')], reverse=True)
        elif file_type == 'xlsx':
            files = sorted([f for f in all_files if f.endswith('.xlsx')], reverse=True)
        else:
            files = sorted(all_files, reverse=True)
        
        return jsonify({'files': files})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/collect', methods=['POST'])
def collect_data():
    """API endpoint для сбора данных"""
    global collection_status
    
    if collection_status['running']:
        return jsonify({'error': 'Сбор уже запущен'}), 400
    
    def run_collection():
        global collection_status
        try:
            collection_status['running'] = True
            collection_status['progress'] = 10
            collection_status['message'] = 'Подключение к API...'
            
            collector = OpinionPublicAPI()
            
            collection_status['progress'] = 20
            collection_status['message'] = 'Сбор данных...'
            
            snapshot = collector.create_snapshot()
            
            if not snapshot:
                collection_status['error'] = 'Не удалось собрать данные'
                collection_status['running'] = False
                return
            
            collection_status['progress'] = 80
            collection_status['message'] = 'Сохранение...'
            
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"opinion_snapshot_{timestamp}.json"
            filepath = os.path.join('data', filename)
            
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(snapshot, f, indent=2, ensure_ascii=False)
            
            collection_status['progress'] = 100
            collection_status['message'] = 'Готово!'
            collection_status['filename'] = filename
            collection_status['running'] = False
            
        except Exception as e:
            collection_status['error'] = str(e)
            collection_status['running'] = False
    
    # Запускаем в отдельном потоке
    thread = threading.Thread(target=run_collection)
    thread.start()
    
    return jsonify({'status': 'started'})


@app.route('/api/status')
def get_status():
    """Получить статус сбора данных"""
    return jsonify(collection_status)


@app.route('/api/export', methods=['POST'])
def export_data():
    """Экспорт JSON в Excel"""
    data = request.json
    json_filename = data.get('filename')
    
    if not json_filename:
        return jsonify({'error': 'Не указан файл'}), 400
    
    json_path = os.path.join('data', json_filename)
    
    if not os.path.exists(json_path):
        return jsonify({'error': 'Файл не найден'}), 404
    
    try:
        xlsx_filename = json_filename.replace('.json', '.xlsx')
        xlsx_path = os.path.join('data', xlsx_filename)
        
        export_to_excel(json_path, xlsx_path)
        
        return jsonify({
            'status': 'success',
            'filename': xlsx_filename
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/stats/<filename>')
def get_stats(filename):
    """Получить статистику из JSON файла"""
    filepath = os.path.join('data', filename)
    
    if not os.path.exists(filepath):
        return jsonify({'error': 'Файл не найден'}), 404
    
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            snapshot = json.load(f)
        
        # Топ-10 по объёму 24ч
        top_markets = sorted(
            snapshot['markets'],
            key=lambda x: x['volume_24h'],
            reverse=True
        )[:10]
        
        stats = {
            'total_markets': snapshot['total_markets'],
            'total_volume': snapshot['total_volume_all_markets'],
            'volume_24h': snapshot['total_volume_24h_all_markets'],
            'volume_7d': snapshot['total_volume_7d_all_markets'],
            'timestamp': snapshot['timestamp'],
            'top_markets': [
                {
                    'title': m['title'],
                    'volume_24h': m['volume_24h'],
                    'volume_7d': m['volume_7d'],
                    'total_volume': m['total_volume']
                }
                for m in top_markets
            ]
        }
        
        return jsonify(stats)
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/download/<filename>')
def download_file(filename):
    """Скачать файл"""
    filepath = os.path.join('data', filename)
    
    if not os.path.exists(filepath):
        return "Файл не найден", 404
    
    return send_file(filepath, as_attachment=True)


@app.route('/api/view_excel/<filename>')
def view_excel(filename):
    """Просмотр Excel файла в браузере"""
    filepath = os.path.join('data', filename)
    
    if not os.path.exists(filepath):
        return jsonify({'error': 'Файл не найден'}), 404
    
    try:
        wb = openpyxl.load_workbook(filepath)
        
        # Получаем данные всех листов
        sheets_data = {}
        
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            
            # Читаем данные (максимум 1000 строк для производительности)
            max_rows = min(ws.max_row, 1000)
            
            rows_data = []
            for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=max_rows), 1):
                row_data = {
                    'cells': [],
                    'color_type': None  # 'green', 'yellow', или None
                }
                
                # Проверяем цвет первой ячейки для определения типа строки
                first_cell = row[0]
                if first_cell.fill and first_cell.fill.start_color:
                    fill_color = first_cell.fill.start_color.rgb if hasattr(first_cell.fill.start_color, 'rgb') else None
                    # Проверяем на светло-зелёный цвет (90EE90)
                    if fill_color and fill_color in ['FF90EE90', '0090EE90', '90EE90']:
                        row_data['color_type'] = 'green'
                    # Проверяем на жёлтый цвет (FFFF00)
                    elif fill_color and fill_color in ['FFFFFF00', '00FFFF00', 'FFFF00']:
                        row_data['color_type'] = 'yellow'
                
                # Собираем данные ячеек
                for cell in row:
                    row_data['cells'].append(str(cell.value) if cell.value is not None else '')
                
                rows_data.append(row_data)
            
            sheets_data[sheet_name] = {
                'rows': rows_data,
                'total_rows': ws.max_row,
                'total_cols': ws.max_column
            }
        
        return jsonify({
            'sheets': sheets_data,
            'active_sheet': wb.active.title
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/compare', methods=['POST'])
def compare_files():
    """Сравнить два Excel файла"""
    data = request.json
    file1 = data.get('file1')
    file2 = data.get('file2')
    metric = data.get('metric', 'volume_24h')
    compare_outcomes = data.get('compare_outcomes', False)
    bonus_only = data.get('bonus_only', False)
    
    if not file1 or not file2:
        return jsonify({'error': 'Не указаны файлы для сравнения'}), 400
    
    filepath1 = os.path.join('data', file1)
    filepath2 = os.path.join('data', file2)
    
    if not os.path.exists(filepath1) or not os.path.exists(filepath2):
        return jsonify({'error': 'Один из файлов не найден'}), 404
    
    try:
        # Загружаем Excel файлы
        wb1 = openpyxl.load_workbook(filepath1)
        wb2 = openpyxl.load_workbook(filepath2)
        
        # Определяем какой файл свежее (для определения бонусности)
        dt1 = extract_datetime_from_filename(file1)
        dt2 = extract_datetime_from_filename(file2)
        
        # Если не удалось распарсить даты - считаем что file2 свежее (по умолчанию)
        if dt1 and dt2:
            latest_file_is_2 = dt2 > dt1
        else:
            latest_file_is_2 = True  # По умолчанию считаем что file2 свежее
        
        # Индексы для разных метрик
        metric_col_map = {
            'volume_24h': 'Volume 24h',
            'volume_7d': 'Volume 7d',
            'total_volume': 'Total Volume'
        }
        metric_name = metric_col_map.get(metric, 'Volume 24h')
        
        # === ВЕТКА 1: Сравнение исходов (outcomes) ===
        if compare_outcomes:
            # Читаем лист "Детальные данные"
            if 'Детальные данные' not in wb1.sheetnames or 'Детальные данные' not in wb2.sheetnames:
                return jsonify({'error': 'В одном из файлов нет листа "Детальные данные"'}), 400
            
            ws1 = wb1['Детальные данные']
            ws2 = wb2['Детальные данные']
            
            # Определяем колонки
            headers1 = [cell.value for cell in ws1[1]]
            headers2 = [cell.value for cell in ws2[1]]
            
            id_col1 = headers1.index('Market ID') if 'Market ID' in headers1 else 0
            title_col1 = headers1.index('Market Title') if 'Market Title' in headers1 else 1
            outcome_col1 = headers1.index('Outcome Option') if 'Outcome Option' in headers1 else 7
            
            # Находим колонку метрики
            if metric == 'volume_24h':
                metric_col1 = headers1.index('Outcome Volume 24h') if 'Outcome Volume 24h' in headers1 else 10
            elif metric == 'volume_7d':
                metric_col1 = headers1.index('Outcome Volume 7d') if 'Outcome Volume 7d' in headers1 else 9
            else:
                metric_col1 = headers1.index('Outcome Volume Total') if 'Outcome Volume Total' in headers1 else 8
            
            id_col2 = headers2.index('Market ID') if 'Market ID' in headers2 else 0
            title_col2 = headers2.index('Market Title') if 'Market Title' in headers2 else 1
            outcome_col2 = headers2.index('Outcome Option') if 'Outcome Option' in headers2 else 7
            
            if metric == 'volume_24h':
                metric_col2 = headers2.index('Outcome Volume 24h') if 'Outcome Volume 24h' in headers2 else 10
            elif metric == 'volume_7d':
                metric_col2 = headers2.index('Outcome Volume 7d') if 'Outcome Volume 7d' in headers2 else 9
            else:
                metric_col2 = headers2.index('Outcome Volume Total') if 'Outcome Volume Total' in headers2 else 8
            
            # Проверяем есть ли колонка "Has Bonus" (новый формат)
            has_bonus_col1 = 'Has Bonus' in headers1
            has_bonus_col_idx1 = headers1.index('Has Bonus') if has_bonus_col1 else None
            
            has_bonus_col2 = 'Has Bonus' in headers2
            has_bonus_col_idx2 = headers2.index('Has Bonus') if has_bonus_col2 else None
            
            # Собираем данные по исходам
            outcomes1 = {}  # {(market_id, outcome): {'title': ..., 'value': ..., 'is_bonus': ...}}
            for row in ws1.iter_rows(min_row=2, values_only=False):
                market_id = row[id_col1].value
                outcome = row[outcome_col1].value
                if market_id and outcome:
                    key = (market_id, outcome)
                    outcomes1[key] = {
                        'title': row[title_col1].value,
                        'value': float(row[metric_col1].value) if row[metric_col1].value else 0
                    }
                    
                    # Определяем бонусность
                    is_bonus = False
                    if has_bonus_col1:
                        # НОВЫЙ ФОРМАТ: читаем из колонки "Has Bonus"
                        has_bonus_value = row[has_bonus_col_idx1].value
                        is_bonus = (has_bonus_value == "Yes")
                    else:
                        # СТАРЫЙ ФОРМАТ: читаем из цвета
                        if row[0].fill and row[0].fill.start_color:
                            fill_color = row[0].fill.start_color.rgb if hasattr(row[0].fill.start_color, 'rgb') else None
                            if fill_color and fill_color in ['FF90EE90', '0090EE90', '90EE90']:
                                is_bonus = True
                    
                    outcomes1[key]['is_bonus'] = is_bonus
            
            outcomes2 = {}
            for row in ws2.iter_rows(min_row=2, values_only=False):
                market_id = row[id_col2].value
                outcome = row[outcome_col2].value
                if market_id and outcome:
                    key = (market_id, outcome)
                    outcomes2[key] = {
                        'title': row[title_col2].value,
                        'value': float(row[metric_col2].value) if row[metric_col2].value else 0
                    }
                    
                    # Определяем бонусность
                    is_bonus = False
                    if has_bonus_col2:
                        # НОВЫЙ ФОРМАТ: читаем из колонки "Has Bonus"
                        has_bonus_value = row[has_bonus_col_idx2].value
                        is_bonus = (has_bonus_value == "Yes")
                    else:
                        # СТАРЫЙ ФОРМАТ: читаем из цвета
                        if row[0].fill and row[0].fill.start_color:
                            fill_color = row[0].fill.start_color.rgb if hasattr(row[0].fill.start_color, 'rgb') else None
                            if fill_color and fill_color in ['FF90EE90', '0090EE90', '90EE90']:
                                is_bonus = True
                    
                    outcomes2[key]['is_bonus'] = is_bonus
            
            # Объединяем все ключи
            all_keys = set(outcomes1.keys()) | set(outcomes2.keys())
            
            # Сравниваем
            comparison = []
            for key in all_keys:
                market_id, outcome = key
                o1 = outcomes1.get(key, {'title': '', 'value': 0, 'is_bonus': False})
                o2 = outcomes2.get(key, {'title': '', 'value': 0, 'is_bonus': False})
                
                # Получаем title
                if key in outcomes1 and o1['title']:
                    title = o1['title']
                elif key in outcomes2 and o2['title']:
                    title = o2['title']
                else:
                    title = f'Market #{market_id}'
                
                val1 = o1['value']
                val2 = o2['value']
                delta = abs(val2 - val1)
                
                # Берём бонусность из СВЕЖЕГО файла (для ЦВЕТА)
                if latest_file_is_2:
                    is_bonus = o2['is_bonus']  # file2 свежее
                else:
                    is_bonus = o1['is_bonus']  # file1 свежее
                
                # Проверяем был ли КОГДА-ЛИБО бонусным (для ФИЛЬТРА)
                is_bonus_ever = o1['is_bonus'] or o2['is_bonus']
                
                # Для исходов: зелёный только если бонусный В СВЕЖЕМ файле
                color_type = 'green' if is_bonus else None
                
                comparison.append({
                    'market_id': market_id,
                    'title': title,
                    'outcome': outcome,
                    'value1': val1,
                    'value2': val2,
                    'delta': delta,
                    'is_bonus': is_bonus,  # True если бонусный В СВЕЖЕМ файле
                    'is_bonus_ever': is_bonus_ever,  # True если был бонусным КОГДА-ЛИБО
                    'color_type': color_type  # 'green' только если бонусный В СВЕЖЕМ
                })
            
            # Фильтр: только те что КОГДА-ЛИБО были бонусными
            if bonus_only:
                comparison = [item for item in comparison if item['is_bonus_ever']]
            
            # Сортируем по дельте
            comparison.sort(key=lambda x: x['delta'], reverse=True)
            
            return jsonify({
                'comparison': comparison,
                'metric': metric,
                'metric_name': metric_name,
                'file1': file1,
                'file2': file2,
                'bonus_only': bonus_only,
                'compare_outcomes': True
            })
        
        # === ВЕТКА 2: Сравнение маркетов (по умолчанию) ===
        # Читаем лист "Сводная информация"
        ws1 = wb1['Сводная информация']
        ws2 = wb2['Сводная информация']
        
        # Определяем индексы колонок по заголовкам
        headers1 = [cell.value for cell in ws1[1]]
        headers2 = [cell.value for cell in ws2[1]]
        
        # Индексы для разных метрик
        metric_col_map = {
            'volume_24h': 'Volume 24h',
            'volume_7d': 'Volume 7d',
            'total_volume': 'Total Volume'
        }
        
        metric_name = metric_col_map.get(metric, 'Volume 24h')
        
        # Находим нужные колонки
        id_col1 = headers1.index('Market ID') if 'Market ID' in headers1 else 0
        title_col1 = headers1.index('Market Title') if 'Market Title' in headers1 else 1
        metric_col1 = headers1.index(metric_name) if metric_name in headers1 else 3
        
        id_col2 = headers2.index('Market ID') if 'Market ID' in headers2 else 0
        title_col2 = headers2.index('Market Title') if 'Market Title' in headers2 else 1
        metric_col2 = headers2.index(metric_name) if metric_name in headers2 else 3
        
        # Собираем данные из файлов
        markets1 = {}
        bonus_markets1 = set()
        partial_bonus_markets1 = set()  # Жёлтые маркеты
        
        # Проверяем есть ли колонка "Bonus Status" (новый формат)
        has_bonus_status_col1 = 'Bonus Status' in headers1
        bonus_status_col1 = headers1.index('Bonus Status') if has_bonus_status_col1 else None
        
        for row_idx, row in enumerate(ws1.iter_rows(min_row=2, values_only=False), 2):
            market_id = row[id_col1].value
            if market_id:
                markets1[market_id] = {
                    'title': row[title_col1].value,
                    'value': float(row[metric_col1].value) if row[metric_col1].value else 0
                }
                
                # Определяем бонусность
                bonus_type = None
                
                if has_bonus_status_col1:
                    # НОВЫЙ ФОРМАТ: читаем из колонки "Bonus Status"
                    bonus_status = row[bonus_status_col1].value
                    if bonus_status:
                        bonus_status_str = str(bonus_status).strip()
                        if bonus_status_str == "All outcomes":
                            bonus_type = 'green'
                        elif bonus_status_str != "No bonus" and bonus_status_str != "":
                            # Любое другое значение (например "2/4 outcomes", "Some outcomes")
                            bonus_type = 'yellow'
                else:
                    # СТАРЫЙ ФОРМАТ: читаем из цвета ячейки
                    if row[0].fill and row[0].fill.start_color:
                        fill_color = row[0].fill.start_color.rgb if hasattr(row[0].fill.start_color, 'rgb') else None
                        if fill_color and fill_color in ['FF90EE90', '0090EE90', '90EE90']:
                            bonus_type = 'green'
                        elif fill_color and fill_color in ['FFFFFF00', '00FFFF00', 'FFFF00']:
                            bonus_type = 'yellow'
                
                if bonus_type == 'green':
                    bonus_markets1.add(market_id)
                elif bonus_type == 'yellow':
                    partial_bonus_markets1.add(market_id)
        
        markets2 = {}
        bonus_markets2 = set()
        partial_bonus_markets2 = set()  # Жёлтые маркеты
        
        # Проверяем есть ли колонка "Bonus Status" (новый формат)
        has_bonus_status_col2 = 'Bonus Status' in headers2
        bonus_status_col2 = headers2.index('Bonus Status') if has_bonus_status_col2 else None
        
        for row_idx, row in enumerate(ws2.iter_rows(min_row=2, values_only=False), 2):
            market_id = row[id_col2].value
            if market_id:
                markets2[market_id] = {
                    'title': row[title_col2].value,
                    'value': float(row[metric_col2].value) if row[metric_col2].value else 0
                }
                
                # Определяем бонусность
                bonus_type = None
                
                if has_bonus_status_col2:
                    # НОВЫЙ ФОРМАТ: читаем из колонки "Bonus Status"
                    bonus_status = row[bonus_status_col2].value
                    if bonus_status:
                        bonus_status_str = str(bonus_status).strip()
                        if bonus_status_str == "All outcomes":
                            bonus_type = 'green'
                        elif bonus_status_str != "No bonus" and bonus_status_str != "":
                            # Любое другое значение (например "2/4 outcomes", "Some outcomes")
                            bonus_type = 'yellow'
                else:
                    # СТАРЫЙ ФОРМАТ: читаем из цвета ячейки
                    if row[0].fill and row[0].fill.start_color:
                        fill_color = row[0].fill.start_color.rgb if hasattr(row[0].fill.start_color, 'rgb') else None
                        if fill_color and fill_color in ['FF90EE90', '0090EE90', '90EE90']:
                            bonus_type = 'green'
                        elif fill_color and fill_color in ['FFFFFF00', '00FFFF00', 'FFFF00']:
                            bonus_type = 'yellow'
                
                if bonus_type == 'green':
                    bonus_markets2.add(market_id)
                elif bonus_type == 'yellow':
                    partial_bonus_markets2.add(market_id)
        
        # Определяем бонусные маркеты из СВЕЖЕГО файла (для цвета)
        if latest_file_is_2:
            bonus_markets_latest = bonus_markets2  # file2 свежее (зелёные)
            partial_bonus_markets_latest = partial_bonus_markets2  # file2 свежее (жёлтые)
        else:
            bonus_markets_latest = bonus_markets1  # file1 свежее (зелёные)
            partial_bonus_markets_latest = partial_bonus_markets1  # file1 свежее (жёлтые)
        
        # Определяем маркеты которые КОГДА-ЛИБО были бонусными (для фильтра)
        bonus_markets_ever = (bonus_markets1 | bonus_markets2 | 
                             partial_bonus_markets1 | partial_bonus_markets2)
        
        # Получаем все уникальные market_id из обоих файлов
        all_market_ids = set(markets1.keys()) | set(markets2.keys())
        
        # Вычисляем дельту для всех маркетов
        comparison = []
        for market_id in all_market_ids:
            # Получаем данные или пустой dict если маркета нет в файле
            m1 = markets1.get(market_id, {'title': '', 'value': 0})
            m2 = markets2.get(market_id, {'title': '', 'value': 0})
            
            # Получаем title откуда есть
            if market_id in markets1 and m1['title']:
                title = m1['title']
            elif market_id in markets2 and m2['title']:
                title = m2['title']
            else:
                title = f'Market #{market_id}'  # Fallback если нигде нет
            
            val1 = m1['value']
            val2 = m2['value']
            delta = abs(val2 - val1)  # Абсолютное значение
            
            # Определяем тип бонуса из свежего файла (для ЦВЕТА)
            if market_id in bonus_markets_latest:
                color_type = 'green'
                is_bonus = True
            elif market_id in partial_bonus_markets_latest:
                color_type = 'yellow'
                is_bonus = True
            else:
                color_type = None
                is_bonus = False
            
            # Проверяем был ли КОГДА-ЛИБО бонусным (для ФИЛЬТРА)
            is_bonus_ever = market_id in bonus_markets_ever
            
            comparison.append({
                'market_id': market_id,
                'title': title,
                'value1': val1,
                'value2': val2,
                'delta': delta,
                'is_bonus': is_bonus,  # True если бонусный В СВЕЖЕМ файле
                'is_bonus_ever': is_bonus_ever,  # True если был бонусным КОГДА-ЛИБО
                'color_type': color_type,  # 'green', 'yellow' только если бонусный В СВЕЖЕМ
                'only_in_file1': market_id not in markets2,  # Только в первом файле
                'only_in_file2': market_id not in markets1   # Только во втором файле
            })
        
        # Сортируем по абсолютной дельте
        comparison.sort(key=lambda x: x['delta'], reverse=True)
        
        # Фильтр: только те что КОГДА-ЛИБО были бонусными
        if bonus_only:
            comparison = [item for item in comparison if item['is_bonus_ever']]
        
        return jsonify({
            'comparison': comparison,
            'metric': metric,
            'metric_name': metric_name,
            'file1': file1,
            'file2': file2,
            'bonus_only': bonus_only
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/save_comparison', methods=['POST'])
def save_comparison():
    """Сохранить результат сравнения в Excel"""
    data = request.json
    comparison = data.get('comparison')
    metric_name = data.get('metric_name')
    file1 = data.get('file1')
    file2 = data.get('file2')
    
    if not comparison:
        return jsonify({'error': 'Нет данных для сохранения'}), 400
    
    try:
        from openpyxl.styles import PatternFill, Font, Alignment
        
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Сравнение"
        
        # Заголовки (без процентов)
        headers = ['Market ID', 'Market Title', file1, file2, 'Дельта (абс.)']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(1, col, header)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal='center')
        
        # Данные
        bonus_fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
        
        for row, item in enumerate(comparison, 2):
            ws.cell(row, 1, item['market_id'])
            ws.cell(row, 2, item['title'])
            ws.cell(row, 3, item['value1'])
            ws.cell(row, 4, item['value2'])
            ws.cell(row, 5, item['delta'])
            
            # Форматируем числа
            ws.cell(row, 3).number_format = '#,##0.00'
            ws.cell(row, 4).number_format = '#,##0.00'
            ws.cell(row, 5).number_format = '#,##0.00'
            
            # Если бонусный маркет - выделяем зелёным
            if item.get('is_bonus', False):
                for col in range(1, 6):
                    ws.cell(row, col).fill = bonus_fill
        
        # Ширина колонок
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 50
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 18
        ws.column_dimensions['E'].width = 18
        
        # Сохраняем
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        metric = data.get('metric', 'volume_24h')
        filename = f"comparison_{metric}_{timestamp}.xlsx"
        filepath = os.path.join('data', filename)
        wb.save(filepath)
        
        return jsonify({
            'status': 'success',
            'filename': filename
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


def load_and_process_order_books(order_books_file, depth, calculate_outcomes=False):
    """
    Загружает данные стаканов из JSON файла и обрабатывает их
    
    Args:
        order_books_file: имя JSON файла со стаканами
        depth: диапазон углубления
        calculate_outcomes: True если нужно матчить по исходам, False - по маркетам
        
    Returns:
        Словарь {key: {...order_book_data...}}
        где key = (market_id, outcome) если calculate_outcomes=True, иначе key = market_id
    """
    filepath = os.path.join('data', order_books_file)
    
    if not os.path.exists(filepath):
        return {}
    
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            snapshot = json.load(f)
    except Exception:
        return {}
    
    order_books_data = {}
    
    for market in snapshot.get('markets', []):
        market_id = market.get('market_id')
        
        for outcome in market.get('outcomes', []):
            outcome_title = outcome.get('outcome_title', '')
            order_book = outcome.get('order_book', {})
            
            # Получаем ордера
            asks = order_book.get('asks', [])
            bids = order_book.get('bids', [])
            
            # Находим лучшие цены
            best_ask = None
            best_bid = None
            
            if asks:
                sorted_asks = sorted(asks, key=lambda x: x['price'])
                best_ask = sorted_asks[0]['price']
            
            if bids:
                sorted_bids = sorted(bids, key=lambda x: x['price'], reverse=True)
                best_bid = sorted_bids[0]['price']
            
            # Рассчитываем спред
            spread = None
            spread_percent = None
            if best_ask is not None and best_bid is not None:
                spread = best_ask - best_bid
                if best_bid > 0:
                    spread_percent = (spread / best_bid) * 100
            
            # Рассчитываем ликвидность в диапазоне для asks
            liquidity_ask = 0
            if best_ask is not None:
                max_ask_price = best_ask + depth
                for ask in asks:
                    if best_ask <= ask['price'] <= max_ask_price:
                        liquidity_ask += ask['volume']
            
            # Рассчитываем ликвидность в диапазоне для bids
            liquidity_bid = 0
            if best_bid is not None:
                min_bid_price = best_bid - depth
                for bid in bids:
                    if min_bid_price <= bid['price'] <= best_bid:
                        liquidity_bid += bid['volume']
            
            # Формируем данные
            ob_data = {
                'best_ask': best_ask,
                'best_bid': best_bid,
                'spread': spread,
                'spread_percent': spread_percent,
                'liquidity_ask': liquidity_ask,
                'liquidity_bid': liquidity_bid
            }
            
            # Формируем ключ в зависимости от режима
            if calculate_outcomes:
                key = (market_id, outcome_title)
            else:
                # Для маркетов берём только первый исход (обычно YES)
                # Или можно усреднить, но обычно для бинарных маркетов это YES
                key = market_id
            
            order_books_data[key] = ob_data
    
    return order_books_data


@app.route('/api/calculate_custom_volume', methods=['POST'])
def calculate_custom_volume():
    """Альтернативный подсчёт объёма - суммирование Volume 24h из нескольких файлов"""
    data = request.json
    files = data.get('files', [])
    show_details = data.get('show_details', False)
    calculate_outcomes = data.get('calculate_outcomes', False)
    bonus_only = data.get('bonus_only', False)
    
    # Параметры для данных стаканов
    order_books_file = data.get('order_books_file')
    order_books_depth = data.get('order_books_depth', 0.005)
    
    if not files or len(files) < 1:
        return jsonify({'error': 'Выбери хотя бы один файл'}), 400
    
    # Загружаем данные стаканов если указаны
    order_books_data = {}
    if order_books_file:
        order_books_data = load_and_process_order_books(order_books_file, order_books_depth, calculate_outcomes)
    
    try:
        # Определяем самый свежий файл (для определения бонусности)
        latest_file = None
        latest_dt = None
        
        for filename in files:
            dt = extract_datetime_from_filename(filename)
            if dt:
                if latest_dt is None or dt > latest_dt:
                    latest_dt = dt
                    latest_file = filename
        
        # Если не удалось определить - берём последний в списке
        if latest_file is None:
            latest_file = files[-1]
        
        # === ВЕТКА 1: Подсчёт исходов ===
        if calculate_outcomes:
            # Словарь для накопления: {(market_id, outcome): {'title': ..., 'volume': ..., 'is_bonus': ..., 'details': [...]}}
            outcomes_total = {}
            
            for file_idx, filename in enumerate(files):
                filepath = os.path.join('data', filename)
                
                if not os.path.exists(filepath):
                    return jsonify({'error': f'Файл {filename} не найден'}), 404
                
                wb = openpyxl.load_workbook(filepath)
                
                # Читаем лист "Детальные данные"
                if 'Детальные данные' not in wb.sheetnames:
                    return jsonify({'error': f'В файле {filename} нет листа "Детальные данные"'}), 400
                
                ws = wb['Детальные данные']
                
                # Определяем колонки
                headers = [cell.value for cell in ws[1]]
                
                id_col = headers.index('Market ID') if 'Market ID' in headers else 0
                title_col = headers.index('Market Title') if 'Market Title' in headers else 1
                outcome_col = headers.index('Outcome Option') if 'Outcome Option' in headers else 7
                volume_24h_col = headers.index('Outcome Volume 24h') if 'Outcome Volume 24h' in headers else 10
                volume_7d_col = headers.index('Outcome Volume 7d') if 'Outcome Volume 7d' in headers else None
                price_col = headers.index('Outcome Price') if 'Outcome Price' in headers else None
                
                # Проверяем есть ли колонка "Has Bonus" (новый формат)
                has_bonus_col = 'Has Bonus' in headers
                has_bonus_col_idx = headers.index('Has Bonus') if has_bonus_col else None
                
                # Читаем данные
                for row in ws.iter_rows(min_row=2, values_only=False):
                    market_id = row[id_col].value
                    outcome = row[outcome_col].value
                    
                    if not market_id or not outcome:
                        continue
                    
                    key = (market_id, outcome)
                    title = row[title_col].value
                    volume_24h = float(row[volume_24h_col].value) if row[volume_24h_col].value else 0
                    
                    # Определяем, является ли это самым свежим файлом
                    is_latest_file = (filename == latest_file)
                    
                    # Безопасное чтение Volume 7d (только из свежего файла)
                    volume_7d = None
                    if volume_7d_col is not None and is_latest_file:
                        volume_7d_cell = row[volume_7d_col] if volume_7d_col < len(row) else None
                        if volume_7d_cell and volume_7d_cell.value:
                            try:
                                volume_7d = float(volume_7d_cell.value)
                            except (ValueError, TypeError):
                                volume_7d = None
                    
                    # Безопасное чтение цены
                    price = None
                    if price_col is not None:
                        price_cell = row[price_col] if price_col < len(row) else None
                        if price_cell and price_cell.value:
                            try:
                                price = float(price_cell.value)
                            except (ValueError, TypeError):
                                price = None
                    
                    # Проверяем бонусность из ТЕКУЩЕГО файла
                    is_bonus_in_file = False
                    
                    if has_bonus_col:
                        # НОВЫЙ ФОРМАТ: читаем из колонки "Has Bonus"
                        if has_bonus_col_idx < len(row):
                            has_bonus_cell = row[has_bonus_col_idx]
                            if has_bonus_cell:
                                has_bonus_value = has_bonus_cell.value
                                is_bonus_in_file = (has_bonus_value == "Yes")
                    else:
                        # СТАРЫЙ ФОРМАТ: читаем из цвета
                        if len(row) > 0 and row[0] and row[0].fill and row[0].fill.start_color:
                            fill_color = row[0].fill.start_color.rgb if hasattr(row[0].fill.start_color, 'rgb') else None
                            if fill_color and fill_color in ['FF90EE90', '0090EE90', '90EE90']:
                                is_bonus_in_file = True
                    
                    # Инициализируем или накапливаем
                    if key not in outcomes_total:
                        outcomes_total[key] = {
                            'title': title,
                            'outcome': outcome,
                            'volume': 0,
                            'volume_7d': None,  # Volume 7d из свежего файла
                            'price': None,  # Цена из свежего файла
                            'is_bonus': False,  # Бонусный В СВЕЖЕМ файле
                            'is_bonus_ever': False,  # Бонусный КОГДА-ЛИБО
                            'details': [0] * len(files)
                        }
                    
                    outcomes_total[key]['volume'] += volume_24h
                    outcomes_total[key]['details'][file_idx] = volume_24h
                    
                    # Обновляем бонусность, цену и volume_7d из СВЕЖЕГО файла
                    if is_latest_file:
                        outcomes_total[key]['is_bonus'] = is_bonus_in_file
                        if price is not None:
                            outcomes_total[key]['price'] = price
                        if volume_7d is not None:
                            outcomes_total[key]['volume_7d'] = volume_7d
                    
                    # Обновляем is_bonus_ever если бонусный в ЛЮБОМ файле
                    if is_bonus_in_file:
                        outcomes_total[key]['is_bonus_ever'] = True
            
            # Определяем тип маркета для каждого (binary/categorical)
            market_outcome_counts = {}
            for key in outcomes_total.keys():
                market_id, outcome = key
                if market_id not in market_outcome_counts:
                    market_outcome_counts[market_id] = 0
                market_outcome_counts[market_id] += 1
            
            # Подсчитываем суммарные объёмы маркетов (сумма всех исходов)
            market_volumes = {}
            for key, data in outcomes_total.items():
                market_id, outcome = key
                if market_id not in market_volumes:
                    market_volumes[market_id] = 0
                market_volumes[market_id] += data['volume']
            
            # Преобразуем в список
            results = []
            for key, data in outcomes_total.items():
                market_id, outcome = key
                
                # Определяем тип маркета
                outcome_count = market_outcome_counts.get(market_id, 0)
                market_type = 'binary' if outcome_count == 2 else 'categorical'
                
                result_item = {
                    'market_id': market_id,
                    'title': data['title'],
                    'market_type': market_type,  # binary или categorical
                    'outcome': outcome,
                    'price': data['price'],  # Цена исхода из свежего файла
                    'custom_volume': data['volume'],
                    'volume_7d': data['volume_7d'],  # Volume 7d из свежего файла
                    'market_volume': market_volumes.get(market_id, 0),  # Суммарный объём маркета
                    'is_bonus': data['is_bonus'],  # Бонусный В СВЕЖЕМ файле
                    'is_bonus_ever': data['is_bonus_ever'],  # Бонусный КОГДА-ЛИБО
                    'color_type': 'green' if data['is_bonus'] else None  # Зелёный только если бонусный В СВЕЖЕМ
                }
                
                if show_details:
                    result_item['details'] = data['details']
                
                results.append(result_item)
            
            # Фильтр: только те что КОГДА-ЛИБО были бонусными
            if bonus_only:
                results = [item for item in results if item['is_bonus_ever']]
            
            # Добавляем данные стаканов если есть
            if order_books_data:
                for item in results:
                    key = (item['market_id'], item['outcome'])
                    if key in order_books_data:
                        ob_data = order_books_data[key]
                        item['best_ask'] = ob_data['best_ask']
                        item['best_bid'] = ob_data['best_bid']
                        item['spread'] = ob_data['spread']
                        item['spread_percent'] = ob_data['spread_percent']
                        item['liquidity_ask'] = ob_data['liquidity_ask']
                        item['liquidity_bid'] = ob_data['liquidity_bid']
                    else:
                        # Если данных нет - заполняем None
                        item['best_ask'] = None
                        item['best_bid'] = None
                        item['spread'] = None
                        item['spread_percent'] = None
                        item['liquidity_ask'] = None
                        item['liquidity_bid'] = None
            
            results.sort(key=lambda x: x['custom_volume'], reverse=True)
            
            return jsonify({
                'results': results,
                'files_count': len(files),
                'markets_count': len(results),
                'filenames': files,
                'show_details': show_details,
                'bonus_only': bonus_only,
                'calculate_outcomes': True,
                'order_books_included': bool(order_books_file)
            })
        
        # === ВЕТКА 2: Подсчёт маркетов (по умолчанию) ===
        # Словарь для накопления объёмов: {market_id: {'title': ..., 'volume': ..., 'is_bonus': ..., 'details': [...]}}
        markets_total = {}
        
        # Проходим по каждому файлу
        for file_idx, filename in enumerate(files):
            filepath = os.path.join('data', filename)
            
            if not os.path.exists(filepath):
                return jsonify({'error': f'Файл {filename} не найден'}), 404
            
            # Загружаем Excel
            wb = openpyxl.load_workbook(filepath)
            
            # Читаем лист "Сводная информация"
            if 'Сводная информация' not in wb.sheetnames:
                return jsonify({'error': f'В файле {filename} нет листа "Сводная информация"'}), 400
            
            ws = wb['Сводная информация']
            
            # Определяем индексы колонок
            headers = [cell.value for cell in ws[1]]
            
            id_col = headers.index('Market ID') if 'Market ID' in headers else 0
            title_col = headers.index('Market Title') if 'Market Title' in headers else 1
            volume_24h_col = headers.index('Volume 24h') if 'Volume 24h' in headers else 6
            volume_7d_col = headers.index('Volume 7d') if 'Volume 7d' in headers else None
            
            # Проверяем есть ли колонка "Bonus Status" (новый формат)
            has_bonus_status_col = 'Bonus Status' in headers
            bonus_status_col = headers.index('Bonus Status') if has_bonus_status_col else None
            
            # Читаем данные
            for row in ws.iter_rows(min_row=2, values_only=False):
                market_id = row[id_col].value
                
                if not market_id:
                    continue
                
                title = row[title_col].value
                volume_24h = float(row[volume_24h_col].value) if row[volume_24h_col].value else 0
                
                # Безопасное чтение Volume 7d (только из свежего файла)
                volume_7d = None
                is_latest_file = (filename == latest_file)
                if volume_7d_col is not None and is_latest_file:
                    volume_7d_cell = row[volume_7d_col] if volume_7d_col < len(row) else None
                    if volume_7d_cell and volume_7d_cell.value:
                        try:
                            volume_7d = float(volume_7d_cell.value)
                        except (ValueError, TypeError):
                            volume_7d = None
                
                # Проверяем бонусность из ТЕКУЩЕГО файла
                is_bonus_in_file = False
                color_type_in_file = None
                
                if has_bonus_status_col:
                    # НОВЫЙ ФОРМАТ: читаем из колонки "Bonus Status"
                    if bonus_status_col < len(row):
                        bonus_status_cell = row[bonus_status_col]
                        if bonus_status_cell:
                            bonus_status = bonus_status_cell.value
                            if bonus_status:
                                bonus_status_str = str(bonus_status).strip()
                                if bonus_status_str == "All outcomes":
                                    is_bonus_in_file = True
                                    color_type_in_file = 'green'
                                elif bonus_status_str != "No bonus" and bonus_status_str != "":
                                    is_bonus_in_file = True
                                    color_type_in_file = 'yellow'
                else:
                    # СТАРЫЙ ФОРМАТ: читаем из цвета ячейки
                    if len(row) > 0 and row[0] and row[0].fill and row[0].fill.start_color:
                        fill_color = row[0].fill.start_color.rgb if hasattr(row[0].fill.start_color, 'rgb') else None
                        if fill_color and fill_color in ['FF90EE90', '0090EE90', '90EE90']:
                            is_bonus_in_file = True
                            color_type_in_file = 'green'
                        elif fill_color and fill_color in ['FFFFFF00', '00FFFF00', 'FFFF00']:
                            is_bonus_in_file = True
                            color_type_in_file = 'yellow'
                
                # Добавляем или накапливаем
                if market_id not in markets_total:
                    markets_total[market_id] = {
                        'title': title,
                        'volume': 0,
                        'volume_7d': None,  # Volume 7d из свежего файла
                        'is_bonus': False,  # Бонусный В СВЕЖЕМ файле
                        'is_bonus_ever': False,  # Бонусный КОГДА-ЛИБО
                        'color_type': None,  # Цвет из СВЕЖЕГО файла
                        'details': [0] * len(files)
                    }
                
                markets_total[market_id]['volume'] += volume_24h
                markets_total[market_id]['details'][file_idx] = volume_24h
                
                # Обновляем бонусность и volume_7d из СВЕЖЕГО файла
                if is_latest_file:
                    markets_total[market_id]['is_bonus'] = is_bonus_in_file
                    markets_total[market_id]['color_type'] = color_type_in_file
                    if volume_7d is not None:
                        markets_total[market_id]['volume_7d'] = volume_7d
                
                # Обновляем is_bonus_ever если бонусный в ЛЮБОМ файле
                if is_bonus_in_file:
                    markets_total[market_id]['is_bonus_ever'] = True
        
        # Преобразуем в список и сортируем по объёму
        results = []
        for market_id, data in markets_total.items():
            result_item = {
                'market_id': market_id,
                'title': data['title'],
                'custom_volume': data['volume'],
                'volume_7d': data['volume_7d'],  # Volume 7d из свежего файла
                'is_bonus': data['is_bonus'],  # Бонусный В СВЕЖЕМ файле
                'is_bonus_ever': data['is_bonus_ever'],  # Бонусный КОГДА-ЛИБО
                'color_type': data['color_type']  # 'green', 'yellow', или None (только из СВЕЖЕГО)
            }
            
            # Добавляем детализацию если запрошено
            if show_details:
                result_item['details'] = data['details']
            
            results.append(result_item)
        
        # Фильтр: только те что КОГДА-ЛИБО были бонусными
        if bonus_only:
            results = [item for item in results if item['is_bonus_ever']]
        
        # Добавляем данные стаканов если есть
        if order_books_data:
            for item in results:
                market_id = item['market_id']
                if market_id in order_books_data:
                    ob_data = order_books_data[market_id]
                    item['best_ask'] = ob_data['best_ask']
                    item['best_bid'] = ob_data['best_bid']
                    item['spread'] = ob_data['spread']
                    item['spread_percent'] = ob_data['spread_percent']
                    item['liquidity_ask'] = ob_data['liquidity_ask']
                    item['liquidity_bid'] = ob_data['liquidity_bid']
                else:
                    # Если данных нет - заполняем None
                    item['best_ask'] = None
                    item['best_bid'] = None
                    item['spread'] = None
                    item['spread_percent'] = None
                    item['liquidity_ask'] = None
                    item['liquidity_bid'] = None
        
        results.sort(key=lambda x: x['custom_volume'], reverse=True)
        
        return jsonify({
            'results': results,
            'files_count': len(files),
            'markets_count': len(results),
            'filenames': files,
            'show_details': show_details,
            'bonus_only': bonus_only,
            'order_books_included': bool(order_books_file)
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/save_custom_volume', methods=['POST'])
def save_custom_volume():
    """Сохранить результат альтернативного подсчёта в Excel"""
    data = request.json
    results = data.get('results')
    files_count = data.get('files_count')
    filenames = data.get('filenames', [])
    show_details = data.get('show_details', False)
    
    if not results:
        return jsonify({'error': 'Нет данных для сохранения'}), 400
    
    try:
        from openpyxl.styles import PatternFill, Font, Alignment
        
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Альтернативный объём"
        
        # Заголовки
        headers = ['Market ID', 'Market Title', f'Сумма Volume 24h ({files_count} файлов)']
        
        # Добавляем детализацию если нужно
        if show_details and filenames:
            for filename in filenames:
                # Укорачиваем имя файла для заголовка
                short_name = filename.replace('opinion_snapshot_', '').replace('.xlsx', '')
                headers.append(f'Vol 24h\n{short_name}')
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(1, col, header)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        
        # Данные
        bonus_fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
        
        for row, item in enumerate(results, 2):
            ws.cell(row, 1, item['market_id'])
            ws.cell(row, 2, item['title'])
            ws.cell(row, 3, item['custom_volume'])
            
            # Форматируем числа
            ws.cell(row, 3).number_format = '#,##0.00'
            
            # Добавляем детализацию если есть
            if show_details and 'details' in item:
                for col_idx, detail_val in enumerate(item['details'], 4):
                    ws.cell(row, col_idx, detail_val)
                    ws.cell(row, col_idx).number_format = '#,##0.00'
            
            # Если бонусный - выделяем зелёным
            if item.get('is_bonus', False):
                num_cols = 3 + (len(item.get('details', [])) if show_details else 0)
                for col in range(1, num_cols + 1):
                    ws.cell(row, col).fill = bonus_fill
        
        # Ширина колонок
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 50
        ws.column_dimensions['C'].width = 25
        
        # Ширина для детализации
        if show_details and filenames:
            for col_idx in range(4, 4 + len(filenames)):
                ws.column_dimensions[get_column_letter(col_idx)].width = 18
        
        # Сохраняем
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        detail_suffix = "_detailed" if show_details else ""
        filename = f"custom_volume_{files_count}files{detail_suffix}_{timestamp}.xlsx"
        filepath = os.path.join('data', filename)
        wb.save(filepath)
        
        return jsonify({
            'status': 'success',
            'filename': filename
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/collect_order_books', methods=['POST'])
def collect_order_books():
    """
    API endpoint для сбора стаканов для указанных маркетов
    Принимает:
    - source_file: имя Excel или JSON файла
    - proxies: список прокси (опционально)
    - threads: количество потоков (по умолчанию 1)
    """
    global order_books_status
    
    if order_books_status['running']:
        return jsonify({'error': 'Сбор стаканов уже запущен'}), 400
    
    data = request.json
    topic_ids = data.get('topic_ids', [])
    source_file = data.get('source_file')
    proxies = data.get('proxies', [])
    threads = data.get('threads', 1)
    
    # Если указан файл-источник, загружаем из него topic_ids
    if source_file and not topic_ids:
        source_path = os.path.join('data', source_file)
        if not os.path.exists(source_path):
            return jsonify({'error': 'Файл-источник не найден'}), 404
        
        try:
            # Проверяем расширение файла
            if source_file.endswith('.xlsx'):
                # Excel файл - извлекаем Market ID из листа "Сводная информация"
                topic_ids = extract_market_ids_from_excel(source_path)
                
                if not topic_ids:
                    return jsonify({'error': 'В Excel файле не найдены Market ID'}), 400
                    
            elif source_file.endswith('.json'):
                # JSON файл - извлекаем market_id из маркетов
                with open(source_path, 'r', encoding='utf-8') as f:
                    snapshot = json.load(f)
                
                topic_ids = [m['market_id'] for m in snapshot.get('markets', []) if m.get('market_id')]
                
                if not topic_ids:
                    return jsonify({'error': 'В JSON файле не найдены маркеты'}), 400
            else:
                return jsonify({'error': 'Неподдерживаемый формат файла. Используйте .xlsx или .json'}), 400
                
        except Exception as e:
            return jsonify({'error': f'Ошибка чтения файла: {str(e)}'}), 500
    
    if not topic_ids:
        return jsonify({'error': 'Не указаны ID маркетов'}), 400
    
    def run_order_books_collection():
        global order_books_status
        try:
            order_books_status['running'] = True
            order_books_status['progress'] = 0
            order_books_status['current_market'] = 0
            order_books_status['total_markets'] = len(topic_ids)
            order_books_status['message'] = 'Инициализация...'
            order_books_status['error'] = None
            order_books_status['filename'] = None
            
            # Создаём коллектор с прокси
            collector = OrderBookCollector(proxies=proxies if proxies else None)
            
            order_books_status['progress'] = 5
            order_books_status['message'] = 'Сбор стаканов...'
            
            if threads > 1:
                # МНОГОПОТОЧНЫЙ РЕЖИМ
                # Используем внутренний метод для многопоточности
                all_order_books = collector.get_all_markets_order_books(topic_ids, max_workers=threads)
                
                # Обновляем прогресс постфактум
                order_books_status['current_market'] = len(topic_ids)
                order_books_status['progress'] = 90
            else:
                # ПОСЛЕДОВАТЕЛЬНЫЙ РЕЖИМ с детальным прогрессом
                all_order_books = []
                for idx, topic_id in enumerate(topic_ids, 1):
                    order_books_status['current_market'] = idx
                    order_books_status['progress'] = 5 + int((idx / len(topic_ids)) * 85)
                    order_books_status['message'] = f'Обработка маркета {idx}/{len(topic_ids)}'
                    
                    market_order_books = collector.get_market_order_books(topic_id)
                    if market_order_books:
                        all_order_books.append(market_order_books)
                    
                    # Задержка только без прокси и в последовательном режиме
                    if idx < len(topic_ids) and not proxies:
                        time.sleep(0.5)
            
            if not all_order_books:
                order_books_status['error'] = 'Не удалось собрать ни одного стакана'
                order_books_status['running'] = False
                return
            
            order_books_status['progress'] = 90
            order_books_status['message'] = 'Создание снимка...'
            
            snapshot = collector.create_snapshot(topic_ids)
            # Обновляем данные маркетов в снимке
            snapshot['markets'] = all_order_books
            
            order_books_status['progress'] = 95
            order_books_status['message'] = 'Сохранение...'
            
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"order_books_{timestamp}.json"
            filepath = os.path.join('data', filename)
            
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(snapshot, f, indent=2, ensure_ascii=False)
            
            order_books_status['progress'] = 100
            order_books_status['message'] = 'Готово!'
            order_books_status['filename'] = filename
            order_books_status['running'] = False
            
        except Exception as e:
            order_books_status['error'] = str(e)
            order_books_status['running'] = False
    
    # Запускаем в отдельном потоке
    thread = threading.Thread(target=run_order_books_collection)
    thread.start()
    
    return jsonify({'status': 'started', 'total_markets': len(topic_ids)})


@app.route('/api/order_books_status')
def get_order_books_status():
    """Получить статус сбора стаканов"""
    return jsonify(order_books_status)


@app.route('/api/order_books/<filename>')
def get_order_books_data(filename):
    """Получить данные стаканов из JSON файла"""
    filepath = os.path.join('data', filename)
    
    if not os.path.exists(filepath):
        return jsonify({'error': 'Файл не найден'}), 404
    
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            snapshot = json.load(f)
        
        # Подготавливаем данные для отображения
        markets_summary = []
        
        for market in snapshot.get('markets', []):
            market_summary = {
                'market_id': market['market_id'],
                'title': market['title'],
                'type': market['type'],
                'outcomes_count': market['outcomes_count'],
                'url': market['url'],
                'outcomes': []
            }
            
            for outcome in market.get('outcomes', []):
                order_book = outcome.get('order_book', {})
                outcome_summary = {
                    'title': outcome['outcome_title'],
                    'last_price': order_book.get('last_price', 0),
                    'total_orders': order_book.get('total_orders_count', 0),
                    'total_volume': order_book.get('total_volume', 0),
                    'ask_orders': order_book.get('ask_orders_count', 0),
                    'bid_orders': order_book.get('bid_orders_count', 0),
                    'best_ask': order_book.get('best_ask'),
                    'best_bid': order_book.get('best_bid'),
                    'spread': order_book.get('spread'),
                    'spread_percent': order_book.get('spread_percent')
                }
                market_summary['outcomes'].append(outcome_summary)
            
            markets_summary.append(market_summary)
        
        return jsonify({
            'timestamp': snapshot.get('timestamp'),
            'total_markets': snapshot.get('total_markets', 0),
            'total_outcomes': snapshot.get('total_outcomes', 0),
            'total_orders': snapshot.get('total_orders', 0),
            'total_volume': snapshot.get('total_volume', 0),
            'markets': markets_summary
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/merge_order_books', methods=['POST'])
def merge_order_books():
    """
    Объединяет несколько JSON файлов со стаканами
    При дублировании market_id берётся более свежая версия
    """
    data = request.json
    files = data.get('files', [])
    
    if len(files) < 2:
        return jsonify({'error': 'Нужно минимум 2 файла для объединения'}), 400
    
    try:
        # Словарь для хранения маркетов: {market_id: (timestamp, market_data)}
        markets_dict = {}
        
        # Читаем все файлы
        for filename in files:
            filepath = os.path.join('data', filename)
            
            if not os.path.exists(filepath):
                return jsonify({'error': f'Файл {filename} не найден'}), 404
            
            with open(filepath, 'r', encoding='utf-8') as f:
                snapshot = json.load(f)
            
            file_timestamp = snapshot.get('timestamp', '')
            
            # Обрабатываем каждый маркет
            for market in snapshot.get('markets', []):
                market_id = market.get('market_id')
                
                if market_id:
                    # Если маркет уже есть, сравниваем timestamp-ы
                    if market_id in markets_dict:
                        existing_timestamp = markets_dict[market_id][0]
                        # Берём более свежий (больший timestamp)
                        if file_timestamp > existing_timestamp:
                            markets_dict[market_id] = (file_timestamp, market)
                    else:
                        markets_dict[market_id] = (file_timestamp, market)
        
        # Собираем итоговый список маркетов
        merged_markets = [market_data for timestamp, market_data in markets_dict.values()]
        
        # Подсчитываем статистику
        total_outcomes = sum(m['outcomes_count'] for m in merged_markets)
        total_orders = sum(
            sum(o['order_book']['total_orders_count'] for o in m['outcomes'])
            for m in merged_markets
        )
        total_volume = sum(
            sum(o['order_book']['total_volume'] for o in m['outcomes'])
            for m in merged_markets
        )
        
        # Создаём объединённый снимок
        merged_snapshot = {
            'timestamp': datetime.utcnow().isoformat(),
            'source': 'merged_order_books',
            'merged_from': files,
            'total_markets': len(merged_markets),
            'total_outcomes': total_outcomes,
            'total_orders': total_orders,
            'total_volume': total_volume,
            'markets': merged_markets
        }
        
        # Сохраняем
        timestamp_str = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"order_books_merged_{timestamp_str}.json"
        filepath = os.path.join('data', filename)
        
        with open(filepath, 'w', encoding='utf-8') as f:
            json.dump(merged_snapshot, f, indent=2, ensure_ascii=False)
        
        # Статистика
        total_markets_in_files = sum(
            len(json.load(open(os.path.join('data', f), 'r', encoding='utf-8')).get('markets', []))
            for f in files
        )
        
        return jsonify({
            'status': 'success',
            'filename': filename,
            'total_markets': len(merged_markets),
            'unique_markets': len(merged_markets),
            'duplicates_replaced': total_markets_in_files - len(merged_markets),
            'merged_from_count': len(files)
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/analyze_liquidity', methods=['POST'])
def analyze_liquidity():
    """
    Анализирует ликвидность в заданном диапазоне от лучших цен
    """
    data = request.json
    filename = data.get('filename')
    depth = data.get('depth', 0.005)
    
    if not filename:
        return jsonify({'error': 'Не указан файл'}), 400
    
    filepath = os.path.join('data', filename)
    
    if not os.path.exists(filepath):
        return jsonify({'error': 'Файл не найден'}), 404
    
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            snapshot = json.load(f)
        
        results = []
        
        for market in snapshot.get('markets', []):
            market_id = market.get('market_id')
            market_title = market.get('title', 'Unknown')
            
            for outcome in market.get('outcomes', []):
                outcome_title = outcome.get('outcome_title', 'Unknown')
                order_book = outcome.get('order_book', {})
                
                # Получаем ордера
                asks = order_book.get('asks', [])
                bids = order_book.get('bids', [])
                
                # Находим лучшие цены
                best_ask = None
                best_bid = None
                
                if asks:
                    # Сортируем asks по цене (от меньшей к большей)
                    sorted_asks = sorted(asks, key=lambda x: x['price'])
                    best_ask = sorted_asks[0]['price']
                
                if bids:
                    # Сортируем bids по цене (от большей к меньшей)
                    sorted_bids = sorted(bids, key=lambda x: x['price'], reverse=True)
                    best_bid = sorted_bids[0]['price']
                
                # Рассчитываем спред
                spread = None
                spread_percent = None
                if best_ask is not None and best_bid is not None:
                    spread = best_ask - best_bid
                    if best_bid > 0:
                        spread_percent = (spread / best_bid) * 100
                
                # Рассчитываем ликвидность в диапазоне для asks
                liquidity_ask = 0
                if best_ask is not None:
                    max_ask_price = best_ask + depth
                    for ask in asks:
                        if best_ask <= ask['price'] <= max_ask_price:
                            liquidity_ask += ask['volume']
                
                # Рассчитываем ликвидность в диапазоне для bids
                liquidity_bid = 0
                if best_bid is not None:
                    min_bid_price = best_bid - depth
                    for bid in bids:
                        if min_bid_price <= bid['price'] <= best_bid:
                            liquidity_bid += bid['volume']
                
                results.append({
                    'market_id': market_id,
                    'market_title': market_title,
                    'outcome_title': outcome_title,
                    'best_ask': best_ask,
                    'best_bid': best_bid,
                    'spread': spread,
                    'spread_percent': spread_percent,
                    'liquidity_ask': liquidity_ask,
                    'liquidity_bid': liquidity_bid,
                    'total_orders': len(asks) + len(bids)
                })
        
        return jsonify({
            'status': 'success',
            'total_outcomes': len(results),
            'depth': depth,
            'results': results
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    print("="*70)
    print("🚀 Opinion.trade Dashboard")
    print("="*70)
    print("\n📊 Открой в браузере: http://localhost:5000")
    print("\n💡 Для остановки нажми Ctrl+C\n")
    
    app.run(debug=True, host='0.0.0.0', port=5000)
