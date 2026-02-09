#!/usr/bin/env python3
"""
Модуль для сбора данных стаканов (order books) с Opinion.trade
Работает через публичный API без авторизации
"""

import requests
import json
from datetime import datetime
from typing import List, Dict, Optional, Tuple
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading


class OrderBookCollector:
    """Класс для сбора данных стаканов (order books)"""
    
    def __init__(self, proxies: Optional[List[str]] = None):
        """
        Args:
            proxies: список прокси в формате http://user:pass@host:port
        """
        self.market_detail_url = "https://proxy.opinion.trade:8443/api/bsc/api/v2/topic/mutil"
        self.order_book_url = "https://proxy.opinion.trade:8443/api/bsc/api/v2/order/market/depth"
        self.headers = {
            'accept': 'application/json',
            'accept-encoding': 'gzip, deflate, br, zstd',
            'accept-language': 'ru,en;q=0.9',
            'origin': 'https://app.opinion.trade',
            'referer': 'https://app.opinion.trade/',
            'sec-ch-ua': '"Not(A:Brand";v="8", "Chromium";v="144", "Brave";v="144"',
            'sec-ch-ua-mobile': '?0',
            'sec-ch-ua-platform': '"Windows"',
            'sec-fetch-dest': 'empty',
            'sec-fetch-mode': 'cors',
            'sec-fetch-site': 'same-site',
            'sec-gpc': '1',
            'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/144.0.0.0 Safari/537.36',
            'x-device-kind': 'web'
        }
        
        # Прокси
        self.proxies_list = proxies if proxies else []
        self.proxy_index = 0
        self.proxy_lock = threading.Lock()
    
    def get_next_proxy(self) -> Optional[Dict[str, str]]:
        """Получает следующий прокси из списка (ротация)"""
        if not self.proxies_list:
            return None
        
        with self.proxy_lock:
            proxy_url = self.proxies_list[self.proxy_index]
            self.proxy_index = (self.proxy_index + 1) % len(self.proxies_list)
        
        return {
            'http': proxy_url,
            'https': proxy_url
        }
    
    def get_market_details(self, topic_id: int, retry: int = 3) -> Optional[Dict]:
        """
        Получает детальные данные о маркете включая question_id и symbol
        
        Args:
            topic_id: ID маркета (топика)
            retry: количество попыток при ошибке
            
        Returns:
            Словарь с данными маркета или None в случае ошибки
        """
        # Сначала пробуем endpoint для категориальных маркетов (mutil)
        url_multi = f"{self.market_detail_url}/{topic_id}"
        # Альтернативный endpoint для бинарных маркетов
        url_binary = f"https://proxy.opinion.trade:8443/api/bsc/api/v2/topic/{topic_id}"
        
        # Получаем прокси для этого запроса
        proxies = self.get_next_proxy()
        
        # Пробуем оба endpoint-а
        for url in [url_multi, url_binary]:
            for attempt in range(retry):
                try:
                    response = requests.get(
                        url,
                        headers=self.headers,
                        proxies=proxies,
                        timeout=30
                    )
                    response.raise_for_status()
                    data = response.json()
                    
                    if data.get('errno') == 0:
                        result = data.get('result')
                        if result is not None:
                            market_data = result.get('data')
                            if market_data:
                                return market_data
                        
                        # Если этот endpoint не вернул данные, пробуем следующий
                        break
                    else:
                        # API вернул ошибку, пробуем следующий endpoint
                        break
                        
                except requests.exceptions.HTTPError as e:
                    if response.status_code == 429:  # Rate limit
                        wait_time = 2 ** attempt
                        time.sleep(wait_time)
                        continue
                    elif response.status_code == 404:
                        # 404 - пробуем следующий endpoint
                        break
                    else:
                        if attempt < retry - 1:
                            time.sleep(0.5)
                            continue
                        break
                        
                except requests.exceptions.RequestException as e:
                    if attempt < retry - 1:
                        time.sleep(0.5)
                        continue
                    else:
                        break
        
        # Если ни один endpoint не сработал
        print(f"   ⚠️  Не удалось получить данные для маркета {topic_id} (пробовал оба endpoint-а)")
        return None
    
    def get_order_book(
        self, 
        symbol: str, 
        question_id: str, 
        chain_id: str = "56",
        symbol_types: str = "0",
        retry: int = 3
    ) -> Optional[Dict]:
        """
        Получает данные стакана для конкретного исхода
        
        Args:
            symbol: ID исхода (yesPos или noPos)
            question_id: ID вопроса маркета
            chain_id: ID блокчейна (56 для BSC)
            symbol_types: тип символа (обычно "0")
            retry: количество попыток при ошибке
            
        Returns:
            Словарь с данными стакана или None в случае ошибки
        """
        params = {
            'symbol': symbol,
            'chainId': chain_id,
            'question_id': question_id,
            'symbol_types': symbol_types
        }
        
        # Получаем прокси для этого запроса
        proxies = self.get_next_proxy()
        
        for attempt in range(retry):
            try:
                response = requests.get(
                    self.order_book_url,
                    headers=self.headers,
                    params=params,
                    proxies=proxies,
                    timeout=30
                )
                response.raise_for_status()
                data = response.json()
                
                if data.get('errno') == 0:
                    result = data.get('result')
                    return result if result is not None else {}
                else:
                    return None
                    
            except requests.exceptions.HTTPError as e:
                if response.status_code == 429:  # Rate limit
                    wait_time = min(2 ** attempt, 8)
                    time.sleep(wait_time)
                    continue
                else:
                    return None
                    
            except requests.exceptions.RequestException as e:
                if attempt < retry - 1:
                    time.sleep(0.3)
                    continue
                else:
                    return None
        
        return None
    
    def parse_order_book_data(self, order_book: Dict) -> Dict:
        """
        Парсит и обрабатывает данные стакана
        
        Args:
            order_book: сырые данные стакана из API
            
        Returns:
            Обработанные данные стакана
        """
        asks = order_book.get('asks', [])
        bids = order_book.get('bids', [])
        
        # Преобразуем строки в числа и считаем суммы
        asks_processed = []
        total_ask_volume = 0
        for ask in asks:
            try:
                # Проверяем что значения не пустые
                if not ask[0] or not ask[1] or ask[0] == '' or ask[1] == '':
                    continue
                    
                price = float(ask[0])
                volume = float(ask[1])
                
                # Проверяем что значения валидные
                if price <= 0 or volume <= 0:
                    continue
                    
                total_ask_volume += volume
                asks_processed.append({
                    'price': price,
                    'volume': volume
                })
            except (ValueError, TypeError, IndexError) as e:
                # Пропускаем невалидные ордера
                continue
        
        bids_processed = []
        total_bid_volume = 0
        for bid in bids:
            try:
                # Проверяем что значения не пустые
                if not bid[0] or not bid[1] or bid[0] == '' or bid[1] == '':
                    continue
                    
                price = float(bid[0])
                volume = float(bid[1])
                
                # Проверяем что значения валидные
                if price <= 0 or volume <= 0:
                    continue
                    
                total_bid_volume += volume
                bids_processed.append({
                    'price': price,
                    'volume': volume
                })
            except (ValueError, TypeError, IndexError) as e:
                # Пропускаем невалидные ордера
                continue
        
        # Находим лучшие цены
        best_ask = min([a['price'] for a in asks_processed]) if asks_processed else None
        best_bid = max([b['price'] for b in bids_processed]) if bids_processed else None
        
        # Спред
        spread = (best_ask - best_bid) if (best_ask and best_bid) else None
        spread_percent = (spread / best_bid * 100) if (spread and best_bid and best_bid > 0) else None
        
        # Безопасная конвертация last_price
        last_price = 0
        try:
            last_price_raw = order_book.get('last_price', 0)
            if last_price_raw and last_price_raw != '':
                last_price = float(last_price_raw)
        except (ValueError, TypeError):
            last_price = 0
        
        return {
            'last_price': last_price,
            'timestamp': order_book.get('ts'),
            'asks': asks_processed,
            'bids': bids_processed,
            'total_ask_volume': total_ask_volume,
            'total_bid_volume': total_bid_volume,
            'total_volume': total_ask_volume + total_bid_volume,
            'ask_orders_count': len(asks_processed),
            'bid_orders_count': len(bids_processed),
            'total_orders_count': len(asks_processed) + len(bids_processed),
            'best_ask': best_ask,
            'best_bid': best_bid,
            'spread': spread,
            'spread_percent': spread_percent
        }
    
    def _process_single_outcome(self, outcome_info: Dict, idx: int, print_lock: threading.Lock) -> Optional[Dict]:
        """
        Обрабатывает один исход маркета (получает и парсит стакан)
        Thread-safe метод для параллельной обработки исходов
        
        Args:
            outcome_info: информация об исходе (title, question_id, symbol, etc)
            idx: номер исхода для вывода
            print_lock: Lock для синхронизации вывода в консоль
            
        Returns:
            Данные исхода со стаканом или None
        """
        outcome_title = outcome_info['title']
        question_id = outcome_info['question_id']
        symbol = outcome_info['symbol']  # yes_pos или no_pos
        
        with print_lock:
            print(f"   {idx}. {outcome_title}...", end='', flush=True)
        
        order_book_parsed = None
        
        # Пытаемся получить стакан с двумя попытками
        for attempt in range(2):
            try:
                order_book_raw = self.get_order_book(symbol, question_id)
                
                if order_book_raw:
                    order_book_parsed = self.parse_order_book_data(order_book_raw)
                    break  # Успешно
            except Exception as e:
                if attempt == 0:
                    with print_lock:
                        print(f" ↻", end='', flush=True)
                    time.sleep(0.3)
                else:
                    with print_lock:
                        print(f" ✗ (ошибка: {str(e)[:50]})")
                    return None
        
        if order_book_parsed:
            with print_lock:
                print(f" ✓ ({order_book_parsed['total_orders_count']} ордеров)", flush=True)
            
            return {
                'outcome_title': outcome_title,
                'outcome_topic_id': outcome_info.get('topic_id'),
                'question_id': question_id,
                'yes_pos': outcome_info.get('yes_pos'),
                'no_pos': outcome_info.get('no_pos'),
                'order_book': order_book_parsed
            }
        
        return None
    
    def get_market_order_books(self, topic_id: int) -> Optional[Dict]:
        """
        Получает стаканы для всех исходов конкретного маркета
        Использует параллельную обработку исходов для ускорения
        
        Args:
            topic_id: ID маркета
            
        Returns:
            Словарь с данными маркета и его стаканов
        """
        print(f"\n📊 Обрабатываю маркет {topic_id}...")
        
        try:
            # Получаем детали маркета с двумя попытками
            market_data = None
            for attempt in range(2):
                market_data = self.get_market_details(topic_id)
                if market_data:
                    break
                elif attempt == 0:
                    print(f"   ⚠️  Не удалось получить данные, повторяю...")
                    time.sleep(1)
                else:
                    print(f"❌ Не удалось получить данные маркета {topic_id} после 2 попыток")
                    return None
            
            if not market_data:
                print(f"❌ Не удалось получить данные маркета {topic_id}")
                return None
            
            title = market_data.get('title', 'Unknown')
            print(f"📝 {title}")
            
            # Подготавливаем список всех исходов для обработки
            outcomes_to_process = []
            
            # Проверяем, категориальный это маркет или бинарный
            child_list = market_data.get('childList')
            
            if child_list and len(child_list) > 0:
                # Категориальный маркет - несколько вариантов
                print(f"   📂 Категориальный маркет ({len(child_list)} исходов)")
                
                for idx, child in enumerate(child_list, 1):
                    outcome_title = child.get('title', 'Unknown')
                    question_id = child.get('questionId')
                    yes_pos = child.get('yesPos')
                    no_pos = child.get('noPos')
                    
                    if not question_id or not yes_pos:
                        print(f"   ⚠️  {idx}. {outcome_title}: нет данных для запроса стакана")
                        continue
                    
                    outcomes_to_process.append({
                        'title': outcome_title,
                        'question_id': question_id,
                        'symbol': yes_pos,
                        'yes_pos': yes_pos,
                        'no_pos': no_pos,
                        'topic_id': child.get('topicId'),
                        'idx': idx
                    })
            else:
                # Бинарный маркет (Yes/No)
                print(f"   🔀 Бинарный маркет")
                question_id = market_data.get('questionId')
                yes_pos = market_data.get('yesPos')
                no_pos = market_data.get('noPos')
                
                if question_id and yes_pos:
                    outcomes_to_process.append({
                        'title': 'YES',
                        'question_id': question_id,
                        'symbol': yes_pos,
                        'yes_pos': yes_pos,
                        'no_pos': no_pos,
                        'topic_id': None,
                        'idx': 1
                    })
                    
                    if no_pos:
                        outcomes_to_process.append({
                            'title': 'NO',
                            'question_id': question_id,
                            'symbol': no_pos,
                            'yes_pos': yes_pos,
                            'no_pos': no_pos,
                            'topic_id': None,
                            'idx': 2
                        })
                else:
                    print(f"   ⚠️  Нет данных для запроса стаканов")
            
            if not outcomes_to_process:
                print(f"❌ Нет исходов для обработки в маркете {topic_id}")
                return None
            
            # Определяем оптимальное количество потоков
            # min(количество исходов, количество прокси или 1, максимум 5)
            num_proxies = len(self.proxies_list) if self.proxies_list else 1
            max_workers = min(len(outcomes_to_process), num_proxies, 5)
            
            # Lock для синхронизации вывода в консоль
            print_lock = threading.Lock()
            
            outcomes_data = []
            
            if max_workers > 1:
                # ПАРАЛЛЕЛЬНАЯ ОБРАБОТКА
                with ThreadPoolExecutor(max_workers=max_workers) as executor:
                    # Запускаем все задачи
                    future_to_outcome = {
                        executor.submit(self._process_single_outcome, outcome_info, outcome_info['idx'], print_lock): outcome_info
                        for outcome_info in outcomes_to_process
                    }
                    
                    # Собираем результаты
                    for future in as_completed(future_to_outcome):
                        try:
                            result = future.result()
                            if result:
                                outcomes_data.append(result)
                        except Exception as e:
                            outcome_info = future_to_outcome[future]
                            with print_lock:
                                print(f"   ❌ Ошибка при обработке исхода {outcome_info['title']}: {str(e)[:50]}")
            else:
                # ПОСЛЕДОВАТЕЛЬНАЯ ОБРАБОТКА (для обратной совместимости)
                for outcome_info in outcomes_to_process:
                    result = self._process_single_outcome(outcome_info, outcome_info['idx'], print_lock)
                    if result:
                        outcomes_data.append(result)
            
            if not outcomes_data:
                print(f"❌ Не удалось получить ни одного стакана для маркета {topic_id}")
                return None
            
            return {
                'market_id': topic_id,
                'title': title,
                'type': 'categorical' if child_list else 'binary',
                'outcomes_count': len(outcomes_data),
                'outcomes': outcomes_data,
                'url': f"https://app.opinion.trade/event/{topic_id}"
            }
            
        except Exception as e:
            print(f"❌ Критическая ошибка при обработке маркета {topic_id}: {str(e)}")
            return None
    
    def get_all_markets_order_books(self, topic_ids: List[int], max_workers: int = 1) -> List[Dict]:
        """
        Получает стаканы для списка маркетов
        
        Args:
            topic_ids: список ID маркетов
            max_workers: количество параллельных потоков (1 = последовательно)
            
        Returns:
            Список данных стаканов для всех маркетов
        """
        print(f"🚀 Начинаю сбор стаканов для {len(topic_ids)} маркетов...")
        if max_workers > 1:
            print(f"⚡ Режим: многопоточный ({max_workers} потоков)")
        if self.proxies_list:
            print(f"🔒 Прокси: {len(self.proxies_list)} шт.")
        print()
        
        start_time = time.time()
        
        all_order_books = []
        successful = 0
        failed = 0
        
        if max_workers > 1:
            # МНОГОПОТОЧНЫЙ РЕЖИМ
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                # Запускаем все задачи
                future_to_id = {
                    executor.submit(self.get_market_order_books, topic_id): (idx + 1, topic_id) 
                    for idx, topic_id in enumerate(topic_ids)
                }
                
                # Обрабатываем результаты по мере готовности
                for future in as_completed(future_to_id):
                    idx, topic_id = future_to_id[future]
                    try:
                        market_order_books = future.result()
                        if market_order_books:
                            all_order_books.append(market_order_books)
                            successful += 1
                        else:
                            failed += 1
                    except Exception as e:
                        print(f"❌ Ошибка при обработке маркета {topic_id}: {e}")
                        failed += 1
                    
                    # Периодически выводим прогресс
                    completed = successful + failed
                    if completed % 10 == 0 or completed == len(topic_ids):
                        progress_pct = (completed / len(topic_ids)) * 100
                        print(f"📊 Прогресс: {completed}/{len(topic_ids)} ({progress_pct:.1f}%) | ✅ {successful} | ❌ {failed}")
        else:
            # ПОСЛЕДОВАТЕЛЬНЫЙ РЕЖИМ (для обратной совместимости)
            for idx, topic_id in enumerate(topic_ids, 1):
                print(f"\n[{idx}/{len(topic_ids)}]", end=' ')
                
                market_order_books = self.get_market_order_books(topic_id)
                
                if market_order_books:
                    all_order_books.append(market_order_books)
                    successful += 1
                else:
                    failed += 1
                
                # Задержка между маркетами для избежания rate limit (только без прокси)
                if idx < len(topic_ids) and not self.proxies_list:
                    time.sleep(0.5)
        
        elapsed = time.time() - start_time
        
        print(f"\n\n{'='*60}")
        print(f"✅ Сбор завершён!")
        print(f"📊 Успешно: {successful}/{len(topic_ids)} маркетов")
        if failed > 0:
            print(f"❌ Ошибок: {failed}")
        print(f"⏱️  Время: {elapsed:.1f} сек ({elapsed/60:.1f} мин)")
        print(f"{'='*60}")
        
        return all_order_books
    
    def create_snapshot(self, topic_ids: List[int]) -> Dict:
        """
        Создаёт полный снимок стаканов для указанных маркетов
        
        Args:
            topic_ids: список ID маркетов
            
        Returns:
            Словарь с данными снимка
        """
        order_books = self.get_all_markets_order_books(topic_ids)
        
        if not order_books:
            return None
        
        # Подсчитываем статистику
        total_outcomes = sum(m['outcomes_count'] for m in order_books)
        total_orders = sum(
            sum(o['order_book']['total_orders_count'] for o in m['outcomes'])
            for m in order_books
        )
        total_volume = sum(
            sum(o['order_book']['total_volume'] for o in m['outcomes'])
            for m in order_books
        )
        
        snapshot = {
            'timestamp': datetime.utcnow().isoformat(),
            'source': 'order_book_collector',
            'total_markets': len(order_books),
            'total_outcomes': total_outcomes,
            'total_orders': total_orders,
            'total_volume': total_volume,
            'markets': order_books
        }
        
        return snapshot
    
    def save_snapshot(self, snapshot: Dict, filename: str = None) -> str:
        """
        Сохраняет снимок стаканов в JSON файл
        
        Args:
            snapshot: данные снимка
            filename: имя файла (опционально)
            
        Returns:
            Имя сохранённого файла
        """
        if not snapshot:
            return None
        
        if filename is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"order_books_{timestamp}.json"
        
        with open(filename, 'w', encoding='utf-8') as f:
            json.dump(snapshot, f, indent=2, ensure_ascii=False)
        
        print(f"\n💾 Снимок стаканов сохранён: {filename}")
        return filename


def main():
    """Основная функция для тестирования"""
    print("="*60)
    print("📊 Opinion.trade Order Books Collector")
    print("="*60)
    print()
    
    # Пример использования - собираем стаканы для нескольких маркетов
    # В реальном использовании topic_ids будут передаваться из основной программы
    
    collector = OrderBookCollector()
    
    # Тестовый маркет
    test_topic_id = 107  # "Who will Trump nominate as Fed Chair?"
    
    print("🧪 Тестовый режим - проверяю один маркет")
    print(f"Topic ID: {test_topic_id}\n")
    
    result = collector.get_market_order_books(test_topic_id)
    
    if result:
        print("\n✅ Тест пройден успешно!")
        print(f"📊 Получено исходов: {result['outcomes_count']}")
        
        # Сохраняем результат
        snapshot = collector.create_snapshot([test_topic_id])
        if snapshot:
            filename = collector.save_snapshot(snapshot)
            print(f"\n💡 Файл сохранён: {filename}")
    else:
        print("\n❌ Тест не пройден")


if __name__ == "__main__":
    main()
