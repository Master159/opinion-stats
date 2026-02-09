#!/usr/bin/env python3
"""
Скрипт для сбора данных с Opinion.trade через публичный API
БЕЗ API ключа - использует тот же endpoint, что и сайт
"""

import requests
import json
from datetime import datetime
from typing import List, Dict, Optional
import time


class OpinionPublicAPI:
    """Класс для работы с публичным API Opinion.trade"""
    
    def __init__(self):
        self.base_url = "https://proxy.opinion.trade:8443/api/bsc/api/v2/topic"
        self.headers = {
            'accept': 'application/json',
            'accept-encoding': 'gzip, deflate, br',
            'accept-language': 'en-US,en;q=0.9',
            'origin': 'https://app.opinion.trade',
            'referer': 'https://app.opinion.trade/',
            'sec-ch-ua': '"Not(A:Brand";v="8", "Chromium";v="144"',
            'sec-ch-ua-mobile': '?0',
            'sec-ch-ua-platform': '"Windows"',
            'sec-fetch-dest': 'empty',
            'sec-fetch-mode': 'cors',
            'sec-fetch-site': 'same-site',
            'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/144.0.0.0 Safari/537.36'
        }
        # Базовые параметры запроса
        self.base_params = {
            'labelId': '',
            'keywords': '',
            'sortBy': '5',  # Сортировка по volume24h
            'chainId': '56',  # BNB Chain
            'limit': '100',  # Максимум за раз
            'status': '2',  # Активные маркеты
            'isShow': '1',
            'topicType': '2',
            'indicatorType': '0',
            'excludePin': '1'
        }
    
    def get_markets_page(self, page: int = 1, retry: int = 3) -> Optional[Dict]:
        """
        Получает одну страницу маркетов с повторными попытками
        
        Args:
            page: номер страницы (начиная с 1)
            retry: количество попыток при ошибке
            
        Returns:
            Словарь с данными или None в случае ошибки
        """
        params = self.base_params.copy()
        params['page'] = str(page)
        
        for attempt in range(retry):
            try:
                response = requests.get(
                    self.base_url,
                    headers=self.headers,
                    params=params,
                    timeout=30
                )
                response.raise_for_status()
                data = response.json()
                
                if data.get('errno') == 0:
                    result = data.get('result')
                    return result if result is not None else {}
                else:
                    print(f"⚠️  API вернул ошибку: {data.get('errmsg')}")
                    return None
                    
            except requests.exceptions.HTTPError as e:
                if response.status_code == 429:  # Rate limit
                    wait_time = 2 ** attempt  # Экспоненциальная задержка
                    print(f"⏳ Rate limit, жду {wait_time} сек...")
                    time.sleep(wait_time)
                    continue
                else:
                    print(f"❌ HTTP ошибка {response.status_code} на странице {page}")
                    return None
                    
            except requests.exceptions.RequestException as e:
                if attempt < retry - 1:
                    print(f"⚠️  Попытка {attempt + 1}/{retry} не удалась, повторяю...")
                    time.sleep(1)
                    continue
                else:
                    print(f"❌ Ошибка запроса страницы {page}: {e}")
                    return None
        
        return None
    
    def get_pinned_market(self, retry: int = 3) -> Optional[Dict]:
        """
        Получает закрепленный маркет
        
        Args:
            retry: количество попыток при ошибке
            
        Returns:
            Словарь с данными закрепленного маркета или None
        """
        pin_url = "https://proxy.opinion.trade:8443/api/bsc/api/v2/topic/pin"
        
        for attempt in range(retry):
            try:
                response = requests.get(
                    pin_url,
                    headers=self.headers,
                    timeout=30
                )
                response.raise_for_status()
                data = response.json()
                
                if data.get('errno') == 0:
                    result = data.get('result')
                    if result is None:
                        return None
                    pinned_list = result.get('list', [])
                    if pinned_list:
                        return pinned_list[0]  # Возвращаем первый (обычно один)
                    return None
                else:
                    print(f"⚠️  API вернул ошибку при получении pinned: {data.get('errmsg')}")
                    return None
                    
            except requests.exceptions.RequestException as e:
                if attempt < retry - 1:
                    print(f"⚠️  Попытка {attempt + 1}/{retry} получить pinned не удалась, повторяю...")
                    time.sleep(1)
                    continue
                else:
                    print(f"⚠️  Не удалось получить закрепленный маркет: {e}")
                    return None
        
        return None
    
    def get_all_markets(self) -> List[Dict]:
        """
        Получает все маркеты со всех страниц, включая закрепленный
        
        Returns:
            Список всех маркетов
        """
        print("🚀 Начинаю сбор данных с Opinion.trade...\n")
        
        # Сначала получаем закрепленный маркет
        print("📌 Получаю закрепленный маркет...")
        pinned_market = self.get_pinned_market()
        
        if pinned_market:
            print(f"✅ Закрепленный маркет: {pinned_market.get('title', 'Unknown')[:50]}...\n")
            all_markets = [pinned_market]
        else:
            print("⚠️  Закрепленный маркет не найден\n")
            all_markets = []
        
        # Затем получаем первую страницу обычных маркетов
        first_page = self.get_markets_page(page=1)
        
        if not first_page:
            print("❌ Не удалось получить данные")
            return all_markets  # Возвращаем хотя бы pinned если есть
        
        regular_markets = first_page.get('list', [])
        all_markets.extend(regular_markets)
        
        total = first_page.get('total', 0)
        limit = int(self.base_params['limit'])
        
        # Реальное количество маркетов на первой странице
        actual_page_size = len(regular_markets)
        
        print(f"📊 Всего обычных маркетов по API: {total}")
        print(f"📄 Запрошенный limit: {limit}")
        print(f"📦 Получено на странице 1: {actual_page_size} маркетов")
        
        # Рассчитываем количество страниц по реальному размеру
        if actual_page_size > 0:
            estimated_pages = (total + actual_page_size - 1) // actual_page_size
        else:
            estimated_pages = 1
        
        print(f"📄 Ожидаемое количество страниц: {estimated_pages}\n")
        
        # Загружаем остальные страницы
        page = 2
        collected_regular = len(regular_markets)
        
        while collected_regular < total:
            print(f"📥 Загружаю страницу {page}... (собрано {collected_regular}/{total})", end='\r')
            
            page_data = self.get_markets_page(page)
            
            if not page_data:
                print(f"\n⚠️  Не удалось загрузить страницу {page}, останавливаюсь")
                break
            
            markets = page_data.get('list', [])
            
            if not markets:
                # Пустая страница - значит закончились данные
                print(f"\n✓ Страница {page} пустая, все данные получены")
                break
            
            all_markets.extend(markets)
            collected_regular += len(markets)
            page += 1
            
            time.sleep(0.3)  # Небольшая задержка между запросами
            
            # Защита от бесконечного цикла
            if page > 50:
                print(f"\n⚠️  Достигнут лимит страниц (50), останавливаюсь")
                break
        
        pinned_count = 1 if pinned_market else 0
        total_with_pinned = total + pinned_count
        
        print(f"\n✅ Загружено {len(all_markets)} маркетов")
        print(f"   📌 Закрепленных: {pinned_count}")
        print(f"   📊 Обычных: {collected_regular}")
        
        if len(all_markets) < total_with_pinned:
            print(f"⚠️  Внимание: собрано меньше маркетов чем ожидалось ({len(all_markets)}/{total_with_pinned})!")
        
        return all_markets
    
    def parse_market(self, market: Dict) -> Dict:
        """
        Парсит данные одного маркета
        
        Args:
            market: данные маркета из API
            
        Returns:
            Обработанные данные маркета
        """
        market_id = market.get('topicId')
        title = market.get('title', 'Unknown')
        total_volume = float(market.get('volume', 0))
        volume_24h = float(market.get('volume24h', 0))
        volume_7d = float(market.get('volume7d', 0))
        
        # Проверяем, есть ли childList (категориальный маркет)
        child_list = market.get('childList')
        
        outcomes = []
        bonus_count = 0  # Счётчик исходов с бонусами
        
        if child_list and len(child_list) > 0:
            # Категориальный маркет - несколько вариантов
            for child in child_list:
                # Проверяем наличие бонуса через incentiveFactor
                has_bonus = 'incentiveFactor' in child and child.get('incentiveFactor') is not None
                if has_bonus:
                    bonus_count += 1
                
                outcome = {
                    'option': child.get('title', 'Unknown'),
                    'volume': float(child.get('volume', 0)),
                    'volume_24h': float(child.get('volume24h', 0)),
                    'volume_7d': float(child.get('volume7d', 0)),
                    'yes_price': float(child.get('yesMarketPrice', 0)) if child.get('yesMarketPrice') else 0,
                    'topic_id': child.get('topicId'),
                    'has_bonus': has_bonus,  # Новое поле!
                    'question_id': child.get('questionId')  # Для идентификации
                }
                outcomes.append(outcome)
        else:
            # Бинарный маркет (Yes/No)
            yes_price = float(market.get('yesMarketPrice', 0)) if market.get('yesMarketPrice') else 0
            no_price = float(market.get('noMarketPrice', 0)) if market.get('noMarketPrice') else 0
            
            # Проверяем бонус на уровне маркета (для бинарных)
            has_bonus = 'incentiveFactor' in market and market.get('incentiveFactor') is not None
            if has_bonus:
                bonus_count = 2  # Оба исхода имеют бонус
            
            # Объём делим примерно пополам (точных данных по отдельным вариантам нет)
            outcomes = [
                {
                    'option': 'Yes',
                    'volume': total_volume / 2,
                    'volume_24h': volume_24h / 2,
                    'volume_7d': volume_7d / 2,
                    'yes_price': yes_price,
                    'topic_id': None,
                    'has_bonus': has_bonus,
                    'question_id': None
                },
                {
                    'option': 'No',
                    'volume': total_volume / 2,
                    'volume_24h': volume_24h / 2,
                    'volume_7d': volume_7d / 2,
                    'yes_price': no_price,
                    'topic_id': None,
                    'has_bonus': has_bonus,
                    'question_id': None
                }
            ]
        
        # Определяем тип бонуса для маркета целиком
        total_outcomes = len(outcomes)
        if bonus_count == 0:
            bonus_type = 'none'
        elif bonus_count == total_outcomes:
            bonus_type = 'all'  # Все исходы с бонусами → зелёный
        else:
            bonus_type = 'some'  # Некоторые исходы с бонусами → жёлтый
        
        return {
            'market_id': market_id,
            'title': title,
            'type': 'categorical' if child_list else 'binary',
            'total_volume': total_volume,
            'volume_24h': volume_24h,
            'volume_7d': volume_7d,
            'outcomes': outcomes,
            'labels': market.get('labelName', []),
            'url': f"https://app.opinion.trade/event/{market_id}",
            'bonus_type': bonus_type,  # Новое поле!
            'bonus_outcomes_count': bonus_count  # Количество бонусных исходов
        }
    
    def create_snapshot(self) -> Dict:
        """
        Создаёт полный снимок всех маркетов
        
        Returns:
            Словарь с данными снимка
        """
        start_time = time.time()
        
        # Получаем все маркеты
        raw_markets = self.get_all_markets()
        
        if not raw_markets:
            return None
        
        print("\n🔄 Обрабатываю данные...")
        
        # Парсим каждый маркет
        markets = []
        for market in raw_markets:
            parsed = self.parse_market(market)
            markets.append(parsed)
        
        # Подсчитываем общие показатели
        total_volume = sum(m['total_volume'] for m in markets)
        total_volume_24h = sum(m['volume_24h'] for m in markets)
        total_volume_7d = sum(m['volume_7d'] for m in markets)
        
        snapshot = {
            'timestamp': datetime.utcnow().isoformat(),
            'source': 'opinion_public_api',
            'collection_time_seconds': round(time.time() - start_time, 2),
            'total_markets': len(markets),
            'total_volume_all_markets': total_volume,
            'total_volume_24h_all_markets': total_volume_24h,
            'total_volume_7d_all_markets': total_volume_7d,
            'markets': markets
        }
        
        print("\n✅ Снимок создан успешно!")
        print(f"📊 Маркетов: {len(markets)}")
        print(f"💰 Общий объём: ${total_volume:,.2f}")
        print(f"📈 Объём 24ч: ${total_volume_24h:,.2f}")
        print(f"📊 Объём 7д: ${total_volume_7d:,.2f}")
        print(f"⏱️  Время сбора: {snapshot['collection_time_seconds']} сек")
        
        return snapshot
    
    def save_snapshot(self, snapshot: Dict, filename: str = None) -> str:
        """Сохраняет снимок в JSON файл"""
        if not snapshot:
            return None
        
        if filename is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"opinion_snapshot_{timestamp}.json"
        
        with open(filename, 'w', encoding='utf-8') as f:
            json.dump(snapshot, f, indent=2, ensure_ascii=False)
        
        print(f"\n💾 Снимок сохранён: {filename}")
        return filename


def main():
    """Основная функция"""
    print("="*80)
    print("🚀 Opinion.trade Volume Snapshot")
    print("="*80)
    print("✨ БЕЗ API КЛЮЧА - использует публичный endpoint")
    print("="*80)
    print()
    
    # Создаём коллектор
    collector = OpinionPublicAPI()
    
    # Собираем данные
    snapshot = collector.create_snapshot()
    
    if not snapshot:
        print("\n❌ Не удалось собрать данные")
        return
    
    # Сохраняем
    filename = collector.save_snapshot(snapshot)
    
    print(f"\n✨ Готово! Данные в файле: {filename}")
    print(f"💡 Для экспорта в Excel: python export_to_xlsx.py {filename}\n")


if __name__ == "__main__":
    main()
