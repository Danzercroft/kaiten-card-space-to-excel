#!/usr/bin/env python3
"""
Скрипт для экспорта всех карточек (включая архивные) из Kaiten space в Excel
"""

import requests
import pandas as pd
from datetime import datetime
import os
from typing import List, Dict
import sys
from openpyxl.utils import get_column_letter


class KaitenExporter:
    def __init__(self, api_token: str, base_url: str = "https://your-domain.kaiten.ru"):
        """
        Инициализация экспортера Kaiten
        
        :param api_token: API токен для доступа к Kaiten
        :param base_url: Базовый URL вашего Kaiten (например, https://company.kaiten.ru)
        """
        self.api_token = api_token
        self.base_url = base_url.rstrip('/')
        self.headers = {
            'Authorization': f'Bearer {api_token}',
            'Content-Type': 'application/json',
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        }
    
    def get_cards_from_space(self, space_id: int, include_archived: bool = True) -> List[Dict]:
        """
        Получает все карточки из указанного space
        
        :param space_id: ID пространства
        :param include_archived: Включать ли архивные карточки
        :return: Список карточек
        """
        all_cards = []
        offset = 0
        limit = 50  # Kaiten API обычно поддерживает пагинацию
        
        print(f"Получение карточек из space {space_id}...")
        
        while True:
            # Запрос карточек с пагинацией
            url = f"{self.base_url}/api/latest/cards"
            params = {
                'space_id': space_id,
                'limit': limit,
                'offset': offset,
            }

            try:
                response = requests.get(url, headers=self.headers, params=params, timeout=60)
                response.raise_for_status()
                data = response.json()
                
                # Kaiten может возвращать данные в разных форматах
                cards = data if isinstance(data, list) else data.get('cards', [])
                
                if not cards:
                    break
                
                # Фильтруем или добавляем все карточки
                for card in cards:
                    if include_archived or not card.get('archived', False):
                        all_cards.append(card)
                
                print(f"  Получено {len(all_cards)} карточек...")
                
                # Если карточек меньше чем limit, значит это последняя страница
                if len(cards) < limit:
                    break
                    
                offset += limit
                
            except requests.exceptions.RequestException as e:
                print(f"Ошибка при получении карточек: {e}")
                if hasattr(e.response, 'text'):
                    print(f"Ответ сервера: {e.response.text}")
                break
        
        # Дополнительно получаем архивные карточки, если API требует отдельный запрос
        if include_archived:
            archived_cards = self._get_archived_cards(space_id)
            # Добавляем только те карточки, которых еще нет
            existing_ids = {card.get('id') for card in all_cards}
            for card in archived_cards:
                if card.get('id') not in existing_ids:
                    all_cards.append(card)
        
        print(f"Всего получено {len(all_cards)} карточек")
        return all_cards
    
    def _get_archived_cards(self, space_id: int) -> List[Dict]:
        """
        Получает архивные карточки (если API требует отдельный запрос)
        
        :param space_id: ID пространства
        :return: Список архивных карточек
        """
        archived_cards = []
        offset = 0
        limit = 100
        
        print("Получение архивных карточек...")
        
        while True:
            url = f"{self.base_url}/api/latest/cards"
            params = {
                'space_id': space_id,
                'limit': limit,
                'offset': offset,
                'archived': 'true'  # или 1, зависит от API
            }
            
            try:
                response = requests.get(url, headers=self.headers, params=params, timeout=60)
                response.raise_for_status()
                data = response.json()
                
                cards = data if isinstance(data, list) else data.get('cards', [])
                
                if not cards:
                    break
                
                archived_cards.extend(cards)
                print(f"  Получено {len(archived_cards)} архивных карточек...")
                
                if len(cards) < limit:
                    break
                    
                offset += limit
                
            except requests.exceptions.RequestException as e:
                # Если endpoint не поддерживает параметр archived, просто возвращаем пустой список
                print(f"  Архивные карточки не получены (возможно, уже включены в основной запрос)")
                break
        
        return archived_cards
    
    def flatten_card_data(self, cards: List[Dict]) -> List[Dict]:
        """
        Преобразует вложенные структуры карточек в плоский формат для Excel
        
        :param cards: Список карточек
        :return: Список плоских словарей
        """
        flattened_cards = []
        
        for card in cards:
            flat_card = {
                'id': card.get('id'),
                'title': card.get('title'),
                'description': card.get('description'),
                'state': card.get('state', {}).get('name') if isinstance(card.get('state'), dict) else card.get('state'),
                'board': card.get('board', {}).get('name') if isinstance(card.get('board'), dict) else card.get('board'),
                'column': card.get('column', {}).get('name') if isinstance(card.get('column'), dict) else card.get('column'),
                'lane': card.get('lane', {}).get('name') if isinstance(card.get('lane'), dict) else card.get('lane'),
                'type': card.get('type', {}).get('name') if isinstance(card.get('type'), dict) else card.get('type'),
                'size': card.get('size'),
                'priority': card.get('priority'),
                'archived': card.get('archived', False),
                'created': card.get('created'),
                'updated': card.get('updated'),
                'due_date': card.get('due_date'),
                'owner': self._get_user_name(card.get('owner')),
                'responsible': self._get_user_name(card.get('responsible')),
                'created_by': self._get_user_name(card.get('created_by')),
                'time_spent_sum': card.get('time_spent_sum'),
                'blocked': card.get('blocked', False),
                'block_reason': card.get('block_reason'),
            }
            
            # Добавляем теги
            tags = card.get('tags', [])
            if tags:
                flat_card['tags'] = ', '.join([tag.get('name', str(tag)) if isinstance(tag, dict) else str(tag) for tag in tags])
            else:
                flat_card['tags'] = ''
            
            # Добавляем исполнителей
            members = card.get('members', [])
            if members:
                flat_card['members'] = ', '.join([self._get_user_name(member) for member in members])
            else:
                flat_card['members'] = ''
            
            # Маппинг ID кастомных полей на их имена
            custom_fields_mapping = {
                'id_392927': 'Inc: Длительность',
                'id_475941': 'Inc: Тип',
            }
            
            # Добавляем кастомные поля из properties
            properties = card.get('properties', {})
            if isinstance(properties, dict):
                for prop_key, prop_value in properties.items():
                    # Получаем читаемое имя поля или используем ключ
                    field_name = custom_fields_mapping.get(prop_key, prop_key)
                    
                    # Обработка значений
                    if isinstance(prop_value, dict):
                        # Если значение - словарь, пробуем извлечь имя или значение
                        field_value = prop_value.get('name') or prop_value.get('value') or str(prop_value)
                    elif isinstance(prop_value, list):
                        # Если список, объединяем элементы
                        field_value = ', '.join([
                            item.get('name') if isinstance(item, dict) else str(item) 
                            for item in prop_value
                        ])
                    elif prop_value is None:
                        field_value = ''
                    else:
                        field_value = prop_value
                    
                    flat_card[field_name] = field_value
            
            # Добавляем кастомные поля из custom_fields (если они есть)
            custom_fields = card.get('custom_fields', [])
            for field in custom_fields:
                if isinstance(field, dict):
                    field_name = field.get('name')
                    if not field_name:
                        continue
                        
                    field_value = field.get('value')
                    
                    # Обработка сложных значений
                    if isinstance(field_value, dict):
                        field_value = field_value.get('name') or field_value.get('value') or str(field_value)
                    elif field_value is None:
                        field_value = ''
                        
                    # Используем имя поля как есть
                    if field_name not in flat_card:
                        flat_card[field_name] = field_value
            
            # Добавляем ссылку на карточку
            flat_card['url'] = f"{self.base_url}/space/{card.get('space_id', '')}/card/{card.get('id', '')}"
            
            flattened_cards.append(flat_card)
        
        return flattened_cards
    
    def _get_user_name(self, user_data) -> str:
        """
        Извлекает имя пользователя из различных форматов данных
        
        :param user_data: Данные пользователя
        :return: Имя пользователя или пустая строка
        """
        if not user_data:
            return ''
        
        if isinstance(user_data, dict):
            # Пробуем различные варианты полей имени
            return user_data.get('full_name') or user_data.get('name') or user_data.get('email') or ''
        
        return str(user_data)
    
    def export_to_excel(self, cards: List[Dict], filename: str = None) -> str:
        """
        Экспортирует карточки в Excel файл
        
        :param cards: Список карточек
        :param filename: Имя файла (опционально)
        :return: Путь к созданному файлу
        """
        if not cards:
            print("Нет карточек для экспорта")
            return None
        
        # Преобразуем карточки в плоский формат
        flat_cards = self.flatten_card_data(cards)
        
        # Создаем DataFrame
        df = pd.DataFrame(flat_cards)
        
        # Генерируем имя файла, если не указано
        if not filename:
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            filename = f'kaiten_cards_{timestamp}.xlsx'
        
        # Убеждаемся, что файл имеет расширение .xlsx
        if not filename.endswith('.xlsx'):
            filename += '.xlsx'
        
        # Экспортируем в Excel
        print(f"Экспорт в файл {filename}...")
        
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Cards')
            
            # Автоматически подбираем ширину колонок
            worksheet = writer.sheets['Cards']
            for idx, col in enumerate(df.columns):
                max_length = max(
                    df[col].astype(str).apply(len).max(),
                    len(str(col))
                )
                # Ограничиваем максимальную ширину
                max_length = min(max_length, 50)
                worksheet.column_dimensions[get_column_letter(idx + 1)].width = max_length + 2
        
        print(f"✓ Экспорт завершен: {filename}")
        print(f"  Экспортировано карточек: {len(flat_cards)}")
        
        return filename


def main():
    """
    Основная функция
    """
    # Получаем настройки из переменных окружения или запрашиваем у пользователя
    api_token = os.getenv('KAITEN_API_TOKEN')
    base_url = os.getenv('KAITEN_BASE_URL', 'https://your-domain.kaiten.ru')
    
    if not api_token:
        print("KAITEN_API_TOKEN не найден в переменных окружения")
        api_token = input("Введите API токен Kaiten: ").strip()
        
        if not api_token:
            print("Ошибка: API токен обязателен")
            sys.exit(1)
    
    if base_url == 'https://your-domain.kaiten.ru':
        user_url = input("Введите URL вашего Kaiten (например, https://company.kaiten.ru): ").strip()
        if user_url:
            base_url = user_url
    
    # Запрашиваем ID space
    space_id = os.getenv('KAITEN_SPACE_ID')
    if not space_id:
        space_id_input = input("Введите ID space: ").strip()
        if not space_id_input:
            print("Ошибка: ID space обязателен")
            sys.exit(1)
        space_id = space_id_input
    
    try:
        space_id = int(space_id)
    except ValueError:
        print(f"Ошибка: ID space должен быть числом, получено: {space_id}")
        sys.exit(1)
    
    # Создаем экспортер
    exporter = KaitenExporter(api_token, base_url)
    
    # Получаем карточки
    cards = exporter.get_cards_from_space(space_id, include_archived=True)
    
    if not cards:
        print("Карточки не найдены")
        sys.exit(0)
    
    # Экспортируем в Excel
    filename = exporter.export_to_excel(cards)
    
    if filename:
        print(f"\n✓ Готово! Файл сохранен: {os.path.abspath(filename)}")


if __name__ == '__main__':
    main()
