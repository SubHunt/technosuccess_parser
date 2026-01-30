#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Парсер каталога товаров сайта technosuccess.ru
Поддерживает три режима работы:
1. TEST_MODE_SINGLE_CATEGORY - 5 товаров из одной категории
2. TEST_MODE_ALL_CATEGORIES - по 5 товаров из каждой категории
3. FULL_MODE - весь каталог (закомментировано по умолчанию)
"""

import requests
from bs4 import BeautifulSoup
import time
import os
import re
import json
from urllib.parse import urljoin, urlparse
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
import logging
from datetime import datetime

# Настройка логирования
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('parser.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# ==================== НАСТРОЙКИ ====================
BASE_URL = "https://technosuccess.ru"
DELAY_BETWEEN_REQUESTS = 1  # Задержка в секундах между запросами
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"

# Режимы парсинга
TEST_MODE_SINGLE_CATEGORY = False  # 5 товаров из одной категории
TEST_MODE_ALL_CATEGORIES = True  # По 5 товаров из каждой категории
FULL_MODE = False  # Весь каталог (раскомментируйте когда готовы)

# Лимиты для тестовых режимов
TEST_PRODUCTS_PER_CATEGORY = 5

# Директории
IMAGES_DIR = "images"
OUTPUT_FILE = "technosuccess_catalog.xlsx"
DEBUG_DIR = "debug_pages"  # Для сохранения HTML страниц при отладки


class TechnosuccessParser:
    """Парсер каталога technosuccess.ru"""

    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': USER_AGENT,
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
            'Accept-Encoding': 'gzip, deflate, br',
            'Connection': 'keep-alive',
            'Upgrade-Insecure-Requests': '1',
            'Sec-Fetch-Dest': 'document',
            'Sec-Fetch-Mode': 'navigate',
            'Sec-Fetch-Site': 'none',
            'Sec-Fetch-User': '?1',
        })
        # Дополнительные заголовки для изображений
        self.image_headers = {
            'User-Agent': USER_AGENT,
            'Accept': 'image/webp,image/apng,image/*,*/*;q=0.8',
            'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
            'Referer': BASE_URL,
            'Sec-Fetch-Dest': 'image',
            'Sec-Fetch-Mode': 'no-cors',
            'Sec-Fetch-Site': 'same-origin',
        }

        self.products = []
        self.categories_structure = {}

        # Создаем директории
        for directory in [IMAGES_DIR, DEBUG_DIR]:
            if not os.path.exists(directory):
                os.makedirs(directory)

    def get_page(self, url, retries=3):
        """Получение страницы с обработкой ошибок"""
        for attempt in range(retries):
            try:
                time.sleep(DELAY_BETWEEN_REQUESTS)
                response = self.session.get(url, timeout=30)
                response.raise_for_status()
                response.encoding = 'utf-8'
                return response
            except requests.exceptions.RequestException as e:
                logger.warning(
                    f"Попытка {attempt + 1}/{retries} не удалась для {url}: {e}")
                if attempt < retries - 1:
                    time.sleep(DELAY_BETWEEN_REQUESTS * 2)
                else:
                    logger.error(
                        f"Не удалось загрузить страницу {url} после {retries} попыток")
                    return None

    def get_categories(self):
        """Получение списка категорий и подкатегорий"""
        logger.info("Получение списка категорий...")

        # Список известных категорий для начала (можно расширить)
        categories = {
            # === ЗАКОММЕНТИРОВАНА КАТЕГОРИЯ БЫТОВОЙ ТЕХНИКИ ===
            # 'Бытовая техника': {
            #     'url': urljoin(BASE_URL, '/krupnaya-bytovaya-tehnika/'),
            #     'subcategories': [
            #         {'name': 'Холодильники', 'url': urljoin(
            #             BASE_URL, '/holodilniki/')},
            #         {'name': 'Стиральные машины', 'url': urljoin(
            #             BASE_URL, '/stiralnye-mashiny/')},
            #         {'name': 'Микроволновые печи', 'url': urljoin(
            #             BASE_URL, '/mikrovolnovye-pechi/')},
            #     ]
            # },
            # 'Техника для кухни': {
            #     'url': urljoin(BASE_URL, '/tehnika-dlya-kuhni/'),
            #     'subcategories': [
            #         {'name': 'Блендеры', 'url': urljoin(
            #             BASE_URL, '/blendery/')},
            #         {'name': 'Мультиварки', 'url': urljoin(
            #             BASE_URL, '/multivarki/')},
            #     ]
            # },
            # 'Климатическая техника': {
            #     'url': urljoin(BASE_URL, '/klimaticheskaya-tehnika/'),
            #     'subcategories': [
            #         {'name': 'Вентиляторы', 'url': urljoin(
            #             BASE_URL, '/ventilyatory/')},
            #         {'name': 'Обогреватели', 'url': urljoin(
            #             BASE_URL, '/obogrevateli/')},
            #     ]
            # },

            # === ДОБАВЛЕНА КАТЕГОРИЯ "КОМПЛЕКТУЮЩИЕ ДЛЯ ПК" ===
            'Комплектующие для ПК': {
                'url': urljoin(BASE_URL, '/komplektuyushchie-dlya-pk/'),
                'subcategories': [
                    {'name': 'Процессоры', 'url': urljoin(
                        BASE_URL, '/protsessory/')},
                    {'name': 'Материнские платы', 'url': urljoin(
                        BASE_URL, '/materinskie-platy/')},
                    {'name': 'Оперативная память', 'url': urljoin(
                        BASE_URL, '/operativnaya-pamyat/')},
                    {'name': 'Видеокарты', 'url': urljoin(
                        BASE_URL, '/videokarty/')},
                    {'name': 'Блоки питания', 'url': urljoin(
                        BASE_URL, '/bloki-pitaniya/')},
                    {'name': 'Корпуса', 'url': urljoin(
                        BASE_URL, '/korpusa/')},
                    {'name': 'Системы охлаждения', 'url': urljoin(
                        BASE_URL, '/sistemy-okhlazhdeniya/')},
                    {'name': 'Жесткие диски', 'url': urljoin(
                        BASE_URL, '/zhestkie-diski/')},
                    {'name': 'SSD накопители', 'url': urljoin(
                        BASE_URL, '/ssd-nakopiteli/')},
                ]
            },
        }

        logger.info(f"Подготовлено {len(categories)} основных категорий")
        for cat_name, cat_data in list(categories.items())[:3]:
            logger.info(f"  - {cat_name}: {cat_data['url']}")
            if cat_data.get('subcategories'):
                logger.info(
                    f"    Подкатегорий: {len(cat_data['subcategories'])}")

        return categories

    def get_subcategories(self, category_url):
        """Получение подкатегорий для заданной категории"""
        response = self.get_page(category_url)
        if not response:
            return []

        soup = BeautifulSoup(response.text, 'html.parser')
        subcategories = []

        # Ищем подкатегории на странице категории
        links = soup.find_all('a', href=True)

        for link in links:
            href = link.get('href', '')
            if href.startswith('/') and len(href) > 5:
                subcat_url = urljoin(BASE_URL, href)
                subcat_name = link.get_text(strip=True)

                if subcat_name and subcat_url not in [category_url]:
                    subcategories.append({
                        'name': subcat_name,
                        'url': subcat_url
                    })

        return subcategories

    def get_products_from_category(self, category_url, category_name, subcategory_name=None, limit=None):
        """Получение списка товаров из категории"""
        products = []
        page = 1

        while True:
            # Формируем URL с пагинацией
            if page == 1:
                url = category_url
            else:
                if '/page-' in category_url:
                    url = category_url.replace('/page-1/', f'/page-{page}/')
                else:
                    url = f"{category_url.rstrip('/')}/" if not category_url.endswith(
                        '/') else category_url
                    url = url.replace('.html', '').rstrip(
                        '/') + f'/page-{page}/'

            logger.info(
                f"Парсинг страницы {page} категории '{category_name}' {f'({subcategory_name})' if subcategory_name else ''}")

            response = self.get_page(url)
            if not response:
                if page == 1:
                    logger.error(
                        f"Не удалось загрузить первую страницу категории")
                break

            soup = BeautifulSoup(response.text, 'html.parser')

            # Ищем карточки товаров - пробуем разные селекторы
            product_cards = []

            # Вариант 1: grid-list
            product_cards = soup.find_all('div', class_='ty-grid-list__item')

            # Вариант 2: если не нашли, пробуем другие варианты
            if not product_cards:
                product_cards = soup.find_all('div', class_='ut2-gl__item')

            # Вариант 3: ищем формы с товарами
            if not product_cards:
                product_cards = soup.find_all(
                    'form', class_='cm-disable-empty-files')

            # Вариант 4: ищем по data-ca-product-id
            if not product_cards:
                product_cards = soup.find_all(['div', 'form'], attrs={
                                              'data-ca-product-id': True})

            if not product_cards:
                logger.warning(
                    f"Товары не найдены на странице {page}. Возможно, это последняя страница или структура изменилась.")
                if page == 1:
                    # Попробуем найти хоть какие-то ссылки на товары
                    all_links = soup.find_all('a', href=True)
                    for link in all_links:
                        href = link.get('href', '')
                        if '/' in href and not any(x in href.lower() for x in ['cart', 'compare', 'wishlist', 'login', 'javascript']):
                            text = link.get_text(strip=True)
                            if text and len(text) > 5:
                                logger.debug(
                                    f"Найдена потенциальная ссылка: {text[:50]} -> {href[:100]}")
                break

            logger.info(
                f"Найдено {len(product_cards)} товаров на странице {page}")

            for card in product_cards:
                # Ищем ссылку на товар - несколько вариантов
                link = None

                # Вариант 1: класс product-title
                link = card.find('a', class_='product-title')

                # Вариант 2: в bdi теге
                if not link:
                    bdi = card.find('bdi')
                    if bdi:
                        link = bdi.find_parent('a')

                # Вариант 3: первая ссылка с нормальным текстом
                if not link:
                    links = card.find_all('a', href=True)
                    for l in links:
                        if l.get_text(strip=True) and '/' in l['href']:
                            link = l
                            break

                # Вариант 4: любая ссылка на детальную страницу товара
                if not link:
                    link = card.find('a', href=re.compile(r'/[a-z0-9\-]+/$'))

                if link and link.get('href'):
                    product_url = urljoin(BASE_URL, link['href'])

                    # Фильтруем служебные ссылки
                    if any(x in product_url.lower() for x in ['cart', 'compare', 'wishlist', 'checkout', 'javascript:']):
                        continue

                    product_title = link.get_text(strip=True)

                    products.append({
                        'url': product_url,
                        'title': product_title,
                        'category': category_name,
                        'subcategory': subcategory_name or ''
                    })

                    logger.debug(
                        f"Добавлен товар: {product_title[:50]} -> {product_url}")

                    # Проверяем лимит для тестового режима
                    if limit and len(products) >= limit:
                        logger.info(f"Достигнут лимит товаров: {limit}")
                        return products

            # Проверяем наличие следующей страницы
            next_page = soup.find(
                'a', class_='ty-pagination__item ty-pagination__btn ty-pagination__next')
            if not next_page:
                next_page = soup.find(
                    'a', string=re.compile(r'Далее|Next|›|»', re.I))

            if next_page and next_page.get('href'):
                page += 1
            else:
                logger.info(f"Достигнута последняя страница категории")
                break

        logger.info(
            f"Найдено {len(products)} товаров в категории '{category_name}' {f'({subcategory_name})' if subcategory_name else ''}")
        return products

    def extract_description(self, soup, product_url):
        """Извлечение описания товара с учетом разных вариантов структуры"""
        description_html = ""
        description_clean = ""

        # ОПРЕДЕЛЯЕМ КЛЮЧЕВЫЕ СЛОВА ДЛЯ ПОИСКА ТЕХНИЧЕСКИХ ХАРАКТЕРИСТИК
        tech_keywords = [
            'кВтч/год', 'кг/сутки', 'No Frost', 'дБ', 'л', 'см', 'Гц', 'Вт', 'В',
            'кВт', 'мм', 'м³', '°C', 'энергопотребление', 'мощность', 'объем',
            'габариты', 'характеристики', 'параметры', 'технические', 'размеры',
            'вес', 'тип', 'класс', 'цвет', 'материал', 'количество', 'система'
        ]

        # СПОСОБ 1: Ищем табы с описанием и характеристиками
        # Табы обычно имеют структуру: div с id начинающимся с content_
        tab_selectors = [
            'div[id^="content_"]',
            'div[id*="description"]',
            'div[id*="feature"]',
            'div[id*="spec"]',
            'div.cm-tab-content',
            'div.ty-tabs__content'
        ]

        for selector in tab_selectors:
            tabs = soup.select(selector)
            for tab in tabs:
                tab_text = tab.get_text(strip=True)
                if tab_text and len(tab_text) > 150:
                    # Проверяем, содержит ли таб технические характеристики
                    has_tech = any(
                        keyword in tab_text for keyword in tech_keywords)
                    has_numbers = bool(re.search(r'\d+', tab_text))

                    if has_tech or (has_numbers and len(tab_text) > 200):
                        # Ищем заголовки внутри таба для подтверждения
                        headings = tab.find_all(
                            ['h2', 'h3', 'h4', 'strong', 'b'])
                        heading_texts = ' '.join(
                            [h.get_text(strip=True) for h in headings[:5]])

                        if any(word in heading_texts.lower() for word in ['характеристики', 'параметры', 'описание', 'технические']):
                            description_html = str(tab)
                            description_clean = self.clean_html(
                                description_html)
                            logger.debug(
                                f"Описание найдено в табе через селектор: {selector}")
                            return description_html, description_clean

        # СПОСОБ 2: Ищем блоки с классами, содержащими характеристики
        feature_classes = [
            'ty-product-feature',
            'product-features',
            'product-attributes',
            'product-specifications',
            'ty-spec-list',
            'specifications',
            'attributes'
        ]

        for class_name in feature_classes:
            blocks = soup.find_all(
                class_=lambda x: x and class_name in x.lower())
            for block in blocks:
                text = block.get_text(strip=True)
                if text and len(text) > 100:
                    # Проверяем структурированность (наличие двоеточий, тире и т.д.)
                    lines = text.split('\n')
                    structured_lines = sum(1 for line in lines if ':' in line or re.search(
                        r'\d+\s*[кВтч|кг|л|см|дБ|Вт]', line))

                    if structured_lines >= 3:
                        description_html = str(block)
                        description_clean = self.clean_html(description_html)
                        logger.debug(
                            f"Описание найдено в блоке класса: {class_name}")
                        return description_html, description_clean

        # СПОСОБ 3: Ищем таблицы с характеристиками
        tables = soup.find_all('table')
        for table in tables:
            table_text = table.get_text(strip=True)
            if len(table_text) > 150:
                # Проверяем структуру таблицы (должна иметь строки с характеристиками)
                rows = table.find_all('tr')
                if len(rows) >= 3:
                    # Проверяем первые 3 строки на наличие структуры характеристик
                    valid_rows = 0
                    for row in rows[:3]:
                        cells = row.find_all(['td', 'th'])
                        if len(cells) >= 2:
                            # Проверяем, что одна ячейка - название характеристики, другая - значение
                            cell1_text = cells[0].get_text(strip=True)
                            cell2_text = cells[1].get_text(strip=True)
                            if cell1_text and cell2_text and not cell2_text.isdigit():
                                # Проверяем, что это похоже на характеристику
                                if len(cell1_text) > 2 and len(cell1_text) < 50:
                                    valid_rows += 1

                    if valid_rows >= 2:
                        description_html = str(table)
                        description_clean = self.clean_html(description_html)
                        logger.debug("Описание найдено в таблице")
                        return description_html, description_clean

        # СПОСОБ 4: Ищем блоки с заголовками "Характеристики", "Технические параметры" и т.д.
        headings = soup.find_all(['h2', 'h3', 'h4', 'div', 'span'],
                                 text=re.compile(r'Характеристики|Технические.*параметры|Параметры|Свойства|Описание', re.I))

        for heading in headings:
            # Ищем следующий элемент после заголовка
            next_element = heading.find_next_sibling()
            if not next_element:
                # Если нет следующего sibling, ищем родительский контейнер
                parent = heading.find_parent(['div', 'section', 'article'])
                if parent:
                    # Ищем все содержимое родителя после заголовка
                    heading_index = None
                    for i, child in enumerate(parent.children):
                        if child == heading or (hasattr(child, 'name') and child.name == heading.name and child.get_text() == heading.get_text()):
                            heading_index = i
                            break

                    if heading_index is not None:
                        # Собираем все элементы после заголовка
                        content_elements = []
                        for i, child in enumerate(parent.children):
                            if i > heading_index and hasattr(child, 'name'):
                                content_elements.append(str(child))

                        if content_elements:
                            # Берем первые 5 элементов
                            combined_html = ''.join(content_elements[:5])
                            combined_text = BeautifulSoup(
                                combined_html, 'html.parser').get_text(strip=True)
                            if len(combined_text) > 100:
                                description_html = combined_html
                                description_clean = self.clean_html(
                                    description_html)
                                logger.debug(
                                    f"Описание найдено после заголовка: {heading.get_text(strip=True)[:50]}")
                                return description_html, description_clean
            else:
                # Проверяем следующий элемент
                next_text = next_element.get_text(strip=True)
                if next_text and len(next_text) > 100:
                    description_html = str(next_element)
                    description_clean = self.clean_html(description_html)
                    logger.debug(
                        f"Описание найдено в следующем элементе после заголовка")
                    return description_html, description_clean

        # СПОСОБ 5: Ищем все div и проверяем их содержимое на наличие технических характеристик
        all_divs = soup.find_all('div')
        for div in all_divs:
            div_text = div.get_text(strip=True)
            # Оптимальный размер для характеристик
            if div_text and 200 < len(div_text) < 5000:
                # Проверяем структурированность
                lines = [line.strip()
                         for line in div_text.split('\n') if line.strip()]
                if len(lines) >= 5:
                    # Проверяем, что есть строки с характеристиками (содержат двоеточия или тире)
                    feature_lines = 0
                    for line in lines[:10]:
                        if ':' in line or re.search(r'\s*[-–]\s*', line):
                            # Проверяем, что это не ссылка или меню
                            if not any(word in line.lower() for word in ['доставка', 'акция', 'скидка', 'цена', 'руб']):
                                feature_lines += 1

                    if feature_lines >= 3:
                        description_html = str(div)
                        description_clean = self.clean_html(description_html)
                        logger.debug(
                            "Описание найдено в div с структурированным содержимым")
                        return description_html, description_clean

        # СПОСОБ 6: Если ничего не нашли, ищем любые списки с характеристиками
        lists = soup.find_all(['ul', 'ol'])
        for lst in lists:
            list_text = lst.get_text(strip=True)
            if list_text and len(list_text) > 150:
                # Проверяем элементы списка на структурированность
                items = lst.find_all('li')
                structured_items = 0
                for item in items[:10]:
                    item_text = item.get_text(strip=True)
                    if ':' in item_text or re.search(r'\d+.*[кВтч|кг|л|см]', item_text):
                        structured_items += 1

                if structured_items >= 3:
                    description_html = str(lst)
                    description_clean = self.clean_html(description_html)
                    logger.debug("Описание найдено в списке")
                    return description_html, description_clean

        # Если ничего не найдено, возвращаем пустые значения
        logger.warning(f"Описание не найдено для товара: {product_url}")
        description_clean = "Описание отсутствует"
        description_html = "<p>Описание отсутствует</p>"

        return description_html, description_clean

    def clean_html(self, html_text):
        """Очистка HTML от лишних тегов, но сохранение структуры"""
        if not html_text:
            return ""

        try:
            # Сначала парсим HTML
            soup = BeautifulSoup(html_text, 'html.parser')

            # Удаляем ненужные теги
            for tag in soup(['script', 'style', 'noscript', 'iframe', 'form', 'button', 'input', 'select', 'textarea']):
                tag.decompose()

            # Удаляем пустые теги
            for tag in soup.find_all():
                if not tag.get_text(strip=True) and not tag.find_all():
                    tag.decompose()

            # Удаляем ссылки на доставку, акции и т.д.
            for tag in soup.find_all('a'):
                href = tag.get('href', '')
                text = tag.get_text(strip=True)
                if any(word in (href + text).lower() for word in ['доставка', 'акция', 'скидка', 'yesprice']):
                    tag.decompose()

            # Получаем чистый текст с сохранением структуры
            text = soup.get_text(separator='\n', strip=True)

            # Очищаем лишние переносы строк и пробелы
            lines = []
            for line in text.split('\n'):
                line = line.strip()
                if line:
                    # Удаляем слишком короткие строки (менее 3 символов)
                    if len(line) > 3:
                        lines.append(line)

            # Объединяем короткие строки
            result = []
            i = 0
            while i < len(lines):
                current_line = lines[i]

                # Если строка короткая и не закончена точкой, объединяем со следующей
                if i < len(lines) - 1 and len(current_line) < 50 and not current_line.endswith(('.', '!', '?')):
                    current_line = current_line + ' ' + lines[i + 1]
                    i += 1

                result.append(current_line)
                i += 1

            return '\n'.join(result)

        except Exception as e:
            logger.error(f"Ошибка очистки HTML: {e}")
            # Если не удалось очистить, возвращаем как есть, но без тегов
            return re.sub(r'<[^>]+>', '', html_text).strip()

    def extract_features(self, soup):
        """Извлечение характеристик товара из разных мест"""
        features = {}

        # СПОСОБ 1: Таблица характеристик (класс ty-product-feature)
        features_table = soup.find('div', class_='ty-product-feature')
        if features_table:
            feature_items = features_table.find_all(
                'div', class_='ty-product-feature__item')
            for item in feature_items:
                label = item.find('span', class_='ty-product-feature__label')
                value = item.find('span', class_='ty-product-feature__value')

                if label and value:
                    key = label.get_text(strip=True).replace(':', '').strip()
                    val = value.get_text(strip=True).strip()
                    if key and val:
                        features[key] = val

        # СПОСОБ 2: Обычные таблицы
        if not features:
            tables = soup.find_all('table')
            for table in tables:
                rows = table.find_all('tr')
                for row in rows:
                    cells = row.find_all(['td', 'th'])
                    if len(cells) == 2:
                        key = cells[0].get_text(
                            strip=True).replace(':', '').strip()
                        val = cells[1].get_text(strip=True).strip()
                        if key and val and len(key) > 2:
                            features[key] = val

        # СПОСОБ 3: Списки характеристик
        if not features:
            feature_lists = soup.find_all(['ul', 'ol'], class_=re.compile(
                r'feature|characteristic|param', re.I))
            for flist in feature_lists:
                items = flist.find_all('li')
                for item in items:
                    text = item.get_text(strip=True)
                    if ':' in text:
                        parts = text.split(':', 1)
                        if len(parts) == 2:
                            key = parts[0].strip()
                            val = parts[1].strip()
                            if key and val:
                                features[key] = val

        # СПОСОБ 4: Ищем характеристики в тексте описания
        if not features:
            # Получаем весь текст страницы
            all_text = soup.get_text()

            # Ищем паттерны типа "Характеристика: значение" или "Характеристика - значение"
            patterns = [
                r'([А-Яа-яЁёA-Za-z\s]+?)\s*[:]\s*([^\n]+?)(?=\n|$)',  # С двоеточием
                r'([А-Яа-яЁёA-Za-z\s]+?)\s*[-–]\s*([^\n]+?)(?=\n|$)',  # С тире
            ]

            for pattern in patterns:
                matches = re.findall(pattern, all_text, re.MULTILINE)
                for match in matches:
                    if len(match) == 2:
                        key = match[0].strip()
                        val = match[1].strip()

                        # Фильтруем нехарактеристики
                        if (len(key) > 2 and len(val) > 1 and
                            not any(word in key.lower() for word in ['цена', 'доставка', 'акция', 'скидка', 'руб']) and
                            not any(word in val.lower() for word in ['купить', 'заказать', 'доставка']) and
                                'http' not in val.lower()):
                            features[key] = val

        return features

    def parse_product(self, product_info):
        """Парсинг детальной информации о товаре"""
        url = product_info['url']
        category = product_info['category']
        subcategory = product_info['subcategory']

        logger.info(f"Парсинг товара: {url}")

        response = self.get_page(url)
        if not response:
            logger.error(f"Не удалось загрузить товар: {url}")
            return None

        soup = BeautifulSoup(response.text, 'html.parser')

        # СОХРАНЯЕМ HTML ДЛЯ ОТЛАДКИ
        title = product_info.get('title', 'unknown')
        # Удаляем все недопустимые символы для Windows
        title_clean = re.sub(r'[<>:"/\\|?*]', '_', title)
        debug_filename = f"{DEBUG_DIR}/page_{title_clean[:50]}_{datetime.now().strftime('%H%M%S')}.html"

        with open(debug_filename, 'w', encoding='utf-8') as f:
            f.write(response.text)
        logger.debug(f"Страница сохранена для отладки: {debug_filename}")

        try:
            # Название товара
            name = "Не указано"
            name_elem = soup.find('h1', class_='ty-product-block-title')
            if not name_elem:
                name_elem = soup.find('h1')
            if not name_elem:
                name_elem = soup.find('bdi', itemprop='name')
            if not name_elem:
                # Ищем в заголовке страницы
                title_tag = soup.find('title')
                if title_tag:
                    name = title_tag.get_text(strip=True).split('|')[0].strip()

            if name_elem:
                name = name_elem.get_text(strip=True)

            # Артикул (КОД)
            code = "Не указан"

            # Вариант 1: Ищем в URL
            url_match = re.search(r'product_id=(\d+)', url)
            if url_match:
                code = url_match.group(1)
                logger.debug(f"Код найден в URL: {code}")

            # Вариант 2: Ищем в тексте страницы "КОД:"
            if code == "Не указан":
                page_text = soup.get_text()
                kod_matches = re.findall(
                    r'(?:КОД|Код|Артикул|Арт\.?)\s*[:=]?\s*([A-Za-z0-9\-_]+)', page_text, re.IGNORECASE)
                if kod_matches:
                    code = kod_matches[0]
                    logger.debug(f"Код найден в тексте: {code}")

            # Вариант 3: Ищем в data-ca-product-id
            if code == "Не указан":
                product_elem = soup.find(['div', 'form'], attrs={
                                         'data-ca-product-id': True})
                if product_elem:
                    code = product_elem.get('data-ca-product-id', '').strip()
                    logger.debug(f"Код найден в data-ca-product-id: {code}")

            # Вариант 4: Ищем в скрытых полях
            if code == "Не указан":
                hidden_inputs = soup.find_all(
                    'input', {'type': 'hidden', 'name': re.compile(r'product.*id|item.*id|sku', re.I)})
                for inp in hidden_inputs:
                    value = inp.get('value', '')
                    if value and (value.isdigit() or re.match(r'^[A-Za-z0-9\-_]+$', value)):
                        code = value
                        logger.debug(f"Код найден в hidden input: {code}")
                        break

            # Вариант 5: Ищем в JSON-LD
            if code == "Не указан":
                script_tags = soup.find_all(
                    'script', type='application/ld+json')
                for script in script_tags:
                    try:
                        data = json.loads(script.string)
                        if isinstance(data, dict):
                            if 'sku' in data:
                                code = str(data['sku'])
                                logger.debug(
                                    f"Код найден в JSON-LD (sku): {code}")
                                break
                            elif 'productID' in data:
                                code = str(data['productID'])
                                logger.debug(
                                    f"Код найден в JSON-LD (productID): {code}")
                                break
                    except:
                        pass

            logger.info(f"Найден код товара: {code}")

            # Срок гарантии
            warranty = "Не указан"

            # Ищем гарантию в различных местах
            warranty_patterns = [
                # Текст с гарантией
                soup.find(text=re.compile(
                    r'Гарантия.*\d+.*(мес|год|лет|month|year)', re.I)),
                # Элементы с классом гарантии
                soup.find(['span', 'div'], class_=re.compile(
                    r'warranty|garant|гарант', re.I)),
                # В характеристиках
                soup.find('div', class_='ty-product-feature',
                          text=re.compile(r'Гарантия', re.I))
            ]

            for pattern in warranty_patterns:
                if pattern:
                    if hasattr(pattern, 'find_parent'):
                        parent = pattern.find_parent(
                            ['div', 'span', 'li', 'td'])
                        if parent:
                            warranty = parent.get_text(strip=True)
                            # Очищаем текст
                            warranty = re.sub(r'\s+', ' ', warranty).strip()
                            break
                    else:
                        warranty = str(pattern).strip()
                        warranty = re.sub(r'\s+', ' ', warranty).strip()
                        break

            # Если не нашли явно, ищем в тексте страницы
            if warranty == "Не указан":
                page_text = soup.get_text()
                warranty_match = re.search(
                    r'Гарантия.*?\d+\s*(мес|год|лет|month|year)', page_text, re.I)
                if warranty_match:
                    warranty = warranty_match.group(0).strip()

            # ОПИСАНИЕ - используем улучшенную функцию
            description_html, description_clean = self.extract_description(
                soup, url)

            # ХАРАКТЕРИСТИКИ - используем улучшенную функцию
            features = self.extract_features(soup)

            logger.info(f"Найдено характеристик: {len(features)}")

            # ИЗОБРАЖЕНИЯ - улучшенный парсинг
            images = self.extract_images(soup)

            logger.info(f"Найдено изображений: {len(images)}")

            # Скачивание изображений (улучшенное)
            # Скачивание изображений (улучшенное)
            downloaded_images = self.download_images_improved(
                images, code, category, subcategory, url)

            # Формируем данные товара
            product_data = {
                'Наименование': name,
                'Артикул (КОД)': code,
                'Срок гарантии': warranty,
                'Описание (HTML)': description_html,
                'Описание (текст)': description_clean,
                'Категория': category,
                'Подкатегория': subcategory,
                'URL товара': url,
            }

            # Добавляем характеристики
            for key, value in features.items():
                product_data[f'Характеристика: {key}'] = value

            # Добавляем ссылки на изображения
            for idx, img_path in enumerate(downloaded_images, 1):
                if idx == 1:
                    product_data['Ссылка на детальное фото'] = img_path
                else:
                    product_data[f'Ссылка на фото {idx}'] = img_path

            logger.info(f"Товар успешно спарсен: {name} (КОД: {code})")
            return product_data

        except Exception as e:
            logger.error(
                f"Ошибка при парсинге товара {url}: {e}", exc_info=True)
            return None

    def extract_images(self, soup):
        """Извлечение URL изображений с учетом разных форматов и lazy loading"""
        images = []

        # СПОСОБ 1: Основное изображение с высоким качеством
        # Ищем в разных местах основное изображение
        main_img_selectors = [
            'img.ty-pict',
            'img[itemprop="image"]',
            '.ty-product-img img',
            '.product-image img',
            '.cm-previewer img'
        ]

        for selector in main_img_selectors:
            main_imgs = soup.select(selector)
            for img in main_imgs:
                if img.get('src'):
                    img_url = self.normalize_image_url(img['src'])
                    if img_url and img_url not in images:
                        images.append(img_url)

                # Проверяем data-src для lazy loading
                if img.get('data-src'):
                    img_url = self.normalize_image_url(img['data-src'])
                    if img_url and img_url not in images:
                        images.append(img_url)

                # Проверяем data-ca-image
                if img.get('data-ca-image'):
                    img_url = self.normalize_image_url(img['data-ca-image'])
                    if img_url and img_url not in images:
                        images.append(img_url)

        # СПОСОБ 2: Галерея изображений
        gallery_selectors = [
            'a.cm-image-previewer',
            'a[data-ca-image-id]',
            '.ty-product-thumbnails a',
            '.image-additional a'
        ]

        for selector in gallery_selectors:
            gallery_items = soup.select(selector)
            for item in gallery_items:
                # Проверяем href
                if item.get('href'):
                    img_url = self.normalize_image_url(item['href'])
                    if img_url and img_url not in images:
                        images.append(img_url)

                # Проверяем data-ca-image
                if item.get('data-ca-image'):
                    img_url = self.normalize_image_url(item['data-ca-image'])
                    if img_url and img_url not in images:
                        images.append(img_url)

                # Проверяем data-src
                if item.get('data-src'):
                    img_url = self.normalize_image_url(item['data-src'])
                    if img_url and img_url not in images:
                        images.append(img_url)

        # СПОСОБ 3: Миниатюры и дополнительные изображения
        thumb_selectors = [
            'img.ty-pict-thumb',
            'img.additional-image',
            '.ty-thumbnails img',
            '.thumbnails img'
        ]

        for selector in thumb_selectors:
            thumbs = soup.select(selector)
            for thumb in thumbs:
                # Получаем URL миниатюры
                thumb_url = None
                for attr in ['src', 'data-src', 'data-ca-image', 'data-srcset']:
                    if thumb.get(attr):
                        thumb_url = thumb.get(attr)
                        break

                if thumb_url:
                    # Преобразуем миниатюру в полноразмерное изображение
                    full_url = self.thumbnail_to_full(thumb_url)
                    full_url = self.normalize_image_url(full_url)
                    if full_url and full_url not in images:
                        images.append(full_url)

        # СПОСОБ 4: Ищем в мета-данных и JSON-LD
        # OpenGraph изображения
        og_image = soup.find('meta', property='og:image')
        if og_image and og_image.get('content'):
            img_url = self.normalize_image_url(og_image['content'])
            if img_url and img_url not in images:
                images.append(img_url)

        # Twitter изображения
        twitter_image = soup.find('meta', property='twitter:image')
        if twitter_image and twitter_image.get('content'):
            img_url = self.normalize_image_url(twitter_image['content'])
            if img_url and img_url not in images:
                images.append(img_url)

        # JSON-LD изображения
        script_tags = soup.find_all('script', type='application/ld+json')
        for script in script_tags:
            try:
                data = json.loads(script.string)
                if isinstance(data, dict):
                    if 'image' in data:
                        img_data = data['image']
                        if isinstance(img_data, str):
                            img_url = self.normalize_image_url(img_data)
                            if img_url and img_url not in images:
                                images.append(img_url)
                        elif isinstance(img_data, list):
                            for img in img_data[:3]:
                                img_url = self.normalize_image_url(img)
                                if img_url and img_url not in images:
                                    images.append(img_url)
            except:
                pass

        # Удаляем дубликаты
        unique_images = []
        for img in images:
            if img and img not in unique_images:
                unique_images.append(img)

        return unique_images[:10]  # Ограничиваем 10 изображениями

    def normalize_image_url(self, img_url):
        """Нормализация URL изображения"""
        if not img_url:
            return None

        # Удаляем параметры запроса, которые могут мешать загрузке
        img_url = img_url.split('?')[0].split('#')[0]

        # Если URL относительный, делаем абсолютным
        if img_url.startswith('//'):
            img_url = 'https:' + img_url
        elif img_url.startswith('/'):
            img_url = urljoin(BASE_URL, img_url)
        elif not img_url.startswith(('http://', 'https://')):
            # Если URL не абсолютный и не начинается с /, добавляем базовый URL
            img_url = urljoin(BASE_URL + '/', img_url)

        # Заменяем миниатюры на полноразмерные изображения
        img_url = img_url.replace('/icons/', '/detailed/')
        img_url = img_url.replace('/thumbs/', '/detailed/')
        img_url = img_url.replace('_thumb', '')
        img_url = img_url.replace('_small', '')
        img_url = img_url.replace('_mini', '')

        # Убедимся, что это действительно изображение
        if not any(img_url.lower().endswith(ext) for ext in ['.jpg', '.jpeg', '.png', '.gif', '.webp', '.bmp']):
            # Если нет расширения, добавляем .jpg
            if '.' not in img_url.split('/')[-1]:
                img_url = img_url + '.jpg'

        return img_url

    def thumbnail_to_full(self, thumb_url):
        """Преобразование URL миниатюры в полноразмерное изображение"""
        if not thumb_url:
            return thumb_url

        # Заменяем пути к миниатюрам на пути к полноразмерным изображениям
        replacements = [
            ('/thumbs/', '/detailed/'),
            ('/icons/', '/detailed/'),
            ('_thumb', ''),
            ('_small', ''),
            ('_mini', ''),
            ('thumb_', ''),
            ('small_', ''),
            ('mini_', ''),
        ]

        for old, new in replacements:
            thumb_url = thumb_url.replace(old, new)

        return thumb_url

    def download_image(self, img_url, filepath, referer=None):
        """Загрузка одного изображения с обработкой ошибок"""
        try:
            # Подготавливаем заголовки
            headers = self.image_headers.copy()
            if referer:
                headers['Referer'] = referer

            # Загружаем изображение
            response = requests.get(
                img_url, headers=headers, timeout=30, stream=True)
            response.raise_for_status()

            # Проверяем, что это действительно изображение
            content_type = response.headers.get('Content-Type', '').lower()
            if not any(img_type in content_type for img_type in ['image/jpeg', 'image/jpg', 'image/png', 'image/gif', 'image/webp']):
                logger.warning(
                    f"URL {img_url} возвращает не изображение: {content_type}")
                return False

            # Сохраняем файл
            with open(filepath, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)

            # Проверяем размер файла
            file_size = os.path.getsize(filepath)
            if file_size == 0:
                logger.warning(
                    f"Изображение {img_url} сохранено как пустой файл (0 байт)")
                os.remove(filepath)
                return False

            logger.info(
                f"Изображение скачано: {os.path.basename(filepath)} ({file_size} байт)")
            return True

        except requests.exceptions.RequestException as e:
            logger.error(f"Ошибка при загрузке изображения {img_url}: {e}")
            return False
        except Exception as e:
            logger.error(f"Неожиданная ошибка при сохранении {img_url}: {e}")
            return False

    # def download_images_improved(self, image_urls, product_code, category_name, referer_url):
        """Улучшенное скачивание изображений товара"""
        downloaded_paths = []

        if not image_urls:
            return downloaded_paths

        # Создаем подпапку для категории
        category_folder = os.path.join(
            IMAGES_DIR, self.sanitize_filename(category_name))
        if not os.path.exists(category_folder):
            os.makedirs(category_folder)

        # Пробуем разные варианты URL для каждого изображения
        # Ограничиваем 10 изображениями
        for idx, img_url in enumerate(image_urls[:10], 1):
            try:
                # Пробуем разные варианты расширений
                extensions_to_try = ['.jpg', '.jpeg', '.png', '.webp', '']

                for ext_idx, ext in enumerate(extensions_to_try):
                    # Формируем имя файла
                    if idx == 1:
                        filename = f"{product_code}{ext}"
                    else:
                        filename = f"{product_code}_{idx}{ext}"

                    filepath = os.path.join(category_folder, filename)

                    # Проверяем, не скачано ли уже это изображение
                    if os.path.exists(filepath):
                        file_size = os.path.getsize(filepath)
                        if file_size > 0:
                            logger.debug(
                                f"Изображение уже существует: {filename} ({file_size} байт)")
                            downloaded_paths.append(filepath)
                            break
                        else:
                            # Удаляем пустой файл
                            os.remove(filepath)

                    # Пробуем загрузить изображение
                    success = self.download_image(
                        img_url, filepath, referer_url)
                    if success:
                        downloaded_paths.append(filepath)
                        break
                    else:
                        # Если не удалось с текущим расширением, пробуем другое
                        continue

            except Exception as e:
                logger.error(f"Не удалось скачать изображение {img_url}: {e}")

        return downloaded_paths

    def download_images_improved(self, image_urls, product_code, category_name, subcategory_name, referer_url):
        """Улучшенное скачивание изображений товара с распределением по подкатегориям"""
        downloaded_paths = []

        if not image_urls:
            return downloaded_paths

        # Создаем структуру папок: images/Категория/Подкатегория
        if subcategory_name:
            # Если есть подкатегория, создаем папку для нее
            category_folder = os.path.join(
                IMAGES_DIR, self.sanitize_filename(category_name))
            subcategory_folder = os.path.join(
                category_folder, self.sanitize_filename(subcategory_name))

            # Создаем обе папки
            for folder in [category_folder, subcategory_folder]:
                if not os.path.exists(folder):
                    os.makedirs(folder)

            # Используем папку подкатегории для сохранения
            target_folder = subcategory_folder
        else:
            # Если нет подкатегории, сохраняем просто в папку категории
            target_folder = os.path.join(
                IMAGES_DIR, self.sanitize_filename(category_name))
            if not os.path.exists(target_folder):
                os.makedirs(target_folder)

        # Пробуем разные варианты URL для каждого изображения
        # Ограничиваем 10 изображениями
        for idx, img_url in enumerate(image_urls[:10], 1):
            try:
                # Пробуем разные варианты расширений
                extensions_to_try = ['.jpg', '.jpeg', '.png', '.webp', '']

                for ext_idx, ext in enumerate(extensions_to_try):
                    # Формируем имя файла
                    if idx == 1:
                        filename = f"{product_code}{ext}"
                    else:
                        filename = f"{product_code}_{idx}{ext}"

                    filepath = os.path.join(target_folder, filename)

                    # Проверяем, не скачано ли уже это изображение
                    if os.path.exists(filepath):
                        file_size = os.path.getsize(filepath)
                        if file_size > 0:
                            logger.debug(
                                f"Изображение уже существует: {filename} ({file_size} байт)")
                            downloaded_paths.append(filepath)
                            break
                        else:
                            # Удаляем пустой файл
                            os.remove(filepath)

                    # Пробуем загрузить изображение
                    success = self.download_image(
                        img_url, filepath, referer_url)
                    if success:
                        downloaded_paths.append(filepath)
                        break
                    else:
                        # Если не удалось с текущим расширением, пробуем другое
                        continue

            except Exception as e:
                logger.error(f"Не удалось скачать изображение {img_url}: {e}")

        return downloaded_paths

    # def sanitize_filename(self, filename):
        """Очистка имени файла от недопустимых символов"""
        invalid_chars = '<>:"/\\|?*'
        for char in invalid_chars:
            filename = filename.replace(char, '_')
        return filename.strip()

    def sanitize_filename(self, filename):
        """Очистка имени файла от недопустимых символов"""
        if not filename:
            return "unknown"

        # Удаляем недопустимые символы Windows
        invalid_chars = '<>:"/\\|?*'
        for char in invalid_chars:
            filename = filename.replace(char, '_')

        # Заменяем точки и запятые (кроме расширения)
        filename = filename.replace(',', '_').replace('.', '_')

        # Удаляем начальные и конечные пробелы и точки
        filename = filename.strip(' .')

        # Если имя стало пустым после очистки
        if not filename:
            return "unknown"

        # Ограничиваем длину (максимум 100 символов)
        if len(filename) > 100:
            filename = filename[:100]

        return filename

    def save_to_excel(self):
        """Сохранение данных в Excel"""
        if not self.products:
            logger.warning("Нет данных для сохранения")
            return

        logger.info(f"Сохранение {len(self.products)} товаров в Excel...")

        wb = Workbook()
        ws = wb.active
        ws.title = "Каталог"

        # Собираем все возможные ключи (поля)
        all_keys = set()
        for product in self.products:
            all_keys.update(product.keys())

        # Сортируем ключи
        main_fields = [
            'Наименование', 'Артикул (КОД)', 'Срок гарантии',
            'Описание (HTML)', 'Описание (текст)',
            'Категория', 'Подкатегория', 'URL товара'
        ]

        headers = []
        for field in main_fields:
            if field in all_keys:
                headers.append(field)
                all_keys.remove(field)

        # Добавляем характеристики
        characteristics = sorted(
            [k for k in all_keys if k.startswith('Характеристика:')])
        headers.extend(characteristics)
        for char in characteristics:
            all_keys.remove(char)

        # Добавляем ссылки на фото
        photo_main = 'Ссылка на детальное фото'
        if photo_main in all_keys:
            headers.append(photo_main)
            all_keys.remove(photo_main)

        # Добавляем остальные фото
        photo_links = [k for k in all_keys if k.startswith('Ссылка на фото ')]

        def extract_photo_number(photo_key):
            match = re.search(r'фото (\d+)', photo_key)
            return int(match.group(1)) if match else 999

        photo_links_sorted = sorted(photo_links, key=extract_photo_number)
        headers.extend(photo_links_sorted)

        for photo in photo_links_sorted:
            all_keys.remove(photo)

        # Добавляем оставшиеся поля
        headers.extend(sorted(all_keys))

        # Записываем заголовки
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center')

        # Записываем данные
        for row_idx, product in enumerate(self.products, 2):
            for col_idx, header in enumerate(headers, 1):
                value = product.get(header, '')
                ws.cell(row=row_idx, column=col_idx, value=value)

        # Автоподбор ширины столбцов
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width

        # Сохраняем файл
        wb.save(OUTPUT_FILE)
        logger.info(f"Данные успешно сохранены в {OUTPUT_FILE}")

    def run(self):
        """Запуск парсера"""
        logger.info("=" * 50)
        logger.info("СТАРТ ПАРСЕРА TECHNOSUCCESS.RU")
        logger.info(
            f"Режим: {'TEST_MODE_SINGLE_CATEGORY' if TEST_MODE_SINGLE_CATEGORY else 'TEST_MODE_ALL_CATEGORIES' if TEST_MODE_ALL_CATEGORIES else 'FULL_MODE'}")
        logger.info("=" * 50)

        # Получаем категории
        categories = self.get_categories()
        if not categories:
            logger.error("Не удалось получить список категорий")
            return

        # Определяем, какие категории парсить
        if TEST_MODE_SINGLE_CATEGORY:
            category_name = list(categories.keys())[0]
            category_data = categories[category_name]

            if category_data.get('subcategories'):
                subcategory = category_data['subcategories'][0]
                url_to_parse = subcategory['url']
                subcat_name = subcategory['name']
                logger.info(
                    f"Тестовый режим: парсим 5 товаров из '{category_name}' -> '{subcat_name}'")
            else:
                url_to_parse = category_data['url']
                subcat_name = None
                logger.info(
                    f"Тестовый режим: парсим 5 товаров из категории '{category_name}'")

            categories_to_parse = [(category_name, url_to_parse, subcat_name)]

        elif TEST_MODE_ALL_CATEGORIES:
            categories_to_parse = []
            for cat_name, cat_data in categories.items():
                if cat_data.get('subcategories'):
                    for subcat in cat_data['subcategories']:
                        categories_to_parse.append(
                            (cat_name, subcat['url'], subcat['name']))
                else:
                    categories_to_parse.append(
                        (cat_name, cat_data['url'], None))

            logger.info(
                f"Тестовый режим: парсим по 5 товаров из каждой категории/подкатегории ({len(categories_to_parse)} шт.)")

        else:  # FULL_MODE
            categories_to_parse = []
            for cat_name, cat_data in categories.items():
                if cat_data.get('subcategories'):
                    for subcat in cat_data['subcategories']:
                        categories_to_parse.append(
                            (cat_name, subcat['url'], subcat['name']))
                else:
                    categories_to_parse.append(
                        (cat_name, cat_data['url'], None))

            logger.info(
                f"Полный режим: парсим все товары из всех категорий/подкатегорий ({len(categories_to_parse)} шт.)")

        # Парсим товары из выбранных категорий
        product_urls = []
        for cat_name, cat_url, subcat_name in categories_to_parse:
            limit = TEST_PRODUCTS_PER_CATEGORY if (
                TEST_MODE_SINGLE_CATEGORY or TEST_MODE_ALL_CATEGORIES) else None

            products = self.get_products_from_category(
                cat_url,
                cat_name,
                subcategory_name=subcat_name,
                limit=limit
            )
            product_urls.extend(products)

            if TEST_MODE_SINGLE_CATEGORY and products:
                break

        logger.info(f"Всего найдено {len(product_urls)} товаров для парсинга")

        if not product_urls:
            logger.error("Не найдено ни одного товара для парсинга!")
            return

        # Парсим детальную информацию о каждом товаре
        for idx, product_info in enumerate(product_urls, 1):
            logger.info(f"Прогресс: {idx}/{len(product_urls)}")

            product_data = self.parse_product(product_info)
            if product_data:
                self.products.append(product_data)
            else:
                logger.warning(
                    f"Товар не был спарсен: {product_info.get('title', 'без названия')}")

        # Сохраняем результаты
        if self.products:
            self.save_to_excel()
        else:
            logger.error(
                "Нет данных для сохранения. Ни один товар не был успешно спарсен.")

        logger.info("=" * 50)
        logger.info(
            f"ПАРСИНГ ЗАВЕРШЕН. Спарсено товаров: {len(self.products)}")
        logger.info("=" * 50)


if __name__ == "__main__":
    parser = TechnosuccessParser()
    parser.run()
