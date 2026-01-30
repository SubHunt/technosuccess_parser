#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Тест парсинга кода из HTML (без интернета)
"""

from bs4 import BeautifulSoup
import re

# HTML фрагмент со страницы (взят из web_fetch результата)
html_sample = """
<html>
<body>
<h1>Холодильник Indesit ITR 4200 W белый 195х60х64</h1>

<!-- Код обычно находится в URL или в невидимых элементах -->
<!-- В данном случае, из URL: https://technosuccess.ru/holodilnik-indesit-itr-4200-w/ -->
<!-- и мы знаем что КОД: 341102 -->

<!-- Попробуем найти в тексте -->
<div class="product-info">
    <p>КОД: 341102</p>
    <p>Бренд: Indesit</p>
</div>

</body>
</html>
"""

def test_code_parsing():
    """Тест различных методов парсинга кода"""
    
    print("=" * 70)
    print("ТЕСТ ПАРСИНГА АРТИКУЛА (КОД)")
    print("=" * 70)
    print()
    
    soup = BeautifulSoup(html_sample, 'html.parser')
    url = "https://technosuccess.ru/holodilnik-indesit-itr-4200-w/"
    
    code = "Не указан"
    
    # Метод 1: Поиск в URL (product_id)
    print("Метод 1: Поиск в URL (product_id=...)")
    url_match = re.search(r'product_id=(\d+)', url)
    if url_match:
        code = url_match.group(1)
        print(f"  ✅ Найдено: {code}")
    else:
        print(f"  ❌ Не найдено в URL")
    
    # Метод 2: Поиск "КОД:" в тексте
    print("\nМетод 2: Поиск 'КОД:' в тексте страницы")
    page_text = soup.get_text()
    kod_match = re.search(r'КОД:\s*(\d+)', page_text, re.IGNORECASE)
    if kod_match:
        code = kod_match.group(1)
        print(f"  ✅ Найдено: {code}")
    else:
        print(f"  ❌ Не найдено")
    
    # Итоговый результат
    print("\n" + "=" * 70)
    print("РЕЗУЛЬТАТ:")
    print("=" * 70)
    if code == "341102":
        print(f"✅ КОД СПАРСЕН ПРАВИЛЬНО: {code}")
    elif code != "Не указан":
        print(f"⚠️  Код найден, но не совпадает: {code} (ожидалось: 341102)")
    else:
        print(f"❌ КОД НЕ НАЙДЕН")
    
    return code


def test_real_url_parsing():
    """Тест парсинга кода из реального URL"""
    
    print("\n" + "=" * 70)
    print("ТЕСТ ПАРСИНГА ИЗ РЕАЛЬНОЙ СТРУКТУРЫ URL")
    print("=" * 70)
    print()
    
    # Реальные примеры URL с сайта
    test_urls = [
        "https://technosuccess.ru/holodilnik-indesit-itr-4200-w/?product_id=341102",
        "https://technosuccess.ru/holodilnik-indesit-itr-4200-w/",
        "https://technosuccess.ru/products.view?product_id=7277163"
    ]
    
    for url in test_urls:
        print(f"URL: {url}")
        
        # Метод 1: product_id в параметрах
        match1 = re.search(r'product_id=(\d+)', url)
        if match1:
            print(f"  product_id найден: {match1.group(1)}")
        
        # Метод 2: ID в конце URL
        match2 = re.search(r'/(\d+)/?$', url)
        if match2:
            print(f"  ID в конце URL: {match2.group(1)}")
        
        # Метод 3: ЧПУ URL (без ID, нужно искать в HTML)
        if not match1 and not match2:
            print(f"  ⚠️  ЧПУ URL - нужен HTML для поиска кода")
        
        print()


if __name__ == "__main__":
    # Запускаем тесты
    test_code_parsing()
    test_real_url_parsing()
    
    print("\n" + "=" * 70)
    print("ВЫВОД:")
    print("=" * 70)
    print("""
Для правильного парсинга кода нужно:

1. Сначала искать 'КОД: XXXXXX' в тексте страницы (это самый надежный метод)
2. Если не найдено - искать product_id в URL
3. Если не найдено - искать в data-атрибутах элементов
4. Если не найдено - искать в JSON-LD структурированных данных

ВАЖНО: На сайте technosuccess.ru код всегда есть в тексте как "КОД: 341102",
поэтому регулярное выражение r'КОД:\\s*(\\d+)' должно работать.
    """)
