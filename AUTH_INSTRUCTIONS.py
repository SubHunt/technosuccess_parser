# Инструкция по добавлению авторизации для парсинга цен

"""
ВАЖНО: Цены на сайте technosuccess.ru показываются только авторизованным пользователям.
Для их парсинга необходимо добавить авторизацию в парсер.

Ниже представлен пример кода, который нужно добавить в parser.py
"""

# ============ КОД ДЛЯ ДОБАВЛЕНИЯ В parser.py ============

# 1. Добавьте в начало файла (в раздел НАСТРОЙКИ):

# Авторизация (для парсинга цен)
LOGIN_EMAIL = "your_email@example.com"  # Ваш email
LOGIN_PASSWORD = "your_password"  # Ваш пароль

# 2. Добавьте метод авторизации в класс TechnosuccessParser:

def login(self):
    """Авторизация на сайте"""
    logger.info("Выполняется авторизация...")
    
    # URL страницы входа
    login_url = urljoin(BASE_URL, '/login/')
    
    # Сначала получаем страницу входа для получения csrf токена
    response = self.session.get(login_url)
    if not response:
        logger.error("Не удалось загрузить страницу входа")
        return False
    
    soup = BeautifulSoup(response.text, 'html.parser')
    
    # Ищем csrf токен
    csrf_token = None
    csrf_input = soup.find('input', {'name': 'csrf_token'})
    if csrf_input:
        csrf_token = csrf_input.get('value')
    
    # Данные для входа
    login_data = {
        'user_login': LOGIN_EMAIL,
        'password': LOGIN_PASSWORD,
        'remember_me': 'Y',
    }
    
    if csrf_token:
        login_data['csrf_token'] = csrf_token
    
    # Отправляем запрос на авторизацию
    response = self.session.post(login_url, data=login_data)
    
    if response and 'profile' in response.url.lower():
        logger.info("Авторизация успешна")
        return True
    else:
        logger.error("Ошибка авторизации")
        return False

# 3. Добавьте парсинг цены в метод parse_product (после парсинга названия):

# Цена (только для авторизованных пользователей)
price = "Не указана"
price_elem = soup.find('span', class_='ty-price-num')
if not price_elem:
    price_elem = soup.find('span', class_=re.compile(r'price', re.I))

if price_elem:
    price_text = price_elem.get_text(strip=True)
    # Очищаем от символов валюты и пробелов
    price = price_text.replace('₽', '').replace(' ', '').strip()
    logger.debug(f"Найдена цена: {price}")

# Добавляем цену в product_data:
product_data['Цена'] = price

# 4. Измените метод run() - добавьте вызов login() в начало:

def run(self):
    """Запуск парсера"""
    logger.info("=" * 50)
    logger.info("СТАРТ ПАРСЕРА TECHNOSUCCESS.RU")
    logger.info(f"Режим: ...")
    logger.info("=" * 50)
    
    # АВТОРИЗАЦИЯ (если нужны цены)
    if LOGIN_EMAIL and LOGIN_PASSWORD:
        if not self.login():
            logger.warning("Продолжаем без авторизации. Цены не будут доступны.")
    
    # ... остальной код ...

# ============ КОНЕЦ КОДА ============


# АЛЬТЕРНАТИВНЫЙ МЕТОД: Использование cookies

"""
Если авторизация через форму не работает, можно использовать готовые cookies.

1. Авторизуйтесь на сайте через браузер
2. Откройте DevTools (F12)
3. Перейдите в Application -> Cookies
4. Скопируйте значения нужных cookies (обычно PHPSESSID или sid_customer)
5. Добавьте их в парсер:
"""

# В __init__ метод добавьте:
def __init__(self):
    self.session = requests.Session()
    self.session.headers.update({...})
    
    # Добавляем cookies для авторизации
    self.session.cookies.set('PHPSESSID', 'your_session_id_here')
    self.session.cookies.set('sid_customer', 'your_customer_sid_here')
    
    # ... остальной код ...


# ПРОВЕРКА АВТОРИЗАЦИИ

"""
Чтобы проверить, что авторизация работает:

1. Добавьте вывод cookies после авторизации:
   logger.info(f"Cookies после авторизации: {self.session.cookies.get_dict()}")

2. Проверьте, что на странице товара отображается цена:
   - Откройте любой товар в браузере с авторизацией
   - Найдите элемент с ценой (Inspect Element)
   - Убедитесь, что в parse_product() используется правильный селектор

3. Протестируйте на одном товаре перед полным парсингом
"""


# ПРИМЕР ПОЛНОГО КОДА С АВТОРИЗАЦИЕЙ

"""
Полный пример файла с авторизацией можно найти в parser_with_auth.py.example

Для использования:
1. Скопируйте parser_with_auth.py.example в parser_with_auth.py
2. Добавьте свои учетные данные в LOGIN_EMAIL и LOGIN_PASSWORD
3. Запустите: python parser_with_auth.py
"""
