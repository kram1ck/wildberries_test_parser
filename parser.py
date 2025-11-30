import json
import asyncio
import httpx
import pandas as pd
import re
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time

QUERY = "пальто из натуральной шерсти"
MAX_PAGES = 100
SEMAPHORE_MAX_CONN = 10
PRECISION = 10
try:
    from headers import HEADERS as BASE_HEADERS
except ImportError:
    BASE_HEADERS = {}

# Глобальная переменная для headers, которая будет обновлена с cookies из браузера
HEADERS = BASE_HEADERS.copy()


def get_cookies_from_browser(query: str) -> str:
    print(f"Открываем браузер для получения cookies по запросу: {query}")
    
    chrome_options = Options()
    chrome_options.add_argument('--headless')
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)
    chrome_options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
    
    driver = None
    try:
        driver = webdriver.Chrome(options=chrome_options)
        search_url = f"https://www.wildberries.ru/catalog/0/search.aspx?search={query}"
        
        print(f"Переходим на страницу: {search_url}")
        driver.get(search_url)
        
        try:
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            time.sleep(2)
        except Exception as e:
            print(f"Предупреждение: страница загрузилась, но некоторые элементы не найдены: {e}")
        
        cookies = driver.get_cookies()
        cookie_string = "; ".join([f"{cookie['name']}={cookie['value']}" for cookie in cookies])
        
        print(f"Получено {len(cookies)} cookies")
        return cookie_string
        
    except Exception as e:
        print(f"Ошибка при получении cookies из браузера: {e}")
        print("Используем cookies из headers.py")
        return BASE_HEADERS.get("cookie", "")
    finally:
        if driver:
            driver.quit()
            print("Браузер закрыт")


def update_headers_with_cookies(cookies: str) -> dict:
    updated_headers = BASE_HEADERS.copy()
    updated_headers["cookie"] = cookies
    return updated_headers


def clean_text(text: str) -> str:
    """Очищает текст от HTML тегов и переносов строк, возвращает чистый текст"""
    if not text or not isinstance(text, str):
        return ""
    
    text = re.sub(r'<[^>]+>', '', text)
    text = text.replace('\n', ' ').replace('\r', ' ').replace('\t', ' ')
    text = re.sub(r'\s+', ' ', text)
    text = text.strip()
    
    return text

def write_to_json(file: str, products: list):
    with open(file, "w", encoding="utf-8") as f:
        json.dump(products, f, ensure_ascii=False, indent=2)

def write_to_excel(file: str, products: list):
    if not products:
        print("Нет данных для экспорта в Excel")
        return
    
    all_characteristics = set()
    for prod in products:
        characteristics = prod.get("characteristics")
        if characteristics and isinstance(characteristics, dict):
            all_characteristics.update(characteristics.keys())
    
    all_characteristics = sorted(all_characteristics)
    
    excel_data = []
    for prod in products:
        row = {}
        
        row["Ссылка"] = prod.get("link")
        row["Артикул"] = prod.get("article")
        row["Название"] = prod.get("name")
        row["Цена"] = prod.get("price")
        row["Остатки"] = prod.get("remaining")
        row["Рейтинг"] = prod.get("rating")
        row["Отзывы"] = prod.get("feedbacks")
        row["Продавец"] = prod.get("seller")
        row["ID продавца"] = prod.get("seller_id")
        
        # Очищаем описание от HTML и переносов строк
        description = prod.get("description")
        if description:
            row["Описание"] = clean_text(str(description))[0:100]
        else:
            row["Описание"] = None
        
        sizes = prod.get("sizes")
        if sizes:
            row["Размеры"] = ", ".join(str(s) for s in sizes) if isinstance(sizes, list) else str(sizes)
        else:
            row["Размеры"] = None
        
        images = prod.get("images")
        if images:
            row["Изображения"] = ", ".join(str(img) for img in images) if isinstance(images, list) else str(images)
        else:
            row["Изображения"] = None
        
        characteristics = prod.get("characteristics")
        if characteristics and isinstance(characteristics, dict):
            for char_name in all_characteristics:
                row[char_name] = characteristics.get(char_name, None)
        else:
            for char_name in all_characteristics:
                row[char_name] = None
        
        description = prod.get("description")
        if description:
            row["Описание"] = clean_text(str(description))[0:100]
        else:
            row["Описание"] = None

        excel_data.append(row)


    
    df = pd.DataFrame(excel_data)
    try:
        # Используем ExcelWriter для более надежной записи больших файлов
        with pd.ExcelWriter(file, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Sheet1')
        
        print(f"Данные успешно экспортированы в {file}")
        # print(f"Создано {len(all_characteristics)} столбцов для характеристик")
        print(f"Всего строк: {len(df)}")
    except Exception as e:
        print(f"Ошибка при экспорте в Excel:", e)
        import traceback
        traceback.print_exc()

async def parse_products_page(client: httpx.AsyncClient, page: int) -> tuple[list[dict], bool]:
    main_url = f"https://www.wildberries.ru/__internal/search/exactmatch/ru/common/v18/" \
        "search?ab_testing=false" \
        "&ab_testing=false" \
        "&appType=1" \
        "&curr=rub" \
        "&dest=12358357" \
        "&hide_dtype=9;11" \
        "&inheritFilters=false" \
        "&lang=ru" \
        "&mdg=4" \
        f"&query={QUERY}" \
        "&resultset=catalog" \
        "&sort=popular" \
        "&spp=30" \
        "&suppressSpellcheck=false" \
        f"&page={page}"

    products = []
    try:
        r = await client.get(url=main_url, headers=HEADERS, timeout=10.0)
        
        if r.status_code != 200:
            print(f"Получен статус {r.status_code} на странице {page}. Останавливаем парсинг.")
            return products, False
        
        data = r.json()
        
        if "products" not in data or len(data["products"]) == 0:
            print(f"Страница {page}: товаров не найдено. Останавливаем парсинг.")
            return products, False
        
        for prod in data["products"]:
            try:
                result = {
                    "link": None,
                    "article": None,
                    "name": None,
                    "price": None,
                    "sizes": None,
                    "remaining": None,
                    "rating": None,
                    "feedbacks": None
                }
                result["link"] = f"https://www.wildberries.ru/catalog/{prod.get("id")}/detail.aspx"
                result["article"] = prod.get("id")
                result["name"] = prod.get("name")

                sizes = prod.get("sizes")
                result["price"] = sizes[0]["price"]["product"] // 100 
                result["sizes"] = [size.get("name") for size in sizes]

                remain = int(prod.get("totalQuantity"))
                result["remaining"] = remain if remain <= 50 else None
                result["rating"] = prod.get("reviewRating")
                result["feedbacks"] = prod.get("nmFeedbacks")
            except Exception as e:
                print(f"Ошибка при заполнении данных (страница {page}):", e)
                continue
            else:
                products.append(result)
        
        return products, True
    except (httpx.HTTPStatusError) as e:
        print(f"HTTP ошибка на странице {page}: {e}. Останавливаем парсинг.")
    except Exception as e:
        print(f"Ошибка при чтении данных страницы {page}: {e}. Останавливаем парсинг.")
    return products, False

async def parse_products_data(client: httpx.AsyncClient) -> list[dict]:
    print("Начинаем обработку страниц...")
    
    all_products = []
    page = 1
    
    while page <= MAX_PAGES:
        print(f"Обрабатываем страницу {page}...")
        page_products, success = await parse_products_page(client, page)
        
        if not success:
            print(f"Остановка парсинга на странице {page}")
            break
        
        if len(page_products) == 0:
            print(f"Страница {page} пустая. Останавливаем парсинг.")
            break
        
        all_products.extend(page_products)
        print(f"Страница {page}: получено {len(page_products)} товаров (всего: {len(all_products)})")
        
        page += 1
    
    print(f"Всего получено {len(all_products)} товаров с {page - 1} страниц")
    return all_products

def make_product_basket(nm_id):
    nm_id = int(nm_id)
    vol = nm_id // 100000

    if 0 <= vol <= 143:
        host = 1
    elif 144 <= vol <= 287:
        host = 2
    elif 288 <= vol <= 431:
        host = 3
    elif 432 <= vol <= 719:
        host = 4
    elif 720 <= vol <= 1007:
        host = 5
    elif 1008 <= vol <= 1061:
        host = 6
    elif 1062 <= vol <= 1115:
        host = 7
    elif 1116 <= vol <= 1169:
        host = 8
    elif 1170 <= vol <= 1313:
        host = 9
    elif 1314 <= vol <= 1601:
        host = 10
    elif 1602 <= vol <= 1655:
        host = 11
    elif 1656 <= vol <= 1919:
        host = 12
    elif 1920 <= vol <= 2045:
        host = 13
    elif 2046 <= vol <= 2189:
        host = 14
    elif 2190 <= vol <= 2405:
        host = 15
    elif 2406 <= vol <= 2621:
        host = 16
    elif 2622 <= vol <= 2837:
        host = 17
    elif 2838 <= vol <= 3053:
        host = 18
    elif 3054 <= vol <= 3269:
        host = 19
    elif 3270 <= vol <= 3485:
        host = 20
    elif 3486 <= vol <= 3701:
        host = 21
    elif 3702 <= vol <= 3917:
        host = 22
    elif 3918 <= vol <= 4133:
        host = 23
    elif 4134 <= vol <= 4349:
        host = 24
    elif 4350 <= vol <= 4565:
        host = 25
    elif 4566 <= vol <= 4781:
        host = 26
    elif 4782 <= vol <= 4997:
        host = 27
    elif 4998 <= vol <= 5213:
        host = 28
    elif 5214 <= vol <= 5429:
        host = 29
    elif 5430 <= vol <= 5645:
        host = 30
    elif 5646 <= vol <= 5861:
        host = 31
    elif 5862 <= vol <= 6077:
        host = 32
    elif 6078 <= vol <= 6293:
        host = 33
    elif 6294 <= vol <= 6509:
        host = 34
    elif 6510 <= vol <= 6725:
        host = 35
    elif 6726 <= vol <= 6941:
        host = 36
    elif 6942 <= vol <= 7157:
        host = 37
    elif 7158 <= vol <= 7373:
        host = 38
    elif 7374 <= vol <= 7589:
        host = 39
    elif 7590 <= vol <= 7805:
        host = 40
    elif 7806 <= vol <= 8021:
        host = 41
    elif 8022 <= vol <= 8237:
        host = 42
    elif 8238 <= vol <= 8453:
        host = 43
    elif 8454 <= vol <= 8669:
        host = 44
    elif 8670 <= vol <= 8885:
        host = 45
    elif 8886 <= vol <= 9101:
        host = 46
    elif 9102 <= vol <= 9317:
        host = 47
    elif 9318 <= vol <= 9533:
        host = 48
    elif 9534 <= vol <= 9749:
        host = 49
    elif 9750 <= vol <= 9965:
        host = 50
    elif 9966 <= vol <= 10181:
        host = 51
    elif 10182 <= vol <= 10397:
        host = 52
    elif 10398 <= vol <= 10613:
        host = 53
    return host

async def parse_additional_data(client: httpx.AsyncClient, article: str, precision: int) -> dict | None:
    basket = make_product_basket(article)
    vol_part = article[0:len(article)-5]
    part_part = article[0:len(article)-3]
    
    urls_stack = [
        f"https://basket-{basket:02d}.wbbasket.ru/vol{vol_part}/part{part_part}/{article}",
    ]
    for i in range(1, precision + 1):
        if basket + i <= 53:
            urls_stack.append(f"https://basket-{(basket+i):02d}.wbbasket.ru/vol{vol_part}/part{part_part}/{article}")
        if basket - i >= 1:
            urls_stack.append(f"https://basket-{(basket-i):02d}.wbbasket.ru/vol{vol_part}/part{part_part}/{article}")

    for url in urls_stack:
        card = f"{url}/info/ru/card.json"
        result = await fetch_card_data(client, card, url)
        if result:
            return result
    return None
    
async def fetch_card_data(client: httpx.AsyncClient, card_url: str, base_url: str, max_retries: int = 2) -> dict | None:
    for attempt in range(max_retries + 1):
        try:
            r = await client.get(url=card_url, timeout=8.0)
            if r.status_code != 200:
                if attempt < max_retries:
                    await asyncio.sleep(0.5)
                    continue
                return None
            
            response = r.json()
            
            result = {
                "images": None,
                "description": None,
                "characteristics": {}
            }

            count_images = response["media"]["photo_count"]
            result["images"] = [f"{base_url}/images/big/{i}.webp" for i in range(1, count_images+1)]
            
            # Очищаем описание от HTML и переносов строк при получении
            description = response.get("description")
            if description:
                result["description"] = clean_text(str(description))
            else:
                result["description"] = None
            if response.get("options"):
                for option in response["options"]:
                    result["characteristics"].update({option["name"]: option["value"]})
            return result
        except (httpx.TimeoutException, httpx.ConnectError, httpx.NetworkError) as e:
            if attempt < max_retries:
                await asyncio.sleep(0.5)
                continue
            return None
        except Exception:
            return None
    return None

async def parse_seller_data(client: httpx.AsyncClient, article: str, max_retries: int = 2) -> dict | None:
    main_url = "https://www.wildberries.ru/__internal/card/cards/v4/" \
        "detail?appType=1" \
        "&curr=rub" \
        "&dest=-3217375" \
        "&spp=30" \
        "&hide_dtype=9%3B11&mdg=4" \
        "&ab_testing=false" \
        "&lang=ru" \
        f"&nm={article}"
    
    for attempt in range(max_retries + 1):
        try:
            r = await client.get(url=main_url, headers=HEADERS, timeout=8.0)
            if r.status_code != 200:
                if attempt < max_retries:
                    await asyncio.sleep(0.5)
                    continue
                return None
            
            response = r.json()
            
            if "products" not in response or len(response["products"]) == 0:
                return None
            
            result = {
                "seller": None,
                "seller_id": None
            }
            result["seller"] = response["products"][0].get("supplier")
            result["seller_id"] = response["products"][0].get("supplierId")
            return result
        except (httpx.TimeoutException, httpx.ConnectError, httpx.NetworkError):
            if attempt < max_retries:
                await asyncio.sleep(0.5)
                continue
            return None
        except Exception:
            return None
    return None


async def process_product(client: httpx.AsyncClient, prod: dict, semaphore: asyncio.Semaphore, precision: int = 10) -> dict:
    async with semaphore:
        article = str(prod["article"])

        seller_task = parse_seller_data(client, article)
        additional_task = parse_additional_data(client, article, precision)

        seller_info, additional = await asyncio.gather(seller_task, additional_task)

        if seller_info:
            prod.update(seller_info)
        if additional:
            prod.update(additional)
            print(f"Загрузили описание товара {article}")
        else:
            print(f"НЕ загрузили описание товара {article}")

        return prod

async def main():
    # Получаем cookies из браузера
    global HEADERS
    cookies = get_cookies_from_browser(QUERY)
    HEADERS = update_headers_with_cookies(cookies)
    print("Cookies обновлены, начинаем парсинг...")
    
    timeout = httpx.Timeout(10.0, connect=5.0)
    limits = httpx.Limits(max_keepalive_connections=10, max_connections=20)
    
    async with httpx.AsyncClient(timeout=timeout, limits=limits) as client:
        products = await parse_products_data(client)
        print(f"Получили {len(products)} товаров!")
        print("Делаем запросы к каждому товару отдельно")
        
        semaphore = asyncio.Semaphore(SEMAPHORE_MAX_CONN)
        
        tasks = [process_product(client, prod, semaphore, PRECISION) for prod in products]
        products = await asyncio.gather(*tasks)
    
    write_to_json("products.json", products)
    print("Записали в JSON файл")
    
    write_to_excel("products.xlsx", products)
    print("Записали в Excel файл")

if __name__ == "__main__":
    asyncio.run(main())
