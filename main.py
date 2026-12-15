"""Сбор доступных карточек смартфонов Kaspi.kz в Excel."""

import os
import re
from pathlib import Path
from urllib.parse import urljoin, urlsplit, urlunsplit

import pandas as pd
from curl_cffi import requests as curl_requests
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.firefox.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import TimeoutException, WebDriverException
from bs4 import BeautifulSoup, Tag


CATEGORY_URL = "https://kaspi.kz/shop/c/smartphones/"
OUTPUT_FILE = "kaspi_smartphones.xlsx"
# Excel, собранный ранее (на Proxmox) и лежащий в корне репозитория.
# Показывается в интерфейсе как архив, если с сервера Kaspi недоступен.
ARCHIVE_FILE = str(Path(__file__).resolve().parent / "kaspi_smartphones.xlsx")
# Демо-источник: открытый тестовый API для учебных проектов, категория смартфонов.
DEMO_API_URL = os.environ.get(
	"DEMO_API_URL", "https://dummyjson.com/products/category/smartphones"
)
PRODUCT_PATH = re.compile(r"/shop/p/")
PRICE_PATTERN = re.compile(r"(\d[\d\s\u00a0\u202f]*)\s*(?:₸|тг)", re.IGNORECASE)
PRODUCT_LINK_SELECTOR = 'a[href*="/shop/p/"]'
PRODUCT_CARD_SELECTOR = ".item-card"
PRODUCT_WAIT_TIMEOUT = 5_000
PAGINATION_SELECTOR = ".pagination__el"
NEXT_PAGE_TEXT = "Следующая"
CITY_DIALOG_SELECTOR = ".current-location__dialog-wrapper"
CITY_NAME = "Алматы"
CITY_DIALOG_APPEAR_TIMEOUT = 3_000
CITY_SELECTION_TIMEOUT = 15_000
PAGE_CHANGE_TIMEOUT = 15_000


class CitySelectionRequiredError(Exception):
	"""Сигнализирует, что пользователь не выбрал город на сайте."""


def route_nonessential_resources(route) -> None:
	"""Блокирует только изображения, шрифты и медиа, необходимые товарам не являющиеся."""
	if route.request.resource_type in {"image", "font", "media"}:
		route.abort()
	else:
		route.continue_()


def fetch_all_products(url: str) -> tuple[list[dict[str, object]], int, bool]:
    unique_products = {}
    pages_processed = 0
    challenge_detected = False

    try:
        response = curl_requests.get(url, impersonate="chrome", timeout=30)
        print("Kaspi HTTP STATUS:", response.status_code)

        if response.status_code in (403, 429):
            retry_after = response.headers.get("Retry-After", "-")
            print(
                f"Kaspi сұранысты шектеді (HTTP {response.status_code}, "
                f"Retry-After: {retry_after}). Парсер тоқтатылды, қайта сұраныс жіберілмейді."
            )
            return [], 0, True

    except Exception as error:
        print("HTTP сұраныс қатесі:", error)
        return [], 0, False

    options = Options()
    options.add_argument("-headless")
    driver = webdriver.Firefox(options=options)

    try:
        driver.set_window_size(1365, 900)
        driver.set_page_load_timeout(30)
        driver.get(url)

        try:
            WebDriverWait(driver, CITY_DIALOG_APPEAR_TIMEOUT / 1000).until(
                lambda d: any(x.is_displayed() for x in d.find_elements(By.CSS_SELECTOR, CITY_DIALOG_SELECTOR))
            )
        except TimeoutException:
            pass

        dialogs = [x for x in driver.find_elements(By.CSS_SELECTOR, CITY_DIALOG_SELECTOR) if x.is_displayed()]
        if dialogs:
            links = dialogs[0].find_elements(By.XPATH, ".//*[normalize-space(text())='Алматы']")
            if not links:
                raise CitySelectionRequiredError
            links[0].click()
            try:
                WebDriverWait(driver, CITY_SELECTION_TIMEOUT / 1000).until(lambda d: "c=750000000" in d.current_url)
            except TimeoutException as error:
                raise CitySelectionRequiredError from error

        while True:
            page_text = driver.find_element(By.TAG_NAME, "body").text
            if is_protection_challenge(page_text):
                challenge_detected = True
                break

            page_products = parse_products(driver.page_source)
            pages_processed += 1
            new_products = 0
            for product in page_products:
                product_url = str(product["Ссылка"])
                if product_url not in unique_products:
                    unique_products[product_url] = product
                    new_products += 1

            print(f"Обработана страница {pages_processed}: добавлено {new_products} товаров, всего уникальных товаров: {len(unique_products)}.")

            next_pages = [x for x in driver.find_elements(By.CSS_SELECTOR, PAGINATION_SELECTOR) if NEXT_PAGE_TEXT.casefold() in x.text.casefold()]
            if not next_pages:
                break
            next_control = next_pages[-1]
            if "_disabled" in (next_control.get_attribute("class") or "").split():
                break

            active = driver.find_elements(By.CSS_SELECTOR, f"{PAGINATION_SELECTOR}._active")
            if not active:
                print("Не удалось определить текущую страницу. Парсер остановлен.")
                break
            current = active[0].text.strip()

            try:
                pagination = driver.find_elements(By.CSS_SELECTOR, ".pagination")
                if pagination:
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", pagination[0])
                next_control.click()
                WebDriverWait(driver, PAGE_CHANGE_TIMEOUT / 1000).until(
                    lambda d: any(x.text.strip() != current for x in d.find_elements(By.CSS_SELECTOR, f"{PAGINATION_SELECTOR}._active"))
                )
            except TimeoutException:
                if is_protection_challenge(driver.find_element(By.TAG_NAME, "body").text):
                    challenge_detected = True
                else:
                    print("Следующая страница не открылась. Парсер остановлен.")
                break
    finally:
        driver.quit()

    return list(unique_products.values()), pages_processed, challenge_detected


def is_protection_challenge(page_text: str) -> bool:
	"""Распознаёт распространённые сообщения о проверке или блокировке."""
	text = page_text.casefold()
	challenge_phrases = (
		"captcha",
		"подтвердите, что вы не робот",
		"подтвердите что вы не робот",
		"проверка безопасности",
		"access denied",
		"unusual traffic",
	)
	return any(phrase in text for phrase in challenge_phrases)


def normalize_product_url(href: str) -> str:
	"""Убирает параметры и фрагмент, чтобы одинаковые товары совпадали."""
	absolute_url = urljoin(CATEGORY_URL, href)
	parts = urlsplit(absolute_url)
	return urlunsplit((parts.scheme, parts.netloc, parts.path, "", ""))


def find_product_card(link: Tag) -> Tag:
	"""Ищет ближайший блок с этой ссылкой и ценой, не захватывая соседние товары."""
	for parent in link.parents:
		if not isinstance(parent, Tag):
			continue

		product_urls = {
			normalize_product_url(str(anchor.get("href", "")))
			for anchor in parent.find_all("a", href=PRODUCT_PATH)
		}
		if len(product_urls) == 1 and PRICE_PATTERN.search(parent.get_text(" ", strip=True)):
			return parent

	return link


def find_product_link(card: Tag) -> Tag | None:
	"""Находит в карточке ссылку, в которой есть название товара."""
	return next(
		(
			link
			for link in card.find_all("a", href=PRODUCT_PATH)
			if link.get("title") or link.get_text(" ", strip=True)
		),
		None,
	)


def extract_price(text: str) -> int | None:
	"""Возвращает первую цену перед знаком тенге как целое число."""
	match = PRICE_PATTERN.search(text)
	if not match:
		return None
	digits = re.sub(r"\D", "", match.group(1))
	return int(digits) if digits else None


def extract_brand(card: Tag) -> str | None:
	"""Читает бренд только из явно размеченного поля, если оно есть."""
	for element in card.select('[itemprop="brand"], [data-brand]'):
		value = element.get("content") or element.get("data-brand") or element.get_text(" ", strip=True)
		if value:
			return str(value).strip()
	return None


def parse_products(html: str) -> list[dict[str, object]]:
	"""Извлекает товары из ссылок Kaspi и удаляет повторы по URL."""
	soup = BeautifulSoup(html, "html.parser")
	products: list[dict[str, object]] = []
	seen_urls: set[str] = set()
	cards = soup.select(PRODUCT_CARD_SELECTOR)

	if cards:
		card_links = (
			(link, card)
			for card in cards
			if (link := find_product_link(card)) is not None
		)
	else:
		card_links = (
			(link, find_product_card(link))
			for link in soup.find_all("a", href=PRODUCT_PATH)
		)

	for link, card in card_links:
		name = link.get("title") or link.get_text(" ", strip=True)
		product_url = normalize_product_url(str(link.get("href", "")))
		if not name or product_url in seen_urls:
			continue

		price = extract_price(card.get_text(" ", strip=True))
		if price is None:
			continue

		products.append(
			{
				"Название": name,
				"Цена, ₸": price,
				"Ссылка": product_url,
				"Бренд": extract_brand(card) or "",
			}
		)
		seen_urls.add(product_url)

	return products


def fetch_demo_products(url: str = DEMO_API_URL) -> list[dict[str, object]]:
	"""Собирает смартфоны из демо-источника DummyJSON (тестовый API для учебных проектов)."""
	response = curl_requests.get(url, params={"limit": 0}, timeout=30)
	print("Demo HTTP STATUS:", response.status_code)
	response.raise_for_status()

	products: list[dict[str, object]] = []
	for item in response.json().get("products", []):
		products.append(
			{
				"Название": item.get("title", ""),
				"Цена, $": item.get("price"),
				"Ссылка": f"https://dummyjson.com/products/{item.get('id')}",
				"Бренд": item.get("brand") or "",
				"Рейтинг": item.get("rating"),
				"В наличии, шт.": item.get("stock"),
			}
		)
	return products


def save_to_excel(products: list[dict[str, object]], filename: str = OUTPUT_FILE) -> None:
	"""Сохраняет список товаров в Excel. Колонки берутся из данных источника."""
	Path(filename).resolve().parent.mkdir(parents=True, exist_ok=True)
	dataframe = pd.DataFrame(products)
	dataframe.to_excel(filename, index=False, engine="openpyxl")


def main() -> None:
	try:
		products, pages_processed, challenge_detected = fetch_all_products(CATEGORY_URL)
	except CitySelectionRequiredError:
		print("Не удалось автоматически выбрать Алматы. Парсер остановлен.")
		return
	except WebDriverException as error:
		print(f"Не удалось открыть страницу через Selenium: {error}")
		print("Проверьте установку Firefox и Selenium.")
		return

	if challenge_detected:
		print("Сайт показал проверку или ограничение. Останавливаюсь без обхода защиты.")

	if not products:
		print("Товары не найдены, файл Excel не создан.")
		print(f"Обработано страниц: {pages_processed}")
		print("Уникальных товаров: 0")
		return

	try:
		save_to_excel(products)
	except (OSError, PermissionError, ValueError) as error:
		print(f"Не удалось сохранить Excel-файл: {error}")
		return

	print(f"Обработано страниц: {pages_processed}")
	print(f"Уникальных товаров: {len(products)}")
	print(f"Файл Excel: {OUTPUT_FILE}")


if __name__ == "__main__":
	main()
