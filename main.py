"""Сбор доступных карточек смартфонов Kaspi.kz в Excel."""

import os
import re
from pathlib import Path
from urllib.parse import urljoin, urlsplit, urlunsplit

import pandas as pd
from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup, Tag


CATEGORY_URL = "https://kaspi.kz/shop/c/smartphones/"
OUTPUT_FILE = Path(os.environ.get("OUTPUT_FILE", "kaspi_smartphones.xlsx"))
if not OUTPUT_FILE.is_absolute():
	OUTPUT_FILE = Path(__file__).resolve().parent / OUTPUT_FILE
OUTPUT_FILE = str(OUTPUT_FILE.resolve())
PRODUCT_PATH = re.compile(r"/shop/p/")
PRICE_PATTERN = re.compile(r"(\d[\d\s\u00a0\u202f]*)\s*(?:₸|тг)", re.IGNORECASE)
PRODUCT_LINK_SELECTOR = 'a[href*="/shop/p/"]'
PRODUCT_CARD_SELECTOR = ".item-card"
PRODUCT_WAIT_TIMEOUT = 15_000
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
	"""Собирает товары со страниц категории, переходя кнопкой пагинации."""
	unique_products: dict[str, dict[str, object]] = {}
	pages_processed = 0
	challenge_detected = False

	with sync_playwright() as playwright:
		browser = playwright.chromium.launch(headless=True)
		try:
			page = browser.new_page(viewport={"width": 1365, "height": 900})
			page.route("**/*", route_nonessential_resources)
			page.goto(url, wait_until="domcontentloaded", timeout=30_000)
			city_dialog = page.locator(CITY_DIALOG_SELECTOR)
			try:
				city_dialog.wait_for(state="visible", timeout=CITY_DIALOG_APPEAR_TIMEOUT)
			except PlaywrightTimeoutError:
				pass
			if city_dialog.is_visible():
				city_link = city_dialog.get_by_text(CITY_NAME, exact=True)
				if not city_link.count():
					raise CitySelectionRequiredError
				try:
					city_link.click(timeout=5_000)
					page.wait_for_url("**?c=750000000", timeout=CITY_SELECTION_TIMEOUT)
					city_dialog.wait_for(state="hidden", timeout=CITY_SELECTION_TIMEOUT)
				except PlaywrightTimeoutError as error:
					raise CitySelectionRequiredError from error
			try:
				page.locator(PRODUCT_LINK_SELECTOR).first.wait_for(
					state="visible", timeout=PRODUCT_WAIT_TIMEOUT
				)
			except PlaywrightTimeoutError:
				pass

			while True:
				page_text = page.locator("body").inner_text(timeout=5_000)
				if is_protection_challenge(page_text):
					challenge_detected = True
					break

				page_products = parse_products(page.content())
				pages_processed += 1
				new_products = 0
				for product in page_products:
					product_url = str(product["Ссылка"])
					if product_url not in unique_products:
						unique_products[product_url] = product
						new_products += 1

				print(
					f"Обработана страница {pages_processed}: добавлено {new_products} товаров, "
					f"всего уникальных товаров: {len(unique_products)}."
				)

				next_page = page.locator(PAGINATION_SELECTOR).filter(
					has_text=NEXT_PAGE_TEXT
				)
				if not next_page.count():
					break

				next_control = next_page.last
				if "_disabled" in (next_control.get_attribute("class") or "").split():
					break

				active_page = page.locator(f"{PAGINATION_SELECTOR}._active")
				if not active_page.count():
					print("Не удалось определить текущую страницу. Парсер остановлен.")
					break
				current_page_number = active_page.inner_text().strip()

				try:
					page.locator(".pagination").scroll_into_view_if_needed(timeout=5_000)
					next_control.click(timeout=5_000)
					page.wait_for_function(
						"""previous_page => {
							const active = document.querySelector(".pagination__el._active");
							return active && active.innerText.trim() !== previous_page;
						}""",
						arg=current_page_number,
						timeout=PAGE_CHANGE_TIMEOUT,
					)
				except PlaywrightTimeoutError:
					page_text = page.locator("body").inner_text(timeout=5_000)
					if is_protection_challenge(page_text):
						challenge_detected = True
					else:
						print("Следующая страница не открылась. Парсер остановлен.")
					break
		finally:
			browser.close()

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


def save_to_excel(products: list[dict[str, object]], filename: str = OUTPUT_FILE) -> None:
	"""Сохраняет список товаров в Excel."""
	dataframe = pd.DataFrame(products, columns=["Название", "Цена, ₸", "Ссылка", "Бренд"])
	dataframe.to_excel(filename, index=False, engine="openpyxl")


def main() -> None:
	try:
		products, pages_processed, challenge_detected = fetch_all_products(CATEGORY_URL)
	except CitySelectionRequiredError:
		print("Не удалось автоматически выбрать Алматы. Парсер остановлен.")
		return
	except PlaywrightError as error:
		print(f"Не удалось открыть страницу в Playwright: {error}")
		print("Установите Chromium командой: python -m playwright install chromium")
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
