"""Flask interface for the existing Kaspi product scraper."""

from datetime import datetime
from hashlib import sha256
import logging
import os
from pathlib import Path
from threading import Lock, Thread

from flask import Flask, jsonify, render_template, send_file
from openpyxl import load_workbook
from playwright.sync_api import Error as PlaywrightError

from main import (
	CATEGORY_URL,
	OUTPUT_FILE,
	CitySelectionRequiredError,
	fetch_all_products,
	save_to_excel,
)

app = Flask(__name__)
logger = logging.getLogger(__name__)
_state_lock = Lock()
_state: dict[str, object] = {
	"status": "idle",
	"count": 0,
	"pages_processed": 0,
	"products": [],
	"challenge_detected": False,
	"download_available": False,
	"message": "Нажмите кнопку, чтобы запустить сбор товаров.",
}


def _run_parser() -> None:
	"""Run the existing parser and publish its result for the web interface."""
	try:
		products, pages_processed, challenge_detected = fetch_all_products(CATEGORY_URL)
		download_available = False
		if products:
			save_to_excel(products, OUTPUT_FILE)
			download_available = True

		if challenge_detected:
			message = (
				"Kaspi показал проверку или ограничение. Сбор остановлен без "
				"попыток обхода защиты."
			)
			status = "warning"
		elif products:
			message = "Сбор завершён. Excel-файл готов к скачиванию."
			status = "completed"
		else:
			message = "Товары не найдены, Excel-файл не создан."
			status = "completed"

		result = {
			"status": status,
			"count": len(products),
			"pages_processed": pages_processed,
			"products": products,
			"challenge_detected": challenge_detected,
			"download_available": download_available,
			"message": message,
		}
	except CitySelectionRequiredError:
		result = {
			"status": "error",
			"count": 0,
			"pages_processed": 0,
			"products": [],
			"challenge_detected": False,
			"download_available": False,
			"message": "Не удалось автоматически выбрать город Алматы.",
		}
	except PlaywrightError:
		logger.exception("Playwright failed while collecting Kaspi products")
		result = {
			"status": "error",
			"count": 0,
			"pages_processed": 0,
			"products": [],
			"challenge_detected": False,
			"download_available": False,
			"message": "Не удалось открыть Kaspi в Chromium. Проверьте логи приложения.",
		}
	except (OSError, ValueError):
		logger.exception("Could not save Kaspi results")
		result = {
			"status": "error",
			"count": 0,
			"pages_processed": 0,
			"products": [],
			"challenge_detected": False,
			"download_available": False,
			"message": "Не удалось сохранить Excel-файл. Проверьте логи приложения.",
		}
	except Exception:
		logger.exception("Unexpected error while collecting Kaspi products")
		result = {
			"status": "error",
			"count": 0,
			"pages_processed": 0,
			"products": [],
			"challenge_detected": False,
			"download_available": False,
			"message": "Во время сбора произошла ошибка. Проверьте логи приложения.",
		}

	with _state_lock:
		_state.update(result)


@app.get("/")
def index():
	return render_template("index.html")


@app.post("/api/run")
def start_parsing():
	with _state_lock:
		if _state["status"] == "running":
			return jsonify(_state), 409
		_state.update(
			{
				"status": "running",
				"count": 0,
				"pages_processed": 0,
				"products": [],
				"challenge_detected": False,
				"download_available": False,
				"message": "Парсер запущен. Это может занять несколько минут.",
			}
		)

	try:
		Thread(target=_run_parser, daemon=True).start()
	except RuntimeError:
		logger.exception("Could not start parser thread")
		with _state_lock:
			_state.update(
				{
					"status": "error",
					"message": "Не удалось запустить парсер. Проверьте логи приложения.",
				}
			)
		return jsonify(_state), 500

	return jsonify(_state), 202


@app.get("/api/status")
def parsing_status():
	with _state_lock:
		return jsonify(_state)


@app.get("/download")
def download_results():
	with _state_lock:
		if not _state["download_available"]:
			return jsonify({"message": "Готовый Excel-файл пока недоступен."}), 404

	output_path = Path(OUTPUT_FILE).resolve()
	if not output_path.is_file():
		logger.error("Excel file is missing: %s", output_path)
		return jsonify({"message": "Файл результата не найден на сервере."}), 404

	file_stat = output_path.stat()
	workbook = load_workbook(output_path, read_only=True, data_only=True)
	try:
		row_count = max((workbook.active.max_row or 0) - 1, 0)
	finally:
		workbook.close()

	response = send_file(
		output_path,
		as_attachment=True,
		download_name="kaspi_smartphones.xlsx",
		mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
		conditional=False,
	)
	response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
	response.headers["Pragma"] = "no-cache"
	response.headers["Expires"] = "0"
	response.headers["X-Kaspi-Excel-Path"] = str(output_path)
	response.headers["X-Kaspi-Excel-Modified"] = datetime.fromtimestamp(
		file_stat.st_mtime
	).astimezone().isoformat()
	response.headers["X-Kaspi-Excel-Rows"] = str(row_count)
	response.headers["X-Kaspi-Excel-SHA256"] = sha256(output_path.read_bytes()).hexdigest()
	return response


if __name__ == "__main__":
	app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "5000")))
