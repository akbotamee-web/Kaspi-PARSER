import os
import threading
from datetime import datetime, timedelta, timezone
from pathlib import Path

from flask import Flask, abort, redirect, render_template, request, send_file, url_for

from main import (
    ARCHIVE_FILE,
    CATEGORY_URL,
    CitySelectionRequiredError,
    fetch_all_products,
    fetch_demo_products,
    save_to_excel,
)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "kaspi-parser-secret")

OUTPUT_FILE = os.environ.get("OUTPUT_FILE", "kaspi_smartphones.xlsx")
DEMO_OUTPUT_FILE = os.environ.get(
    "DEMO_OUTPUT_FILE", str(Path(OUTPUT_FILE).resolve().parent / "demo_smartphones.xlsx")
)
KZ_TIME = timezone(timedelta(hours=5))

# Файлы, которые можно скачать: ключ -> (путь, подпись в интерфейсе)
FILES = {
    "kaspi": (OUTPUT_FILE, "Kaspi.kz — соңғы сәтті жинау"),
    "archive": (ARCHIVE_FILE, "Kaspi.kz — архив (бұрын жиналған)"),
    "demo": (DEMO_OUTPUT_FILE, "Демо-дереккөз (DummyJSON)"),
}

is_running = False
status = "Парсер іске қосуға дайын. Дереккөзді таңдаңыз."
lock = threading.Lock()


def run_parser(source: str):
    global is_running, status

    try:
        if source == "demo":
            status = "Демо-дереккөзден смартфондар жиналып жатыр..."
            products = fetch_demo_products()
            if products:
                save_to_excel(products, DEMO_OUTPUT_FILE)
                status = f"Дайын! Демо-дереккөзден {len(products)} тауар жиналды."
            else:
                status = "Демо-дереккөз бос жауап қайтарды."
        else:
            status = "Kaspi.kz сайтынан тауарлар жиналып жатыр..."
            products, pages, challenge = fetch_all_products(CATEGORY_URL)

            if challenge:
                status = (
                    "Kaspi.kz бұл сервердің сұранысын шектеді (HTTP 429 немесе тексеру беті). "
                    "Бұл код қатесі емес, сервердің IP-мекенжайына қатысты шектеу. "
                    "Демо-дереккөзді таңдаңыз немесе бұрын жиналған Excel файлын жүктеңіз."
                )
            elif not products:
                status = f"Тауарлар табылмады. Өңделген беттер: {pages}."
            else:
                save_to_excel(products, OUTPUT_FILE)
                status = f"Дайын! Kaspi.kz-тен {len(products)} тауар жиналды. Беттер: {pages}."

    except CitySelectionRequiredError:
        status = "Алматы қаласын таңдау қажет болды."
    except Exception as error:
        status = f"Қате: {error}"
    finally:
        with lock:
            is_running = False


def available_files():
    """Список файлов для скачивания. Архив показываем, только если свежего Kaspi-файла нет."""
    result = []
    kaspi_exists = os.path.exists(OUTPUT_FILE)
    for key, (path, label) in FILES.items():
        if not os.path.exists(path):
            continue
        if key == "archive" and (kaspi_exists or os.path.abspath(path) == os.path.abspath(OUTPUT_FILE)):
            continue
        updated = None
        if key != "archive":
            updated = datetime.fromtimestamp(os.path.getmtime(path), KZ_TIME).strftime("%d.%m.%Y %H:%M")
        result.append({"key": key, "label": label, "updated": updated})
    return result


@app.route("/")
def index():
    return render_template(
        "index.html",
        status=status,
        is_running=is_running,
        files=available_files(),
    )


@app.route("/start", methods=["POST"])
def start():
    global is_running, status

    source = request.form.get("source", "kaspi")
    if source not in ("kaspi", "demo"):
        source = "kaspi"

    with lock:
        if not is_running:
            is_running = True
            status = "Парсер іске қосылып жатыр..."
            threading.Thread(target=run_parser, args=(source,), daemon=True).start()

    return redirect(url_for("index"))


@app.route("/download")
@app.route("/download/<key>")
def download(key: str = "kaspi"):
    if key not in FILES:
        abort(404)
    path, _ = FILES[key]
    if key == "kaspi" and not os.path.exists(path) and os.path.exists(ARCHIVE_FILE):
        path = ARCHIVE_FILE
    if not os.path.exists(path):
        return "Excel файлы әлі дайын емес.", 404

    download_name = "demo_smartphones.xlsx" if key == "demo" else "kaspi_smartphones.xlsx"
    return send_file(path, as_attachment=True, download_name=download_name)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
