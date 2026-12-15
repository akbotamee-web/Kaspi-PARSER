import os
import threading
from flask import Flask, render_template, send_file, redirect, url_for, flash
from main import fetch_all_products, save_to_excel, CATEGORY_URL, CitySelectionRequiredError

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "kaspi-parser-secret")

OUTPUT_FILE = os.environ.get("OUTPUT_FILE", "kaspi_smartphones.xlsx")
is_running = False
status = "Парсер іске қосуға дайын."
lock = threading.Lock()


def run_parser():
    global is_running, status

    try:
        status = "Kaspi.kz сайтынан тауарлар жиналып жатыр..."
        products, pages, challenge = fetch_all_products(CATEGORY_URL)

        if challenge:
            status = "Kaspi.kz қауіпсіздік тексеруін көрсетті. Парсер тоқтатылды."
        elif not products:
            status = f"Тауарлар табылмады. Өңделген беттер: {pages}."
        else:
            save_to_excel(products, OUTPUT_FILE)
            status = f"Дайын! {len(products)} тауар жиналды. Беттер: {pages}."

    except CitySelectionRequiredError:
        status = "Алматы қаласын таңдау қажет болды."
    except Exception as error:
        status = f"Қате: {error}"
    finally:
        with lock:
            is_running = False


@app.route("/")
def index():
    return render_template(
        "index.html",
        status=status,
        is_running=is_running,
        file_exists=os.path.exists(OUTPUT_FILE)
    )


@app.route("/start", methods=["POST"])
def start():
    global is_running, status

    with lock:
        if not is_running:
            is_running = True
            status = "Парсер іске қосылып жатыр..."
            threading.Thread(target=run_parser, daemon=True).start()

    return redirect(url_for("index"))


@app.route("/download")
def download():
    if not os.path.exists(OUTPUT_FILE):
        return "Excel файлы әлі дайын емес.", 404

    return send_file(OUTPUT_FILE, as_attachment=True)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
