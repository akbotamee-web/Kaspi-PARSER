FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
	PYTHONUNBUFFERED=1 \
	PIP_NO_CACHE_DIR=1 \
	OUTPUT_FILE=/app/data/kaspi_smartphones.xlsx

WORKDIR /app

COPY requirements.txt .
RUN python -m pip install --upgrade pip \
	&& python -m pip install -r requirements.txt \
	&& python -m playwright install --with-deps chromium

COPY . .
RUN mkdir -p /app/data

EXPOSE 5000

CMD ["gunicorn", "--bind", "0.0.0.0:5000", "--workers", "1", "--threads", "4", "--timeout", "0", "app:app"]
