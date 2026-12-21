FROM python:3.12-slim
WORKDIR /app
RUN apt-get update && apt-get install -y --no-install-recommends libglib2.0-0 libgl1 && rm -rf /var/lib/apt/lists/*
COPY AIService/requirements.txt ./requirements.txt
RUN pip install --no-cache-dir -r requirements.txt
COPY AIService/currency_model.py AIService/main.py ./
COPY models/best_mobilenetv2_currency.keras models/money_prototypes.npz ./models/
EXPOSE 8001
CMD ["sh", "-c", "uvicorn main:app --host 0.0.0.0 --port ${PORT:-8001}"]
