FROM python:3.12-slim
RUN pip install --no-cache-dir openpyxl requests
COPY import.py /app/import.py
WORKDIR /app
ENTRYPOINT ["python3", "/app/import.py"]
