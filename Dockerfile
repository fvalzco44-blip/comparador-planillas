# Publicación web (Railway): arma el HTML y levanta el servidor del comparador.
FROM python:3.12-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
RUN python generar_app.py --sin-datos --salida /srv/index.html
CMD ["sh", "-c", "gunicorn --bind 0.0.0.0:${PORT:-8080} --workers 2 --timeout 120 servidor:app"]
