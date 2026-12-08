# Publicación web (Railway): arma el HTML y lo sirve como sitio estático.
FROM python:3.12-slim
WORKDIR /app
COPY . .
RUN python generar_app.py --sin-datos --salida /srv/index.html
CMD ["sh", "-c", "python -m http.server ${PORT:-8080} --directory /srv"]
