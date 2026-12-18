FROM python:3.13-slim-trixie

# Liberation Sans hərflərin eninə görə Arial ilə eynidir
RUN apt-get update \
 && apt-get install -y --no-install-recommends libreoffice-writer-nogui fonts-liberation fontconfig \
 && rm -rf /var/lib/apt/lists/*
COPY docker/fonts.conf /etc/fonts/local.conf
RUN fc-cache -f

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY *.py ./
COPY static ./static

RUN useradd --create-home --uid 10001 akt && mkdir /data && chown akt:akt /data
USER akt
ENV AKT_DATA=/data AKT_HOST=0.0.0.0 PYTHONUNBUFFERED=1 PYTHONDONTWRITEBYTECODE=1
VOLUME /data
EXPOSE 5050
HEALTHCHECK --interval=30s --timeout=5s --start-period=20s \
  CMD ["python", "-c", "import urllib.request as u; u.urlopen('http://127.0.0.1:5050/healthz', timeout=4)"]
CMD ["python", "server.py"]
