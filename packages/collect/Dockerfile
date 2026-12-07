FROM node:26.13.1-bookworm-slim@sha256:5df79989ed685e09f0a98019db4cebfb22fb9df1a53c0161664a011f7ff6b0f1

LABEL org.opencontainers.image.base.name="docker.io/library/node:26.13.1-bookworm-slim" \
      org.opencontainers.image.base.digest="sha256:5df79989ed685e09f0a98019db4cebfb22fb9df1a53c0161664a011f7ff6b0f1"

COPY docker/debian.sources /etc/apt/sources.list.d/debian.sources
RUN apt-get -o Acquire::Retries=3 update -o APT::Update::Error-Mode=any \
    && apt-get -o Acquire::Retries=3 install -y --no-install-recommends \
      ca-certificates \
      fontconfig=2.14.1-4 \
      libreoffice-impress=4:7.4.7-1+deb12u14 \
      poppler-utils=22.12.0-2+deb12u3 \
      python3=3.11.2-1+b1 \
      python3-defusedxml=0.7.1-2 \
      python3-lxml=4.9.2-1+deb12u1 \
      python3-pil=9.4.0-1.1+deb12u1 \
      python3-venv=3.11.2-1+b1 \
      python3.11=3.11.2-6+deb12u9 \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /opt/pptxbench
ENV FONTCONFIG_FILE=/opt/pptxbench/fonts.conf \
    PATH=/opt/pptxbench/python/bin:$PATH \
    PYTHONDONTWRITEBYTECODE=1 \
    LC_ALL=C.UTF-8 \
    TZ=UTC

COPY docker/requirements.txt ./
RUN python3 -m venv --system-site-packages python \
    && python -m pip install --disable-pip-version-check --no-cache-dir \
      --only-binary=:all: --no-deps --require-hashes -r requirements.txt
COPY docker/package.json docker/package-lock.json ./
RUN npm ci --omit=dev --no-audit --no-fund
COPY docker/fonts.conf ./
COPY docker/fonts/ ./fonts/
RUN fc-cache -f
COPY vendor/pptx/ ./vendor/pptx/
COPY vendor/ppt-master/ ./vendor/ppt-master/

USER node
