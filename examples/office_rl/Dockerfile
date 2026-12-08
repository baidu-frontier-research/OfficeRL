FROM python:3.12-slim-bookworm

ARG LIBREOFFICE_VERSION=26.2.4
ARG LIBREOFFICE_BASE_URL=https://download.documentfoundation.org/libreoffice/stable

ENV DEBIAN_FRONTEND=noninteractive \
    HOME=/root \
    LANG=C.UTF-8 \
    LC_ALL=C.UTF-8 \
    PYTHONUTF8=1 \
    PYTHONUNBUFFERED=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1 \
    IS_SANDBOX=1

# ReAct reaches every capability through the stateful Bash tool. Keep the image
# non-interactive and provide explicit discovery, OOXML, rendering, PDF, OCR, and
# font utilities so an episode never needs to install packages. Official TDF DEBs
# also omit the X11/GTK libraries that oosplash still loads, including under
# --headless, on a slim image.
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        bash \
        ca-certificates \
        coreutils \
        curl \
        file \
        findutils \
        fontconfig \
        fonts-crosextra-caladea \
        fonts-crosextra-carlito \
        fonts-dejavu-core \
        fonts-liberation2 \
        fonts-noto-cjk \
        fonts-noto-color-emoji \
        fonts-noto-core \
        git \
        grep \
        gzip \
        jq \
        less \
        libatk-bridge2.0-0 \
        libatk1.0-0 \
        libcairo2 \
        libcups2 \
        libdbus-1-3 \
        libdbus-glib-1-2 \
        libepoxy0 \
        libgdk-pixbuf-2.0-0 \
        libgl1 \
        libglib2.0-0 \
        libgtk-3-0 \
        libice6 \
        libnspr4 \
        libnss3 \
        libpango-1.0-0 \
        libpangocairo-1.0-0 \
        libsm6 \
        libx11-6 \
        libx11-xcb1 \
        libxcomposite1 \
        libxcursor1 \
        libxdamage1 \
        libxext6 \
        libxfixes3 \
        libxi6 \
        libxinerama1 \
        libxml2-utils \
        libxrandr2 \
        libxrender1 \
        libxslt1.1 \
        libxt6 \
        libxxf86vm1 \
        poppler-utils \
        procps \
        qpdf \
        ripgrep \
        sed \
        tar \
        tesseract-ocr \
        tesseract-ocr-chi-sim \
        tesseract-ocr-eng \
        tmux \
        tree \
        unzip \
        zip \
    && rm -rf /var/lib/apt/lists/*

# Install the pinned Document Foundation build instead of the older LibreOffice
# carried by Debian bookworm.
RUN libreoffice_series="${LIBREOFFICE_VERSION%.*}" \
    && libreoffice_archive="LibreOffice_${LIBREOFFICE_VERSION}_Linux_x86-64_deb.tar.gz" \
    && curl -fL \
        "${LIBREOFFICE_BASE_URL}/${LIBREOFFICE_VERSION}/deb/x86_64/${libreoffice_archive}" \
        -o /tmp/libreoffice.tar.gz \
    && mkdir /tmp/libreoffice \
    && tar -xzf /tmp/libreoffice.tar.gz -C /tmp/libreoffice \
    && apt-get update \
    && apt-get install -y --no-install-recommends /tmp/libreoffice/LibreOffice_*/DEBS/*.deb \
    && ln -s "/opt/libreoffice${libreoffice_series}/program/soffice" /usr/local/bin/libreoffice \
    && ln -s "/opt/libreoffice${libreoffice_series}/program/soffice" /usr/local/bin/soffice \
    && rm -rf /tmp/libreoffice /tmp/libreoffice.tar.gz /var/lib/apt/lists/* \
    && fc-cache -f

COPY requirements.txt /opt/uni-agent/officerl-requirements.txt
RUN python -m pip install --no-cache-dir -r /opt/uni-agent/officerl-requirements.txt

# Let the system python3 drive LibreOffice through UNO with the pyuno the TDF build bundles (built
# for this same Python 3.12). `import uno` alone is not enough: without URE_BOOTSTRAP and UNO_PATH
# the first remote call fails with "Binary URP bridge disposed". The .pth sets both, so it holds in
# any shell, not only one that inherited the image's ENV.
RUN program_dir="$(dirname "$(readlink -f /usr/local/bin/soffice)")" \
    && site_dir="$(python -c 'import sysconfig; print(sysconfig.get_paths()["purelib"])')" \
    && printf '%s\nimport os; os.environ.setdefault("URE_BOOTSTRAP", "vnd.sun.star.pathname:%s/fundamentalrc"); os.environ.setdefault("UNO_PATH", "%s")\n' \
        "$program_dir" "$program_dir" "$program_dir" > "$site_dir/libreoffice-uno.pth" \
    && python -c "import uno, unohelper"

# This remains in the image as a runtime health check and is also executed at
# build time, covering DOCX/XLSX/PPTX creation, OOXML ZIP integrity,
# LibreOffice-to-PDF conversion, PDF parsing/rasterization, and OCR availability.
COPY verify_office_image.py /usr/local/bin/verify-office-image
RUN chmod 0755 /usr/local/bin/verify-office-image \
    && verify-office-image \
    && libreoffice --version | grep -F "${LIBREOFFICE_VERSION}" \
    && rg --version >/dev/null \
    && xmllint --version \
    && tmux -V

WORKDIR /workspace
