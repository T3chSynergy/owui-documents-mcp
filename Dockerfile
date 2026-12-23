FROM python:3.13-slim-trixie AS build
WORKDIR /app
ENV UV_LINK_MODE=copy UV_COMPILE_BYTECODE=1 UV_PYTHON_DOWNLOADS=never
RUN pip install --no-cache-dir "uv>=0.11,<1"
COPY pyproject.toml uv.lock ./
RUN uv sync --frozen --no-dev --no-install-project
COPY README.md LICENSE ./
COPY src ./src
RUN uv sync --frozen --no-dev --no-editable

FROM python:3.13-slim-trixie
# LibreOffice calculates formulas in new workbooks. Build with --build-arg LIBREOFFICE=false for a small image
# without it; Excel then calculates when it opens the file.
ARG LIBREOFFICE=true
RUN if [ "$LIBREOFFICE" = "true" ]; then \
        apt-get update \
        && apt-get install -y --no-install-recommends libreoffice-calc-nogui \
        && rm -rf /var/lib/apt/lists/*; \
    fi
RUN useradd --uid 10001 --create-home app
COPY --from=build /app/.venv /app/.venv
COPY templates /templates
ENV PATH="/app/.venv/bin:$PATH" PYTHONUNBUFFERED=1
USER app
EXPOSE 8000
HEALTHCHECK --interval=30s --timeout=5s --start-period=10s \
    CMD ["python", "-c", "import os, urllib.request; urllib.request.urlopen(f'http://127.0.0.1:{os.getenv(\"PORT\") or 8000}/health', timeout=4)"]
CMD ["owui-documents-mcp"]
