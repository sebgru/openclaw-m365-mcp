FROM python:3.15-slim-trixie@sha256:0f67aa500f18586fe4e9bb124c4431661e28e5254fddab76027fc8b8fc751b8a

# Apply available OS security fixes; the runtime needs no package installer.
RUN apt-get update && apt-get upgrade -y && rm -rf /var/lib/apt/lists/* \
    && groupadd --system --gid 10001 appuser \
    && useradd --system --uid 10001 --gid 10001 --no-create-home appuser

WORKDIR /app
COPY pyproject.toml README.md ./
COPY m365_mcp/ ./m365_mcp/
RUN pip install --no-cache-dir . \
    && site="$(python -c 'import sysconfig; print(sysconfig.get_path("purelib"))')" \
    && rm -rf "$site/pip" "$site"/pip-*.dist-info \
              "$site/setuptools" "$site"/setuptools-*.dist-info \
              "$site/pkg_resources" "$site"/pkg_resources-*.dist-info \
              /usr/local/bin/pip /usr/local/bin/pip3 /usr/local/bin/pip3.* \
    && install -d -o 10001 -g 10001 -m 700 /data

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    M365_MCP_PORT=8080

EXPOSE 8080
USER 10001:10001

HEALTHCHECK --interval=30s --timeout=5s --start-period=5s --retries=3 \
    CMD ["python", "-c", "import os, urllib.request; port = int(os.environ['M365_MCP_PORT']); r = urllib.request.build_opener(urllib.request.ProxyHandler({})).open(f'http://127.0.0.1:{port}/healthz', timeout=2); raise SystemExit(r.status != 200 or r.read(4) != b'OK\\n')"]

CMD ["python", "-m", "m365_mcp.server"]
