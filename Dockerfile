# Microsoft Outlook MCP server image.
#
# The Eepy-Host deployment (Kulik-Labs-Development/Eepy-Host) builds the same
# image from its integrations/Dockerfile.outlook; this file keeps the repo
# self-contained for direct self-hosting.
FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1

WORKDIR /app

COPY pyproject.toml README.md LICENSE ./
COPY src/ ./src/

# The token cache dir must exist and be appuser-owned in the image: a docker
# named volume mounted over a missing dir is created root-owned, and the
# sidecar (uid 10001) then fails on its startup chmod.
RUN pip install --no-cache-dir . && \
    useradd --create-home --uid 10001 appuser && \
    mkdir -p /home/appuser/.cache/microsoft-outlook-mcp && \
    chown 10001:10001 /home/appuser/.cache /home/appuser/.cache/microsoft-outlook-mcp

USER appuser

EXPOSE 8080

# Default: streamable HTTP, stateless, at /mcp. For stdio:
#   docker run --rm -i --entrypoint microsoft-outlook-mcp <image>
ENTRYPOINT ["python", "-m", "microsoft_outlook_mcp.main"]
CMD ["--transport", "http", "--host", "0.0.0.0", "--port", "8080"]
