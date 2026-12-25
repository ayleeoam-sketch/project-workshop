FROM node:22-bookworm-slim

ENV DEBIAN_FRONTEND=noninteractive \
    HOME=/tmp \
    NODE_ENV=production \
    PORT=8080

# Install headless LibreOffice Writer and metric-compatible office fonts
# (Carlito ≈ Calibri, Caladea ≈ Cambria, Liberation ≈ Arial/Times/Courier,
# Noto & DejaVu for international scripts and symbols).
RUN apt-get update && apt-get install -y --no-install-recommends \
      libreoffice-writer \
      libreoffice-common \
      fonts-liberation \
      fonts-liberation2 \
      fonts-crosextra-carlito \
      fonts-crosextra-caladea \
      fonts-noto-core \
      fonts-dejavu-core \
      fontconfig \
      ca-certificates \
    && fc-cache -f \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/* /tmp/* /var/tmp/*

RUN groupadd --system --gid 1001 renderer \
 && useradd --system --uid 1001 --gid renderer --no-create-home --shell /usr/sbin/nologin renderer

WORKDIR /app
COPY --chown=renderer:renderer server.mjs /app/server.mjs

USER 1001:1001

EXPOSE 8080

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
  CMD node -e "fetch('http://127.0.0.1:' + (process.env.PORT || 8080) + '/health').then(r => process.exit(r.ok ? 0 : 1)).catch(() => process.exit(1))"

CMD ["node", "/app/server.mjs"]
