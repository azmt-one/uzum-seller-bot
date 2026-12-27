FROM python:3.11.15-slim-bookworm@sha256:b18992999dbe963a45a8a4da40ac2b1975be1a776d939d098c647482bcad5cba

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1 \
    PIP_NO_CACHE_DIR=1 \
    DB_PATH=/app/data/bot.db

WORKDIR /app

# Accept newer Debian security builds while keeping the minimum fixed version.
RUN apt-get update \
    && DEBIAN_FRONTEND=noninteractive apt-get upgrade -y --no-install-recommends \
    && apt-get install -y --no-install-recommends \
        fonts-dejavu-core libpcre2-8-0 \
    && dpkg --compare-versions "$(dpkg-query -W -f='${Version}' libpcre2-8-0)" ge 10.42-1+deb12u1 \
    && rm -rf /var/lib/apt/lists/* \
    && groupadd --gid 10001 sellerpro \
    && useradd --uid 10001 --gid 10001 --no-create-home --shell /usr/sbin/nologin sellerpro \
    && mkdir -p /app/data \
    && chown -R sellerpro:sellerpro /app

COPY --chown=sellerpro:sellerpro requirements.lock /app/requirements.lock
COPY --chown=sellerpro:sellerpro app/pillow_runtime.py /app/app/pillow_runtime.py
RUN python -m pip install --no-cache-dir --require-hashes \
    -r /app/requirements.lock \
    && python app/pillow_runtime.py \
    && python -m pip uninstall --yes setuptools wheel \
    && python -m pip check

COPY --chown=sellerpro:sellerpro main.py run_bot.py db.py formatters.py loss_history.py loss_monitoring.py review_auto_reply.py /app/
COPY --chown=sellerpro:sellerpro seller_pdf_report.py seller_reports.py seller_reports_legacy.py /app/
COPY --chown=sellerpro:sellerpro admin_loss_diagnostics.py admin_loss_source_probe.py /app/
COPY --chown=sellerpro:sellerpro admin_loss_diagnostics /app/admin_loss_diagnostics
COPY --chown=sellerpro:sellerpro loss_history /app/loss_history
COPY --chown=sellerpro:sellerpro subscription_automation.py /app/
COPY --chown=sellerpro:sellerpro uzum_cabinet.py uzum_client.py uzum_finance.py uzum_reviews.py /app/
COPY --chown=sellerpro:sellerpro app /app/app

USER 10001:10001

HEALTHCHECK --interval=30s --timeout=5s --start-period=30s --retries=3 \
    CMD ["python", "-m", "app.healthcheck"]

CMD ["python", "run_bot.py"]
