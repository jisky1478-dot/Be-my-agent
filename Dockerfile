FROM python:3.12-slim

WORKDIR /app

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    LABTRACE_HOME=/app/demo_home \
    LABTRACE_FIXTURES=/app/fixtures \
    LABTRACE_PRELOAD_DEMO=1 \
    LABTRACE_NOW=2026-12-07T10:00:00 \
    LABTRACE_NO_LOG=1

COPY pyproject.toml README.md ./
COPY labtrace ./labtrace
COPY fixtures ./fixtures

RUN pip install --no-cache-dir . && \
    useradd --create-home --uid 10001 appuser && \
    mkdir -p /app/demo_home && \
    chown -R appuser:appuser /app

USER appuser

# 빌드 시점에 합성 데모 워크스페이스(쿠키·겔 실험, 엑셀·PPT·PDF 색인)를 미리 구축해 콜드스타트를 즉시 완료한다.
RUN python -m labtrace --home /app/demo_home preload-demo && \
    python -m labtrace --home /app/demo_home verify

# Be My Agent 빌더(Git 소스 빌드) 규격: 8080 사용 불가 → 기본 포트 8000 사용
EXPOSE 8000

CMD ["python", "-m", "labtrace", "cloud-serve", "--host", "0.0.0.0", "--port", "8000", "--preload-demo"]
