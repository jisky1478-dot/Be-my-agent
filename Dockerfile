FROM python:3.12-slim

WORKDIR /app

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    LABTRACE_HOME=/app/demo_home \
    LABTRACE_FIXTURES=/app/fixtures \
    LABTRACE_PRELOAD_DEMO=1 \
    LABTRACE_NOW=2026-12-07T10:00:00 \
    LABTRACE_NO_LOG=1

# PPTX '원본 모양' 미리 보기용 오피스 엔진(LibreOffice Impress) + PDF→이미지(poppler) + 한글 글꼴(나눔).
# 이미지가 수백 MB 커진다. 기본값은 0: LibreOffice가 끌어오는 Debian libxml2(CVE-2026-6653, Critical, bookworm·trixie 미패치)가
# Be My Agent 빌더 취약점 검사에서 반려되기 때문이다. 이때 PPT는 '단순 재현'으로 보이고 화면에 그 사실이 표시된다.
# MCP 도구 결과에는 영향이 없다. 로컬에서 원본 모양이 필요하면 --build-arg WITH_OFFICE=1.
ARG WITH_OFFICE=0
RUN if [ "$WITH_OFFICE" = "1" ]; then \
      apt-get update && \
      apt-get install -y --no-install-recommends libreoffice-impress poppler-utils fonts-nanum && \
      rm -rf /var/lib/apt/lists/*; \
    fi

COPY pyproject.toml README.md ./
COPY labtrace ./labtrace
COPY fixtures ./fixtures

RUN pip install --no-cache-dir . && \
    useradd --create-home --uid 10001 appuser && \
    mkdir -p /app/demo_home && \
    chown -R appuser:appuser /app

USER appuser

# 빌드 시점에 합성 데모 워크스페이스(쿠키·겔 실험, 엑셀·PPT·PDF 색인)와 PPT 원본 모양 변환본을 미리 만들어 콜드스타트를 즉시 완료한다.
RUN python -m labtrace --home /app/demo_home preload-demo && \
    python -m labtrace --home /app/demo_home verify

# 보안(v0.9.5): 배포 기본값은 --mcp-only. 웹 탐색기·파일 내려받기 경로를 닫고 /mcp·/health만 연다(데이터 반출 통로 최소화).
# MCP 인증은 빌더 릴리즈의 시크릿 LABTRACE_API_KEY(16자 이상)와 환경 변수 LABTRACE_REQUIRE_API_KEY=1로 켠다. 연결·도구 목록은 열려 있고 tools/call만 키 필요(키가 없으면 도구 호출 잠금).
# Be My Agent 빌더(Git 소스 빌드) 규격: 8080 사용 불가 → 기본 포트 8000 사용
EXPOSE 8000

CMD ["python", "-m", "labtrace", "cloud-serve", "--host", "0.0.0.0", "--port", "8000", "--preload-demo", "--readonly-web", "--mcp-only"]
