"""명령줄 인터페이스.

정체성: 연구자의 시간 단축 —
  find   : 예전 자료 다시 찾기
  where  : 고치기 전에 '어디를 고쳐야 하나' 찾기 (가정 미리 보기 포함, 저장 안 함)
  brief  : "이 실험 정리해 줘" / "이번 주 일정 정리해 줘" 즉시 정리
예: python -m labtrace --home labhome demo
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from datetime import date
from pathlib import Path

from . import brief as brief_mod, design as design_mod, experiments, folder_index, impact, locate, schedule, search, versions
from .db import Home
from .rawstore import import_raw, verify_raw
from .util import today

ROOT = Path(__file__).resolve().parent.parent


def _p(obj):
    print(json.dumps(obj, ensure_ascii=False, indent=2) if not isinstance(obj, str) else obj)


def _parse_sets(sets):
    out = []
    for s_ in sets:
        lhs, val = s_.split("=", 1)
        row, field = lhs.rsplit(".", 1)
        out.append((row, field, val))
    return out


def cmd_demo(home: Home, args):
    """두 실험(쿠키 경도·한천 겔 강도) + 고정 합격 시험(v1 승인 → v2 정정 초안)."""
    fx = ROOT / "fixtures"
    load = lambda n: json.loads((fx / n).read_text("utf-8"))
    # 실험 1: 쿠키 경도 (고정 합격 시험)
    versions.set_design(home, "cookie", load("design.json"), "연구자1")
    schedule.load_tasks(home, "cookie", load("tasks.json"))
    raw = import_raw(home, fx / "cookie_hardness_v1.csv", "연구자1")
    versions.create(home, "cookie", "v1", raw, "연구자1")
    versions.set_interpretation(home, "v1", "main", "B의 경도가 A보다 높은 경향으로 보인다(합성 데이터, 연구자 해석).", "연구자1")
    versions.approve(home, "v1", by="연구자1(데모 시나리오 승인)", confirm=True)
    versions.propose(home, "v1", "v2", by="연구자1", reason="m2·m3도 A1의 반복 측정이었음을 연구자가 확인",
                     corrections=[("m2", "batch_id", "A1"), ("m3", "batch_id", "A1")])
    versions.render_draft(home, "v2")
    # 실험 2: 한천 겔 강도
    versions.set_design(home, "gel", load("design_gel.json"), "연구자1")
    schedule.load_tasks(home, "gel", load("tasks_gel.json"))
    raw2 = import_raw(home, fx / "gel_strength.csv", "연구자1")
    versions.create(home, "gel", "g1", raw2, "연구자1")
    versions.approve(home, "g1", by="연구자1(데모 시나리오 승인)", confirm=True)
    schedule.run_notifications(home, today())
    import shutil
    lab_folder = home.path.parent / (home.path.name + "_연구실폴더")  # 원본 fixture 대신 복사본을 색인
    if not lab_folder.exists():
        shutil.copytree(fx / "folder_sample", lab_folder)
    summ = lab_folder / "2026-11_쿠키" / "쿠키경도_정리본_20261203.xlsx"  # 숫자 대조 데모: m4 옮겨 적기 오류(합성)
    if not summ.exists():
        shutil.copy2(fx / "audit_demo" / summ.name, summ)
    folder_index.add_source(home, lab_folder / "2026-11_쿠키", "cookie")
    folder_index.add_source(home, lab_folder / "2026-11_겔", "gel")
    folder_index.add_source(home, lab_folder / "랩미팅")  # 여러 실험 공통: 실험 연결 없음
    if not (lab_folder / "PDF자료").exists():
        shutil.copytree(fx / "pdf" / "demo", lab_folder / "PDF자료")
    folder_index.add_source(home, lab_folder / "PDF자료")  # 실험 노트·발표 PDF (실험 연결 없음)
    rep = folder_index.scan(home)
    print(f"데모 준비 완료: {home.path}")
    print(f"폴더 색인: {lab_folder} → 새 파일 {len(rep['new'])} · 미지원 {len(rep['unsupported'])} · 읽기 실패 {len(rep['failed'])}\n")
    print("① 다시 찾기 — find \"A1\"\n")
    print(search.to_text(search.search(home, "A1", limit=8)))
    print("\n①-b 폴더 자료 찾기 — find 재확인 --kind PPT\n")
    print(search.to_text(search.search(home, "재확인", kinds=["PPT", "엑셀"])))
    print("\n② 고치기 전에 어디를 고쳐야 하나 — where --row m2\n")
    print(locate.to_text(locate.locate(home, row="m2")))
    print("\n③ 즉시 정리 — brief cookie\n")
    b = brief_mod.experiment_brief(home, "cookie")
    brief_mod.save(home, b)
    print(b["markdown"])
    print(f"\n(정리 소요 {b['elapsed_ms']} ms)")
    from . import audit
    print("\n④ 숫자 대조 — audit\n")
    print(audit.to_text(audit.audit(home)))


def main(argv=None):
    ap = argparse.ArgumentParser(prog="labtrace", description="연구 자료 찾기·수정 위치 찾기·즉시 정리 (로컬 단일 사용자 시제품)")
    ap.add_argument("--home", default=None, help="자료 위치(DB·자료함·산출물). 기본: Windows %%LOCALAPPDATA%%\\labtrace")
    ap.add_argument("--exp", default=os.environ.get("LABTRACE_EXP", "main"), help="실험 ID (기본 main)")
    sp = ap.add_subparsers(dest="cmd", required=True)
    sp.add_parser("demo", help="두 실험 + 합격 시험 시나리오")
    s = sp.add_parser("app", help="★ 앱 실행: 서버를 켜고 창을 엶(바로가기가 이것을 실행)")
    s.add_argument("--port", type=int); s.add_argument("--no-window", action="store_true")
    s = sp.add_parser("install", help="★ Windows 바탕화면·시작 메뉴 바로가기 만들기(단축키 Ctrl+Alt+L)")
    s.add_argument("--launch", action="store_true", help="설치 후 바로 실행")
    # ★ 시간 단축 3종
    s = sp.add_parser("find", help="예전 자료 다시 찾기(모든 실험)"); s.add_argument("query", nargs="+")
    s.add_argument("--kind", action="append", choices=search.KINDS); s.add_argument("--since"); s.add_argument("--until")
    s.add_argument("--latest", action="store_true", help="대체된 이전 승인본 제외"); s.add_argument("--limit", type=int, default=30)
    s.add_argument("--all-exp", action="store_true", help="--exp 무시하고 전체 검색(기본: 전체)")
    s.add_argument("--only-exp", action="store_true", help="--exp 실험만 검색")
    s = sp.add_parser("where", help="어디를 고쳐야 하나 (고치기 전)")
    s.add_argument("--row"); s.add_argument("--batch"); s.add_argument("--formulation")
    s.add_argument("--version", help="--set/--exclude 가정 미리 보기의 기준 버전")
    s.add_argument("--set", action="append", default=[], help="가정: row.field=value (저장 안 함)")
    s.add_argument("--exclude", action="append", default=[], help="가정: 제외할 row (저장 안 함)")
    s = sp.add_parser("brief", help="즉시 정리: 실험 하나 또는 기간 일정")
    s.add_argument("target", nargs="?", help="실험 ID (생략 시 --exp)")
    s.add_argument("--week", choices=["this", "next", "last"], help="일정 정리: 이번/다음/지난 주")
    s.add_argument("--from", dest="start"); s.add_argument("--to", dest="end"); s.add_argument("--today")
    s.add_argument("--no-save", action="store_true")
    s = sp.add_parser("index", help="기존 폴더(엑셀 원자료·랩미팅 PPT) 읽기 전용 색인")
    s.add_argument("folder", nargs="?", help="색인할 폴더 (생략하면 등록된 폴더 모두 다시 색인)")
    s.add_argument("--link-exp", help="이 폴더를 연결할 실험 ID(선택)")
    sp.add_parser("sources", help="색인한 폴더·파일 상태")
    s = sp.add_parser("ask", help="★ 한국어로 묻기(한 번) — PC 안에서만 처리")
    s.add_argument("question", nargs="+"); s.add_argument("--today")
    s = sp.add_parser("chat", help="★ 대화형 에이전트(종료: 빈 줄 또는 '끝')")
    s = sp.add_parser("llm", help="선택: PC 안의 로컬 LLM 연결 설정(localhost만 허용)")
    g = s.add_mutually_exclusive_group()
    g.add_argument("--ollama", metavar="MODEL", help="Ollama 모델 이름(예: tool calling 지원 모델)")
    g.add_argument("--openai", metavar="MODEL", help="OpenAI 호환 로컬 서버(LM Studio·llama.cpp)의 모델 이름")
    g.add_argument("--off", action="store_true", help="로컬 LLM 끄기(규칙 기반만)")
    s.add_argument("--url", help="로컬 서버 주소(기본: Ollama http://127.0.0.1:11434, OpenAI 호환 http://127.0.0.1:1234)")
    s.add_argument("--test", action="store_true", help="연결 시험(질문 1개)")
    s.add_argument("--no-log", action="store_true", help="질문 기록(agent_log.jsonl) 끄기")
    s = sp.add_parser("mcp-serve", help="MCP 서버(stdio 또는 Streamable HTTP, 읽기 전용 도구)")
    s.add_argument("--allow-exp", action="append", help="노출할 실험 ID(여러 번). 생략하면 전체")
    s.add_argument("--include-unlinked-folders", action="store_true", help="실험에 연결 안 된 폴더 자료도 노출(--allow-exp 사용 시)")
    s.add_argument("--http", action="store_true", help="stdio 대신 Streamable HTTP(/mcp) 서버로 실행")
    s.add_argument("--host", default="0.0.0.0", help="--http 바인드 주소(기본 0.0.0.0)")
    s.add_argument("--port", type=int, default=int(os.environ.get("LABTRACE_PORT", "8000")), help="--http 포트(기본 8000, 빌더 호환)")
    s.add_argument("--preload-demo", action="store_true", help="홈이 비어 있으면 합성 데모 데이터 자동 구축·색인")
    s.add_argument("--api-key", default=os.environ.get("LABTRACE_API_KEY"), help="선택: MCP 요청 인증 키(x-api-key 또는 Bearer, 쉼표로 여러 개)")
    s.add_argument("--require-api-key", action="store_true", default=os.environ.get("LABTRACE_REQUIRE_API_KEY") == "1",
                   help="인증 키가 없거나 16자 미만이면 서버를 띄우지 않음(환경 변수 LABTRACE_REQUIRE_API_KEY=1)")
    s = sp.add_parser("preload-demo", help="★ 홈이 비어 있으면 합성 데모 데이터(쿠키·겔·엑셀·PPT·PDF)를 멱등하게 구축·색인")
    s.add_argument("--live-clock", action="store_true", help="데모 기준일(2026-12-07) 대신 실제 현재 시각 사용")
    s = sp.add_parser("cloud-serve", help="★ Be My Agent 빌더·클라우드 배포용 통합 서버(Streamable HTTP /mcp + 웹 탐색기 / + /health)")
    s.add_argument("--host", default=os.environ.get("LABTRACE_HOST", "0.0.0.0"), help="바인드 주소(기본 0.0.0.0)")
    s.add_argument("--port", type=int, default=int(os.environ.get("LABTRACE_PORT", "8000")), help="포트(기본 8000, 빌더 규격 준수·8080 회피)")
    s.add_argument("--preload-demo", action="store_true", help="홈이 비어 있으면 합성 데모 데이터 자동 구축·색인")
    s.add_argument("--live-clock", action="store_true", help="데모 기준일(2026-12-07) 고정 해제")
    s.add_argument("--readonly-web", action="store_true", help="웹 화면에서 자료 추가·변경을 잠금(기본은 자료 추가 허용)")
    s.add_argument("--writable-web", action="store_true", help="웹 화면 자료 추가·변경 허용(기본값)")
    s.add_argument("--allow-exp", action="append", help="MCP 노출 실험 ID 제한(생략 시 전체)")
    s.add_argument("--include-unlinked-folders", action="store_true", help="--allow-exp 사용 시 미연결 폴더도 노출")
    s.add_argument("--api-key", default=os.environ.get("LABTRACE_API_KEY"), help="선택: /mcp 인증 키(x-api-key 또는 Bearer, 쉼표로 여러 개)")
    s.add_argument("--require-api-key", action="store_true", default=os.environ.get("LABTRACE_REQUIRE_API_KEY") == "1",
                   help="인증 키가 없거나 16자 미만이면 서버를 띄우지 않음(환경 변수 LABTRACE_REQUIRE_API_KEY=1)")
    s.add_argument("--mcp-only", action="store_true", default=os.environ.get("LABTRACE_MCP_ONLY") == "1",
                   help="웹 탐색기·파일 내려받기를 끄고 /mcp·/health만 엶니다(데이터 반출 통로 최소화)")
    s.add_argument("--cors-origin", action="append", default=None,
                   help="브라우저 교차 출처 허용(여러 번). 기본은 허용하지 않음(LABTRACE_CORS_ORIGINS)")
    # 기록·버전
    s = sp.add_parser("exp", help="실험 목록/추가"); s.add_argument("id", nargs="?"); s.add_argument("--title")
    s = sp.add_parser("design", help="설계 카드 등록/점검"); s.add_argument("json", nargs="?"); s.add_argument("--by", default="연구자")
    s = sp.add_parser("tasks", help="진행표 등록/보기"); s.add_argument("json", nargs="?")
    s = sp.add_parser("task-update"); s.add_argument("id"); s.add_argument("--by", required=True)
    for f in ("status", "actual_start", "actual_end", "planned_end", "deviation"):
        s.add_argument(f"--{f.replace('_', '-')}", dest=f)
    s = sp.add_parser("notify", help="알림 갱신(중복 없음)"); s.add_argument("--today")
    s = sp.add_parser("import", help="CSV 원본 반입(읽기 전용 사본)"); s.add_argument("csv"); s.add_argument("--by", required=True)
    s = sp.add_parser("create", help="분석 버전 초안 생성"); s.add_argument("id"); s.add_argument("--raw", required=True); s.add_argument("--by", required=True)
    s = sp.add_parser("show", help="버전 결과·이슈"); s.add_argument("id")
    s = sp.add_parser("correct", help="초안 행 정정(사유 필수)"); s.add_argument("id"); s.add_argument("row")
    s.add_argument("field"); s.add_argument("to"); s.add_argument("--reason", required=True); s.add_argument("--by", required=True)
    s = sp.add_parser("exclude", help="초안 행 제외(사유 필수)"); s.add_argument("id"); s.add_argument("row")
    s.add_argument("--reason", required=True); s.add_argument("--by", required=True)
    s = sp.add_parser("interpret", help="연구자 해석/가설 입력"); s.add_argument("id"); s.add_argument("text")
    s.add_argument("--by", required=True); s.add_argument("--key", default="main"); s.add_argument("--label", default="연구자 해석")
    s = sp.add_parser("render", help="초안 산출물 생성"); s.add_argument("id")
    s = sp.add_parser("approve", help="연구자 승인→발행"); s.add_argument("id"); s.add_argument("--by", required=True); s.add_argument("--yes", action="store_true")
    s = sp.add_parser("propose", help="정정 초안 새 버전"); s.add_argument("base"); s.add_argument("new")
    s.add_argument("--by", required=True); s.add_argument("--reason", required=True)
    s.add_argument("--set", action="append", default=[], help="row.field=value 예: m2.batch_id=A1")
    s.add_argument("--exclude", action="append", default=[])
    s = sp.add_parser("impact", help="수정 영향 지도(두 버전)"); s.add_argument("base"); s.add_argument("new"); s.add_argument("--json", action="store_true")
    sp.add_parser("verify", help="원본·승인본 무결성")
    s = sp.add_parser("reproduce", help="승인본 재현 검증"); s.add_argument("id")
    s = sp.add_parser("serve", help="웹 UI"); s.add_argument("--port", type=int, default=8765)
    s.add_argument("--open", action="store_true", help="서버가 켜진 뒤 브라우저 열기")
    a = ap.parse_args(argv)
    from .launcher import default_home
    custom_home = a.home is not None or bool(os.environ.get("LABTRACE_HOME"))
    home_path = Path(a.home) if a.home else default_home()
    if a.cmd == "app":
        from .launcher import run_app
        return run_app(home_path, a.port, window=not a.no_window)
    if a.cmd == "install":
        from .launcher import install_shortcuts, launch_detached
        try:
            made = install_shortcuts(home_path.resolve(), custom_home)
        except OSError as e:
            print(f"거부됨: {e}", file=sys.stderr)
            return 1
        print("바로가기를 만들었습니다:\n  " + "\n  ".join(made))
        print(f"단축키: Ctrl+Alt+L (어느 화면에서든 labtrace 열기) · 자료 위치: {home_path}")
        if a.launch:
            launch_detached(home_path.resolve(), custom_home)
        return 0
    home = Home(home_path)
    try:
        if a.cmd == "demo":
            cmd_demo(home, a)
        elif a.cmd == "find":
            res = search.search(home, " ".join(a.query), exp=a.exp if a.only_exp else None, kinds=a.kind,
                                since=a.since, until=a.until, latest_only=a.latest, limit=a.limit)
            _p(search.to_text(res))
        elif a.cmd == "where":
            if a.set or a.exclude:
                if not a.version:
                    raise ValueError("가정 미리 보기에는 --version 이 필요합니다.")
                im = impact.whatif(home, a.version, _parse_sets(a.set), a.exclude)
                _p("※ 가정 미리 보기 — 아무것도 저장하지 않았습니다. 실제 정정은 propose로.\n" + impact.to_text(im))
            else:
                _p(locate.to_text(locate.locate(home, exp=None, row=a.row, batch=a.batch, formulation=a.formulation)))
        elif a.cmd == "brief":
            on = date.fromisoformat(a.today) if a.today else today()
            if a.week or a.start:
                if a.week:
                    st, en = brief_mod.week_range(on, a.week)
                else:
                    st = date.fromisoformat(a.start); en = date.fromisoformat(a.end or a.start)
                b = brief_mod.schedule_brief(home, st, en, on)
            else:
                b = brief_mod.experiment_brief(home, a.target or a.exp, on)
            print(b["markdown"])
            if not a.no_save:
                f = brief_mod.save(home, b)
                print(f"\n저장: {f['md']}")
            print(f"(정리 소요 {b['elapsed_ms']} ms)")
        elif a.cmd == "index":
            sid = folder_index.add_source(home, a.folder, a.link_exp) if a.folder else None
            r = folder_index.scan(home, sid)
            print(f"색인 완료 ({r['elapsed_ms']} ms): 새 파일 {len(r['new'])} · 갱신 {len(r['updated'])} · 변경 없음 {r['unchanged']} · "
                  f"사라짐 {len(r['removed'])} · 읽기 실패 {len(r['failed'])} · 미지원 {len(r['unsupported'])} · 건너뜀 {r['skipped']}")
            for k, label in (("new", "새로 색인"), ("updated", "다시 색인"), ("removed", "사라짐(기록 보존)"),
                             ("failed", "읽기 실패"), ("unsupported", "미지원 형식")):
                for x in r[k]:
                    print(f"  {label}: {x}")
            print("원본 폴더의 파일은 읽기만 했습니다.")
        elif a.cmd in ("ask", "chat"):
            from .agent import Agent
            ag = Agent(home)
            mode = f"로컬 LLM {ag.llm.model} (보조)" if ag.llm else "규칙 기반(언어모델 없음)"
            if a.cmd == "ask":
                print(ag.ask(" ".join(a.question), date.fromisoformat(a.today) if a.today else None).render())
            else:
                print(f"labtrace 에이전트 — 모든 처리는 이 PC 안에서만 합니다. 모드: {mode}. '도움말' 입력 시 예시.")
                while True:
                    try:
                        q = input("\n질문> ").strip()
                    except (EOFError, KeyboardInterrupt):
                        break
                    if q in ("", "끝", "exit", "quit"):
                        break
                    print(ag.ask(q).render())
        elif a.cmd == "llm":
            from .agent import Agent, LocalLLM, load_settings, save_settings
            st = load_settings(home)
            if a.ollama:
                st["llm"] = {"enabled": True, "kind": "ollama", "url": a.url or "http://127.0.0.1:11434", "model": a.ollama}
            elif a.openai:
                st["llm"] = {"enabled": True, "kind": "openai", "url": a.url or "http://127.0.0.1:1234", "model": a.openai}
            elif a.off:
                st["llm"]["enabled"] = False
            if a.no_log:
                st["log_questions"] = False
            save_settings(home, st)
            c = st["llm"]
            print(f"로컬 LLM: {'켜짐' if c['enabled'] else '꺼짐'} · {c['kind']} · {c['url']} · 모델 {c['model'] or '—'} · "
                  f"질문 기록 {'켜짐' if st['log_questions'] else '꺼짐'}")
            if a.test:
                if not c["enabled"]:
                    raise ValueError("로컬 LLM이 꺼져 있습니다.")
                from .agent import build_vocab
                it = LocalLLM(c["url"], c["model"], c["kind"]).route("m2 어디 있었지?", build_vocab(home))
                print("연결 성공 — 도구 선택:", it.tool if it else "(도구 호출 없음: tool calling 지원 모델인지 확인)", it.args if it else "")
        elif a.cmd == "preload-demo":
            from .demo_data import ensure_demo
            r = ensure_demo(home, pin_demo_clock=not a.live_clock)
            from .render import prerender_library   # PPT '원본 모양' 미리 변환(엔진이 없으면 건너뜀) → 첫 미리 보기 대기 없음
            r["slide_render"] = prerender_library(home, wait=True)
            _p(r)
        elif a.cmd == "mcp-serve":
            if a.preload_demo or os.environ.get("LABTRACE_PRELOAD_DEMO") == "1":
                from .demo_data import ensure_demo
                ensure_demo(home, pin_demo_clock=True)
            if a.http:
                from .mcp_server import api_key_problem, serve_http
                prob = api_key_problem(a.api_key, a.require_api_key)
                if prob:
                    print(f"시작 거부: {prob}", file=sys.stderr, flush=True)
                    return 2
                return serve_http(home, host=a.host, port=a.port, allow_exps=a.allow_exp,
                                  include_unlinked=a.include_unlinked_folders, api_key=a.api_key)
            from .mcp_server import serve_stdio
            serve_stdio(home, a.allow_exp, a.include_unlinked_folders)
        elif a.cmd == "cloud-serve":
            from .mcp_server import api_key_problem
            prob = api_key_problem(a.api_key, a.require_api_key)
            if prob:
                print(f"시작 거부: {prob}", file=sys.stderr, flush=True)
                return 2
            if a.preload_demo or os.environ.get("LABTRACE_PRELOAD_DEMO") == "1":
                from .demo_data import ensure_demo
                info = ensure_demo(home, pin_demo_clock=not a.live_clock)
                print(f"데모 워크스페이스 확인 완료: 실험 {info['experiments']} · 색인 파일 {info['indexed_files']}개", flush=True)
            from .web import serve_cloud
            return serve_cloud(home, host=a.host, port=a.port, readonly_web=bool(a.readonly_web),
                               allow_exps=a.allow_exp, include_unlinked=a.include_unlinked_folders, api_key=a.api_key,
                               mcp_only=bool(a.mcp_only), cors_origins=a.cors_origin)
        elif a.cmd == "sources":
            for src in folder_index.list_sources(home):
                print(f"[{src['id']}] {src['path']}  실험 {src['experiment_id'] or '—'} · 마지막 색인 {src['last_scan_at']}")
                for f in src["files"]:
                    print(f"   {f['status']:6} {f['kind']:3} {f['date_hint']} {f['relpath']}  조각 {f['n_chunks'] or 0}"
                          + (f"  ({f['message']})" if f["message"] else ""))
        elif a.cmd == "exp":
            if a.id:
                experiments.ensure(home, a.id, a.title)
            for e in experiments.list_experiments(home):
                lv = versions.latest(home, e["id"])
                print(f"{e['id']:10} {e['title']:24} 승인본 {lv['approved']['id'] if lv['approved'] else '—':6} 초안 {lv['draft']['id'] if lv['draft'] else '—'}")
        elif a.cmd == "design":
            if a.json:
                versions.set_design(home, a.exp, json.loads(Path(a.json).read_text("utf-8")), a.by)
            d = versions.get_design(home, a.exp)
            _p({"experiment": a.exp, "design": d, "questions": design_mod.check(d)})
        elif a.cmd == "tasks":
            if a.json:
                schedule.load_tasks(home, a.exp, json.loads(Path(a.json).read_text("utf-8")))
            for t in schedule.list_tasks(home, a.exp):
                print(f"{t['id']:4} {t['name']:16} 예정 {t['planned_start']}~{t['planned_end']} 실제 {t['actual_start'] or '—'}~{t['actual_end'] or '—'} "
                      f"{schedule.display_status(t)} 선행 {','.join(t['predecessors']) or '—'} 담당 {t['assignee']}")
        elif a.cmd == "task-update":
            ch = {k: getattr(a, k) for k in ("status", "actual_start", "actual_end", "planned_end", "deviation") if getattr(a, k) is not None}
            schedule.update_task(home, a.exp, a.id, a.by, **ch)
            _p(schedule.run_notifications(home))
        elif a.cmd == "notify":
            _p(schedule.run_notifications(home, date.fromisoformat(a.today) if a.today else None))
        elif a.cmd == "import":
            print(import_raw(home, a.csv, a.by))
        elif a.cmd == "create":
            versions.create(home, a.exp, a.id, a.raw, a.by); print(f"{a.exp}/{a.id} 초안 생성")
        elif a.cmd == "show":
            ctx = versions.context(home, a.id)
            r = ctx["result"]
            _p({"experiment": ctx["version"]["experiment_id"], "status": ctx["version"]["status"], "blocking": r["held_out"],
                "notes": r["notes"], "excluded": r["excluded"],
                "groups": {g: {k: v[k] for k in ("n_batches", "n_meas", "mean", "between_sd", "between_sd_status")} for g, v in r["groups"].items()}})
        elif a.cmd == "correct":
            versions.add_correction(home, a.id, a.row, a.field, a.to, a.reason, a.by)
        elif a.cmd == "exclude":
            versions.add_exclusion(home, a.id, a.row, a.reason, a.by)
        elif a.cmd == "interpret":
            versions.set_interpretation(home, a.id, a.key, a.text, a.by, a.label)
        elif a.cmd == "render":
            print(versions.render_draft(home, a.id))
        elif a.cmd == "approve":
            print(versions.approve(home, a.id, a.by, confirm=a.yes))
        elif a.cmd == "propose":
            versions.propose(home, a.base, a.new, a.by, a.reason, _parse_sets(a.set), a.exclude)
            print(f"{a.new} 초안 생성(검토 전)")
        elif a.cmd == "impact":
            im = impact.compute(home, a.base, a.new)
            _p(im if a.json else impact.to_text(im))
        elif a.cmd == "verify":
            ok = True
            for r in home.q("SELECT id FROM raw_files"):
                v = verify_raw(home, r["id"]); ok &= v["ok"]; print(f"원본 {r['id']}: {v['status']} {v['reason']}")
            for v in versions.list_versions(home):
                if v["status"] == "approved":
                    p = versions.verify_published(home, v["id"]); ok &= p["ok"]; print(f"승인본 {v['id']}: {p['status']} {p['reason']}")
            return 0 if ok else 2
        elif a.cmd == "reproduce":
            r = versions.reproduce(home, a.id); _p(r); return 0 if r["ok"] else 2
        elif a.cmd == "serve":
            from .web import serve
            return serve(home, a.port, a.open)
    except (versions.ApprovalError, ValueError, KeyError, OSError) as e:
        print(f"거부됨: {e}", file=sys.stderr)
        return 1
    except Exception as e:
        if e.__class__.__name__ == "VerificationError":
            print(str(e), file=sys.stderr); return 2
        raise
    return 0
