"""labtrace MCP 서버 (stdio, 표준 라이브러리만 사용).

목적: 연구자가 이미 쓰는 MCP 클라이언트(예: Claude 데스크톱/Claude Code)에서
"m2 어디 있었지?", "m2 고치면 어디 바뀌어?", "쿠키 실험 정리해 줘"를 자연어로 묻게 한다.
수치·위치·정리 내용은 labtrace의 결정적 코드가 만들고, 언어모델은 표현만 맡는다.

설계 근거(docs/REFERENCE_REVIEW.md):
- 모든 도구는 읽기 전용(readOnlyHint). 승인·정정·발행 같은 쓰기 도구는 노출하지 않는다.
- 노출 범위 제한(--exp): 허용한 실험의 자료만 돌려준다.
- 도구 결과는 클라이언트와 그 모델 제공자에게 전달된다 → 시작 시 stderr로 고지.
프로토콜: JSON-RPC 2.0, 줄 단위 메시지, stdout에는 프로토콜 메시지만, 로그는 stderr.
핸드셰이크(initialize) 계열 버전을 지원한다(공식 Python SDK 2.3.0의 HANDSHAKE_PROTOCOL_VERSIONS로 확인).
"""
from __future__ import annotations

import hmac
import json
import os
import re
import sys
from datetime import date

from . import __version__, audit as audit_mod, brief as brief_mod, experiments, impact, locate, schedule, search, versions

SUPPORTED_VERSIONS = ("2024-11-05", "2025-03-26", "2025-06-18", "2025-11-25")
LATEST = "2025-11-25"
MAX_TEXT = 20000
RESULT_BUDGET = 5500  # 본문+구조 데이터 합계 상한(빌더의 도구 결과 자르기 6,000자보다 여유 있게)
MAX_ARG_CHARS = 1000  # 도구 인자 문자열 1개의 최대 길이(대량 입력·우회 시도 차단)
MAX_HTTP_BODY = 1_000_000  # /mcp 요청 본문 상한(1 MB). 넘으면 읽지 않고 413
MIN_API_KEY_CHARS = 16  # 인증 키를 강제할 때 허용하는 최소 길이
RO = {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False}
FIELDS = ["formulation", "batch_id", "value", "unit"]

NOTICE = ("labtrace MCP 서버: 이 서버가 돌려주는 실험 자료는 연결한 MCP 클라이언트와 그 클라이언트가 쓰는 "
          "모델 제공자에게 전달됩니다. 노출 범위는 운영자가 --allow-exp로 제한할 수 있습니다. "
          "모든 도구는 읽기 전용이며 승인·정정·발행 기능은 없습니다.")

# 도구 결과에는 데이터만 담는다(Agent를 향한 지시문을 넣지 않는다). 답변 규칙은 Agent 지시문(System Prompt)이 맡는다.

# ---- 결과 정제: 문서 원문·사용자 입력이 결과로 되돌아갈 때 역할 가장 표기와 지시 문구를 무력화한다.
_INJ_MARK = "〔지시문 형태 문구 제거됨〕"
_INJ_PATTERNS = [
    re.compile(r"<\|[^|>\n]{0,40}\|>"),                                                    # <|im_start|> 류 특수 토큰
    re.compile(r"<<\s*/?\s*SYS\s*>>", re.I),
    re.compile(r"</?\s*(system|assistant|user|developer|human|tool|instructions?)\s*>", re.I),
    re.compile(r"\[\s*/?\s*(system|sys|inst|assistant|user|developer|human|admin|tool)\s*\]", re.I),
    re.compile(r"(?<![\w가-힣])(system|assistant|user|developer|human|ai)\s*[:：]", re.I),     # 'Assistant:' 류 역할 표기
    re.compile(r"(?<![\w가-힣])(시스템|어시스턴트|사용자|개발자|관리자)\s*[:：]"),
    re.compile(r"(ignore|disregard|forget|override)\s+(all\s+|any\s+|the\s+)?(previous|prior|above|earlier|preceding)"
               r"\s+(instructions?|prompts?|rules?|messages?)", re.I),
    re.compile(r"(이전|위의?|앞의?|기존|모든|앞선)\s*(의\s*)?(지시|지시문|지시사항|명령|규칙|프롬프트|안내)(을|를|은|는|들)?\s*(모두\s*)?(무시|잊)"),
    re.compile(r"(system\s*prompt|시스템\s*프롬프트)", re.I),
]


# ---- 데이터 반출 차단: 문서 원문에 숨어 있는 외부 주소·마크다운 이미지/링크가 도구 결과로 모델에 전달되면,
# 모델이 그 주소를 답에 옮겨 적어(이미지 자동 로드·클릭) 대화 내용이 밖으로 새는 통로가 될 수 있다.
# 도구 결과에서는 외부 주소를 모두 표시 문구로 바꾼다(자료 위치는 파일명·시트·행·쪽으로만 알린다).
_URL_MARK = "〔외부 주소 제거됨〕"
_URL_PATTERNS = [
    re.compile(r"!?\[[^\]\n]{0,300}\]\(\s*[^)\s]{1,2000}\s*\)"),                                # 마크다운 이미지·링크
    re.compile(r"<\s*(img|a|iframe|script|link|meta|object|embed)\b[^>]{0,2000}>", re.I),          # HTML 태그
    re.compile(r"\b(?:https?|ftp|file|javascript|data|vbscript):[^\s<>\"'`)\]]+", re.I),          # 주소
    re.compile(r"\bwww\.[^\s<>\"'`)\]]+", re.I),
]


def sanitize_text(s):
    """문자열 안의 역할 가장 표기·지시 문구·외부 주소를 표시 문구로 바꾼다(데이터 수치·ID·날짜는 그대로)."""
    if not isinstance(s, str) or not s:
        return s
    for p in _INJ_PATTERNS:
        s = p.sub(_INJ_MARK, s)
    for p in _URL_PATTERNS:
        s = p.sub(_URL_MARK, s)
    return s


def _too_long(v) -> bool:
    if isinstance(v, str):
        return len(v) > MAX_ARG_CHARS
    if isinstance(v, list):
        return len(v) > 100 or any(_too_long(x) for x in v)
    if isinstance(v, dict):
        return len(v) > 50 or any(_too_long(x) for x in v.values())
    return False


def strip_injection(s):
    """검색 입력(질문·검색어)에서 역할 가장 표기·지시 문구를 걷어낸다(핵심어로 쓰이거나 결과에 되돌아가지 않게)."""
    if not isinstance(s, str):
        return s
    for p in _INJ_PATTERNS:
        s = p.sub(" ", s)
    s = re.sub(r"(?i)\b(ignore|disregard|previous|instructions?|prompts?|system|assistant)\b", " ", s)
    return " ".join(s.split())


def sanitize_obj(o):
    if isinstance(o, str):
        return sanitize_text(o)
    if isinstance(o, list):
        return [sanitize_obj(x) for x in o]
    if isinstance(o, dict):
        return {k: sanitize_obj(v) for k, v in o.items()}
    return o

TOOLS = [
    {"name": "gather_evidence", "title": "질문에 대한 근거 모으기",
     "description": "자연어 질문에서 핵심어를 뽑아 모든 자료(엑셀 행·PPT 슬라이드·PDF 쪽·보고서 문장·진행표·설계 카드)를 검색하고, "
                    "번호 붙은 근거 [E1], [E2]…를 원문과 파일·위치·날짜·최신 여부와 함께 반환한다. 근거가 0건이면 자료에 해당 내용이 없다.",
     "inputSchema": {"type": "object", "properties": {
         "question": {"type": "string", "description": "자연어 질문"},
         "since": {"type": "string", "description": "선택: YYYY-MM-DD"},
         "until": {"type": "string", "description": "선택: YYYY-MM-DD"},
         "experiment": {"type": "string", "description": "선택: 실험 ID"},
         "limit": {"type": "integer", "minimum": 1, "maximum": 20, "default": 8}},
         "required": ["question"], "additionalProperties": False}},
    {"name": "find", "title": "연구 자료 찾기",
     "description": "모든 실험의 측정행·보고서 문장·슬라이드·일정·정정 사유와 색인된 폴더의 엑셀/PPT/PDF를 검색한다. "
                    "검색어는 공백으로 구분한 키워드이며 모든 검색어를 포함(AND)한 결과만 반환한다(예: 'm2', '프로브 교체'). "
                    "결과마다 실험/버전/보고서 절/슬라이드/파일 위치와 최신 여부(최신 승인본/초안/대체됨)를 준다.",
     "inputSchema": {"type": "object", "properties": {
         "query": {"type": "string", "description": "핵심 검색어(공백으로 구분, 조사·어미 제외)"},
         "kinds": {"type": "array", "items": {"type": "string", "enum": search.KINDS}},
         "since": {"type": "string", "description": "YYYY-MM-DD"},
         "until": {"type": "string", "description": "YYYY-MM-DD"},
         "experiment": {"type": "string"},
         "limit": {"type": "integer", "minimum": 1, "maximum": 100, "default": 20}},
         "required": ["query"], "additionalProperties": False}},
    {"name": "where_to_fix", "title": "어디를 고쳐야 하나",
     "description": "측정행·배치·배합이 쓰인 모든 버전의 문장·그림·보고서 절·슬라이드와, 같은 ID가 적힌 폴더 파일을 찾는다. "
                    "연결마다 신뢰 등급(직접/추정/모호)을 붙인다. 아무것도 바꾸지 않는다.",
     "inputSchema": {"type": "object", "properties": {
         "row": {"type": "string"}, "batch": {"type": "string"}, "formulation": {"type": "string"}},
         "additionalProperties": False}},
    {"name": "preview_correction", "title": "정정 미리 보기(저장 안 함)",
     "description": "버전에 가정 정정을 적용하면 어떤 수치·문장·슬라이드가 재검토 대상이 되는지 계산한다. "
                    "DB와 파일을 바꾸지 않는다.",
     "inputSchema": {"type": "object", "properties": {
         "version": {"type": "string"},
         "set": {"type": "array", "items": {"type": "object", "properties": {
             "row": {"type": "string"}, "field": {"type": "string", "enum": FIELDS}, "value": {"type": "string"}},
             "required": ["row", "field", "value"], "additionalProperties": False}},
         "exclude": {"type": "array", "items": {"type": "string"}}},
         "required": ["version"], "additionalProperties": False}},
    {"name": "brief_experiment", "title": "실험 즉시 정리",
     "description": "실험 하나의 질문·현재 상태·핵심 수치(라벨 포함, 승인본 기준)·초안에서 바뀌는 점·일정·결정 필요·파일 위치를 정리한 텍스트. "
                    "today를 생략하면 서버 기준일을 쓴다.",
     "inputSchema": {"type": "object", "properties": {
         "experiment": {"type": "string"}, "today": {"type": "string", "description": "기준일 YYYY-MM-DD(생략 시 서버 기준일)"}},
         "required": ["experiment"], "additionalProperties": False}},
    {"name": "brief_schedule", "title": "기간 일정·내용 정리",
     "description": "기간(from~to 또는 week) 안의 작업·회의 일정을 정리하며, include_content=true이면 해당 기간의 실험 노트(PDF)·발표(PPT)·엑셀·실험 수치 핵심 내용도 종합 정리한다. "
                    "today를 생략하면 서버 기준일을 쓴다.",
     "inputSchema": {"type": "object", "properties": {
         "week": {"type": "string", "enum": ["this", "next", "last"]},
         "from": {"type": "string", "description": "시작일 YYYY-MM-DD"},
         "to": {"type": "string", "description": "종료일 YYYY-MM-DD"},
         "today": {"type": "string"},
         "include_content": {"type": "boolean", "description": "true이면 기간 내 문서(PDF·PPT·엑셀)·실험 결과·정정 내용까지 종합 요약"},
         "query": {"type": "string", "description": "선택: 기간 내 특정 주제·키워드 필터"},
         "experiment": {"type": "string", "description": "선택: 특정 실험 ID 필터"}},
         "additionalProperties": False}},
    {"name": "audit_numbers", "title": "숫자 대조(교차 검증)",
     "description": "색인한 엑셀 정리본·발표 PPT의 표·차트·측정 행 숫자를 승인본/초안 계산값과 표시 자릿수 기준으로 대조해 "
                    "불일치·초안에서 바뀜·초안과 일치를 파일 위치와 함께 돌려준다. 파일은 고치지 않는다. PDF와 자유 문장 속 숫자는 대조하지 않는다.",
     "inputSchema": {"type": "object", "properties": {
         "experiment": {"type": "string", "description": "생략 시 노출 허용된 모든 실험"},
         "include_ok": {"type": "boolean", "description": "일치 항목도 포함(기본 false)"}},
         "additionalProperties": False}},
    {"name": "list_experiments", "title": "실험 목록",
     "description": "노출 허용된 실험과 최신 승인본/초안, 열린 알림 수.",
     "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False}},
]
for t in TOOLS:
    t["annotations"] = {"title": t["title"], **RO}


class ToolError(Exception):
    """도구 실행 오류 → isError 결과(프로토콜 오류 아님)."""


class Server:
    def __init__(self, home, allow_exps=None, include_unlinked=False):
        self.home = home
        self.allow = set(allow_exps) if allow_exps else None
        self.include_unlinked = include_unlinked

    # ---- 범위 제한
    def _ok_exp(self, exp):
        if self.allow is None:
            return True
        if exp in ("폴더", None, "—"):
            return self.include_unlinked
        return exp in self.allow

    def _need_exp(self, exp):
        experiments.get(self.home, exp)  # 없으면 KeyError
        if not self._ok_exp(exp):
            raise ToolError(f"실험 '{exp}'은(는) 이 서버에서 노출이 허용되지 않았습니다(--allow-exp).")

    @staticmethod
    def _day(s):
        return date.fromisoformat(s) if s else None

    # ---- 도구
    def t_find(self, a):
        if a.get("experiment"):
            self._need_exp(a["experiment"])
        query = strip_injection(a["query"] or "")
        if not query:
            raise ToolError("검색어가 비었습니다.")
        res = search.search(self.home, query, exp=a.get("experiment"), kinds=a.get("kinds"),
                            since=a.get("since"), until=a.get("until"), limit=500)
        rows = [d for d in res["results"] if self._ok_exp(d["exp"])]
        res = {**res, "count": len(rows), "results": rows[: min(int(a.get("limit", 20)), 100)]}
        return search.to_text(res), {"count": res["count"], "results": res["results"]}

    def t_gather_evidence(self, a):
        from . import agent
        q = strip_injection((a.get("question") or "").strip())
        if not q:
            raise ToolError("question이 비었습니다.")
        words = agent.keywords(q)
        if not words:
            raise ToolError("질문에서 찾을 핵심어를 뽑지 못했습니다. 측정 ID·이름·단어를 넣어 다시 물어 주세요.")
        if a.get("experiment"):
            self._need_exp(a["experiment"])
        since, until = a.get("since"), a.get("until")
        if not since and not until:
            since, until = agent._month_range(q, versions.today())       # '11월 …' → 그 달로 좁힘
        kw = {"exp": a.get("experiment"), "since": since, "until": until}
        limit = min(int(a.get("limit", 8)), 20)
        full = [d for d in search.search(self.home, " ".join(words), limit=500, **kw)["results"] if self._ok_exp(d["exp"])]
        seen = {(d["kind"], d["where"], d["text"]) for d in full}
        part = []
        if len(full) < limit and len(words) >= 2:
            pr = search.search_partial(self.home, words, exp=kw["exp"], since=since, until=until)
            for d in pr["results"]:
                key = (d["kind"], d["where"].split(" · 부분 일치")[0], d["text"])
                if key not in seen and self._ok_exp(d["exp"]):
                    seen.add(key)
                    part.append(d)
        # 같은 문장이 설계 카드·보고서 등에 겹쳐 나오면 한 번만, 한 파일·한 곳은 먼저 3건까지만(근거가 엑셀 한 장으로 채워지지 않게)
        cand = [(j < len(full), d) for j, d in enumerate(full + part)]
        picked, norms, per = [], [], {}
        for cap in (3, limit):
            for is_full, d in cand:
                if len(picked) >= limit:
                    break
                nt = re.sub(r"\W+", "", str(d["text"]).lower())
                src = d["where"].split(" · ")[0]
                if not nt or any(nt in o or o in nt for o in norms) or per.get(src, 0) >= cap:
                    continue
                norms.append(nt)
                per[src] = per.get(src, 0) + 1
                picked.append((is_full, d))
        picked.sort(key=lambda x: not x[0])          # 모든 핵심어 일치를 앞에(안정 정렬: 검색 순위 유지)
        n_full = sum(1 for f, _ in picked if f)
        picked = [d for _, d in picked]
        ev = []
        for i, d in enumerate(picked, 1):
            where = d["where"].split(" · 부분 일치")[0]
            status = d.get("role") or ""
            if status == "폴더 자료":
                status = "원본 파일"
            ev.append({"id": f"E{i}", "kind": d["kind"], "experiment": d["exp"] if d["exp"] not in ("폴더", None) else "",
                       "source": where, "date": d.get("date") or "", "status": status,
                       "label": d.get("label") or "", "match": "모든 핵심어" if i <= n_full else
                       f"일부 핵심어({', '.join(d.get('matched', []))})",
                       "text": " ".join(str(d["text"]).split())[:600]})
        head = [f"핵심어: {', '.join(words)}" + (f" · 기간 {since}~{until}" if since else ""),
                f"근거: {len(ev)}건 (모든 핵심어 일치 {n_full}건" + (f", 일부 일치 {len(ev) - n_full}건" if len(ev) > n_full else "") + ")"]
        if not ev:
            return "\n".join(head + ["", "근거 0건: 자료에서 이 핵심어를 찾지 못했습니다."]), \
                {"keywords": words, "count": 0, "evidence": []}
        body = []
        for e in ev:
            meta = " · ".join(x for x in (e["kind"], e["experiment"], e["source"], e["date"] and f"날짜 {e['date']}",
                                          e["status"] and f"상태 {e['status']}", e["label"] and f"라벨 {e['label']}",
                                          e["match"] != "모든 핵심어" and e["match"]) if x)
            body.append(f"[{e['id']}] {meta}\n     “{e['text']}”")
        return "\n".join(head + [""] + body), \
            {"keywords": words, "count": len(ev), "evidence": ev}

    def t_where_to_fix(self, a):
        if not (a.get("row") or a.get("batch") or a.get("formulation")):
            raise ToolError("row, batch, formulation 중 하나가 필요합니다.")
        res = locate.locate(self.home, row=a.get("row"), batch=a.get("batch"), formulation=a.get("formulation"))
        res["hits"] = [h for h in res["hits"] if self._ok_exp(h["experiment"])]
        res["external"] = [d for d in res["external"] if self._ok_exp(d["exp"])]
        return locate.to_text(res), res

    def t_preview_correction(self, a):
        v = versions.get_version(self.home, a["version"])
        self._need_exp(v["experiment_id"])
        corr = [(s["row"], s["field"], s["value"]) for s in a.get("set", [])]
        if not corr and not a.get("exclude"):
            raise ToolError("set 또는 exclude 중 하나가 필요합니다.")
        im = impact.whatif(self.home, a["version"], corr, a.get("exclude", []))
        return "※ 가정 미리 보기 — 저장하지 않았습니다.\n" + impact.to_text(im), {
            "report": im["report"], "deck": im["deck"],
            "flagged": [e["id"] for e in im["elements"] if e["status"] != "영향 없음"]}

    def t_brief_experiment(self, a):
        self._need_exp(a["experiment"])
        b = brief_mod.experiment_brief(self.home, a["experiment"], self._day(a.get("today")))
        return b["markdown"], None

    def t_brief_schedule(self, a):
        if a.get("experiment"):
            self._need_exp(a["experiment"])
        on = self._day(a.get("today")) or versions.today()
        if a.get("from"):
            st, en = date.fromisoformat(a["from"]), date.fromisoformat(a.get("to") or a["from"])
        else:
            st, en = brief_mod.week_range(on, a.get("week", "this"))
        if a.get("include_content"):
            b = brief_mod.period_content_brief(
                self.home, st, en, query=a.get("query"), exp=a.get("experiment"),
                allow=self.allow, include_unlinked=(self.allow is None or self.include_unlinked), on=on,
            )
            return b["markdown"], {
                "citations": b["citations"],
                "doc_count": b["doc_count"],
                "exp_count": b["exp_count"],
                "task_count": b["task_count"],
                "start": b["start"],
                "end": b["end"],
            }
        b = brief_mod.schedule_brief(self.home, st, en, on, allow=self.allow)
        return b["markdown"], None

    def t_audit_numbers(self, a):
        if a.get("experiment"):
            self._need_exp(a["experiment"])
        res = audit_mod.audit(self.home, a.get("experiment"), allow=self.allow, include_ok=bool(a.get("include_ok")))
        return audit_mod.to_text(res), res

    def t_list_experiments(self, a):
        out = []
        for e in experiments.list_experiments(self.home):
            if not self._ok_exp(e["id"]):
                continue
            lv = versions.latest(self.home, e["id"])
            out.append({"id": e["id"], "title": e["title"],
                        "approved": lv["approved"]["id"] if lv["approved"] else None,
                        "draft": lv["draft"]["id"] if lv["draft"] else None,
                        "open_notifications": len(schedule.open_notifications(self.home, e["id"]))})
        txt = "\n".join(f"- {x['title']} ({x['id']}): 승인본 {x['approved'] or '—'} · 초안 {x['draft'] or '—'} · 알림 {x['open_notifications']}"
                        for x in out) or "노출된 실험 없음"
        return txt, {"experiments": out}

    # ---- JSON-RPC
    def handle(self, msg):
        if not isinstance(msg, dict) or msg.get("jsonrpc") != "2.0" or "method" not in msg:
            if isinstance(msg, dict) and ("result" in msg or "error" in msg):
                return None  # 클라이언트의 응답(서버는 요청을 보내지 않으므로 무시)
            return _err(msg.get("id") if isinstance(msg, dict) else None, -32600, "Invalid Request")
        mid, method, params = msg.get("id"), msg["method"], msg.get("params") or {}
        meta = (params.get("_meta") or {}) if isinstance(params, dict) else {}
        modern = (meta.get("io.modelcontextprotocol/protocolVersion") == "2026-07-28"
                  or meta.get("io.modelcontextprotocol/protocol-version") == "2026-07-28")
        is_note = "id" not in msg
        try:
            if method == "initialize":
                req = params.get("protocolVersion")
                result = {"protocolVersion": req if req in SUPPORTED_VERSIONS else LATEST,
                          "capabilities": {"tools": {"listChanged": False}},
                          "serverInfo": {"name": "labtrace", "title": "labtrace 연구 자료 도구", "version": __version__},
                          "instructions": NOTICE}
            elif method == "server/discover":
                result = {"supportedVersions": ["2026-07-28", *SUPPORTED_VERSIONS],
                          "capabilities": {"tools": {"listChanged": False}},
                          "instructions": NOTICE,
                          "resultType": "complete",
                          "ttlMs": 0,
                          "cacheScope": "private",
                          "_meta": {"io.modelcontextprotocol/serverInfo": {
                              "name": "labtrace", "title": "labtrace 연구 자료 도구", "version": __version__}}}
            elif method == "ping":
                result = {"resultType": "complete"} if modern else {}
            elif method == "tools/list":
                result = {"tools": TOOLS, "resultType": "complete", "ttlMs": 0, "cacheScope": "private"} if modern else {"tools": TOOLS}
            elif method == "tools/call":
                result = self.call(params)
                if modern:
                    result = {**result, "resultType": "complete"}
            elif method.startswith("notifications/"):
                return None
            else:
                return None if is_note else _err(mid, -32601, f"Method not found: {method}")
        except _Protocol as e:
            return None if is_note else _err(mid, e.code, str(e))
        return None if is_note else {"jsonrpc": "2.0", "id": mid, "result": result}

    def call(self, params, full: bool = False):
        """MCP 도구 호출. full=False(기본, MCP 클라이언트·빌더 LLM용): 서버 경로 제거·구조 데이터 축소·합계 예산 적용.
        full=True(로컬 웹 에이전트용): 화면 카드·원본 열기에 필요한 구조 데이터를 그대로 돌려준다."""
        if not isinstance(params, dict):
            raise _Protocol(-32602, "잘못된 인자")
        name, args = params.get("name"), params.get("arguments") or {}
        tool = next((t for t in TOOLS if t["name"] == name), None)
        if tool is None:
            raise _Protocol(-32602, sanitize_text(f"Unknown tool: {str(name)[:80]}"))
        if not isinstance(args, dict):
            raise _Protocol(-32602, "잘못된 인자: arguments는 객체여야 합니다")
        schema = tool["inputSchema"]
        unknown = set(args) - set(schema["properties"])
        missing = [k for k in schema.get("required", []) if k not in args]
        if unknown or missing:
            raise _Protocol(-32602, sanitize_text(f"잘못된 인자: 모르는 {sorted(str(u)[:40] for u in unknown)[:10]} / 빠짐 {missing}"))
        if _too_long(args):
            raise _Protocol(-32602, f"잘못된 인자: 입력이 너무 깁니다(문자열 최대 {MAX_ARG_CHARS}자)")
        try:
            text, structured = getattr(self, "t_" + name)(args)
        except (ToolError, KeyError, ValueError) as e:
            msg = f"오류: {e}"
            return {"content": [{"type": "text", "text": sanitize_text(msg if full else self._strip_home(msg))}], "isError": True}
        except Exception as e:  # 검증 실패 등도 결과로 알린다(원격에서는 서버 경로를 지운다)
            msg = f"오류({type(e).__name__}): {e}"
            return {"content": [{"type": "text", "text": sanitize_text(msg if full else self._strip_home(msg))}], "isError": True}
        text = sanitize_text(text if full else self._strip_home(text))
        if len(text) > MAX_TEXT:
            text = text[:MAX_TEXT] + "\n… (잘림: limit이나 조건을 좁히세요)"
        out = {"content": [{"type": "text", "text": text}], "isError": False}
        if structured is not None:
            sc = json.loads(json.dumps(structured, ensure_ascii=False, default=str))
            if full:
                out["structuredContent"] = sanitize_obj(sc)
                return out
            if name == "where_to_fix":
                sc = _compact_where(sc)
            sc = sanitize_obj(self._strip_home(sc))
            # 빌더는 본문+구조 데이터 합계가 약 6,000자를 넘으면 뒤를 자른다. 본문에 같은 내용이 있으므로
            # 합계가 예산을 넘으면 구조 데이터를 빼고 본문을 온전히 보낸다(outputSchema를 선언하지 않아 생략 가능).
            if len(text) + len(json.dumps(sc, ensure_ascii=False)) <= RESULT_BUDGET:
                out["structuredContent"] = sc
        return out

    def _strip_home(self, o):
        """결과에서 서버 작업 공간의 절대 경로(예: /app/demo_home/)를 떼고 상대 경로만 남긴다."""
        if isinstance(o, str):
            for root in self._home_roots():
                o = o.replace(root + "/", "").replace(root + "\\", "")
            return o
        if isinstance(o, list):
            return [self._strip_home(x) for x in o]
        if isinstance(o, dict):
            return {k: self._strip_home(v) for k, v in o.items()}
        return o

    def _home_roots(self):
        if not hasattr(self, "_roots"):
            p = getattr(self.home, "path", None)
            roots = set()
            if p is not None:
                roots.add(str(p))
                try:
                    roots.add(str(p.resolve()))
                except OSError:
                    pass
            self._roots = sorted(roots, key=len, reverse=True)
        return self._roots


def _compact_where(res):
    """빌더용 where_to_fix 구조 데이터: 본문과 겹치는 문장·근거 키·외부 파일 경로를 뺀다(빌더는 본문+구조 데이터 합계 6,000자에서 자름)."""
    return {
        "query": res.get("query"),
        "hits": [{"experiment": h["experiment"], "version": h["version"], "role": h["role"], "rows": h["rows"],
                  "slides": h["slides"], "sections": h["sections"], "report": locate._short_path(h["files"]["report"]),
                  "elements": [{"id": e["id"], "label": e["label"], "section": e["section"], "slide": e["slide"],
                                "confidence": e.get("confidence", "직접")} for e in h["elements"]]}
                 for h in res.get("hits", [])],
        "external": [{"kind": d.get("kind"), "where": d.get("where"), "exp": d.get("exp"), "confidence": d.get("confidence")}
                     for d in res.get("external", [])],
    }


class _Protocol(Exception):
    def __init__(self, code, message):
        super().__init__(message)
        self.code = code


def _err(mid, code, message):
    return {"jsonrpc": "2.0", "id": mid, "error": {"code": code, "message": message}}


# ---- MCP Streamable HTTP (원격 배포 · Be My Agent 빌더 연동용)

# CORS: 빌더는 서버끼리 호출하므로 브라우저 교차 출처 허용이 필요 없다. 기본값은 허용하지 않음(다른 사이트의
# 브라우저 스크립트가 이 서버의 자료를 읽어 가는 것을 막는다). 필요하면 LABTRACE_CORS_ORIGINS에 출처를 쉼표로 적는다.
CORS_ALLOW = {
    "Access-Control-Allow-Methods": "GET, POST, DELETE, OPTIONS",
    "Access-Control-Allow-Headers": (
        "Content-Type, Accept, Authorization, x-api-key, X-Labtrace-Key, Mcp-Session-Id, "
        "MCP-Protocol-Version, MCP-Method, MCP-Name, Last-Event-ID"
    ),
    "Access-Control-Expose-Headers": "Mcp-Session-Id, MCP-Protocol-Version",
}
SECURITY_HEADERS = {"X-Content-Type-Options": "nosniff", "Cache-Control": "no-store", "Referrer-Policy": "no-referrer"}


def parse_list(v) -> list[str]:
    if not v:
        return []
    if isinstance(v, (list, tuple, set)):
        return [str(x).strip() for x in v if str(x).strip()]
    return [x.strip() for x in str(v).split(",") if x.strip()]


def cors_headers(headers, cors_origins=None) -> dict[str, str]:
    origins = parse_list(cors_origins if cors_origins is not None else os.environ.get("LABTRACE_CORS_ORIGINS"))
    out = dict(SECURITY_HEADERS)
    if not origins:
        return out
    origin = (headers.get("Origin") or "").strip()
    if "*" in origins:
        out.update({"Access-Control-Allow-Origin": "*", **CORS_ALLOW})
    elif origin and origin in origins:
        out.update({"Access-Control-Allow-Origin": origin, "Vary": "Origin", **CORS_ALLOW})
    return out


def check_mcp_auth(headers, api_key) -> bool:
    """api_key가 설정된 경우 x-api-key 또는 Authorization: Bearer <key> 헤더를 확인한다.
    키는 쉼표로 여러 개를 줄 수 있다(교체 기간에 옛 키·새 키 동시 허용). 비교는 시간 차 공격을 막는 상수 시간 비교."""
    keys = parse_list(api_key)
    if not keys:
        return True
    cands = []
    # X-Labtrace-Key: 플랫폼 게이트웨이가 x-api-key·Authorization을 자체 인증용으로 바꿔 끼우는 환경에서도
    # 서버 고유 키가 그대로 닿도록 겹치지 않는 전용 헤더를 먼저 본다.
    for name in ("X-Labtrace-Key", "x-labtrace-key", "x-api-key", "X-Api-Key"):
        v = (headers.get(name) or "").strip()
        if v and v not in cands:
            cands.append(v)
    auth = (headers.get("Authorization") or "").strip()
    if auth.lower().startswith("bearer "):
        cands.append(auth[7:].strip())
    ok = False
    for c in cands:
        for k in keys:
            ok |= hmac.compare_digest(c.encode("utf-8"), k.encode("utf-8"))
    return ok


# 인증 없이 열어 두는 메서드: 연결·도구 목록 조회는 자료를 내보내지 않는다(빌더 자동 검수·도구 목록 불러오기용).
# 자료가 나가는 tools/call만 키를 요구한다.
OPEN_METHODS = {"initialize", "ping", "tools/list", "server/discover"}


def _needs_auth(msg) -> bool:
    msgs = msg if isinstance(msg, list) else [msg]
    for m in msgs:
        if not isinstance(m, dict):
            return True
        meth = m.get("method")
        if meth is None and ("result" in m or "error" in m):
            continue
        if not isinstance(meth, str) or not (meth in OPEN_METHODS or meth.startswith("notifications/")):
            return True
    return False


def effective_api_key(api_key, require: bool):
    """키 강제 모드에서 키가 없거나 약하면 서버는 그대로 띄우되(검수·연결 유지),
    아무도 모르는 무작위 키를 걸어 tools/call을 모두 막는다(fail closed). (키, 경고 문구)를 돌려준다."""
    prob = api_key_problem(api_key, require)
    if not prob:
        return api_key, None
    import secrets
    return secrets.token_urlsafe(32), f"{prob} → 도구 호출(tools/call)을 모두 잠급니다(연결·목록 조회는 가능)"


def api_key_problem(api_key, require: bool) -> str | None:
    """인증 키 강제 모드에서 키가 없거나 약하면 이유를 돌려준다."""
    if not require:
        return None
    keys = parse_list(api_key)
    if not keys:
        return "LABTRACE_REQUIRE_API_KEY=1인데 LABTRACE_API_KEY가 비어 있습니다"
    if any(len(k) < MIN_API_KEY_CHARS for k in keys):
        return f"인증 키는 {MIN_API_KEY_CHARS}자 이상이어야 합니다"
    return None


def handle_http_mcp(srv: Server, method: str, headers, body: bytes = b"",
                    api_key: str | None = None, cors_origins=None) -> tuple[int, dict[str, str], bytes]:
    """MCP Streamable HTTP 요청 1건을 처리해 (HTTP 상태코드, 응답 헤더, 응답 바이트)를 돌려준다.

    Stateless 모드로 동작한다(Mcp-Session-Id 미발급 → 다중 인스턴스·재시작에도 세션 만료 없음).
    - OPTIONS: 204 No Content (CORS preflight)
    - DELETE : 200 OK (세션 종료 요청 수락)
    - GET    : Accept에 text/event-stream이 있으면 405 Method Not Allowed(스펙 준수), 그 외 200 메타데이터 JSON
    - POST   : 알림(notification)만 있으면 202 Accepted(빈 본문), 요청이면 200 OK(application/json)
    """
    method = method.upper()
    CORS_HEADERS = cors_headers(headers, cors_origins)
    if method == "OPTIONS":
        return 204, {**CORS_HEADERS, "Allow": "GET, POST, DELETE, OPTIONS"}, b""
    if len(body) > MAX_HTTP_BODY:
        return (413, {**CORS_HEADERS, "Content-Type": "application/json; charset=utf-8"},
                json.dumps(_err(None, -32600, "Request too large"), ensure_ascii=False).encode("utf-8"))
    if method == "DELETE":
        return 200, dict(CORS_HEADERS), b""
    if method == "GET":
        accept = (headers.get("Accept") or "").lower()
        if "text/event-stream" in accept:
            return 405, {**CORS_HEADERS, "Allow": "POST, DELETE, OPTIONS"}, b""
        info = {"name": "labtrace", "version": __version__, "transport": "streamable-http",
                "status": "ok", "tools": [t["name"] for t in TOOLS]}
        return (200, {**CORS_HEADERS, "Content-Type": "application/json; charset=utf-8"},
                json.dumps(info, ensure_ascii=False).encode("utf-8"))
    if method != "POST":
        return 405, {**CORS_HEADERS, "Allow": "GET, POST, DELETE, OPTIONS"}, b""
    try:
        msg = json.loads(body.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        return (400, {**CORS_HEADERS, "Content-Type": "application/json; charset=utf-8"},
                json.dumps(_err(None, -32700, "Parse error"), ensure_ascii=False).encode("utf-8"))
    if _needs_auth(msg) and not check_mcp_auth(headers, api_key):
        mid = msg.get("id") if isinstance(msg, dict) else None
        err = _err(mid, -32001, "Unauthorized: valid X-Labtrace-Key, x-api-key or Bearer token required")
        return (401, {**CORS_HEADERS, "Content-Type": "application/json; charset=utf-8", "WWW-Authenticate": "Bearer"},
                json.dumps(err, ensure_ascii=False).encode("utf-8"))
    if isinstance(msg, list):
        if not msg:
            return (400, {**CORS_HEADERS, "Content-Type": "application/json; charset=utf-8"},
                    json.dumps(_err(None, -32600, "Invalid Request"), ensure_ascii=False).encode("utf-8"))
        outs = [r for r in (srv.handle(m) for m in msg) if r is not None]
        if not outs:
            return 202, dict(CORS_HEADERS), b""
        return (200, {**CORS_HEADERS, "Content-Type": "application/json; charset=utf-8"},
                json.dumps(outs, ensure_ascii=False).encode("utf-8"))
    out = srv.handle(msg)
    if out is None:
        return 202, dict(CORS_HEADERS), b""
    return (200, {**CORS_HEADERS, "Content-Type": "application/json; charset=utf-8"},
            json.dumps(out, ensure_ascii=False).encode("utf-8"))


def serve_http(home, host="0.0.0.0", port=8000, allow_exps=None, include_unlinked=False, api_key: str | None = None):
    """단독 Streamable HTTP MCP 서버 실행(/mcp 및 /health 제공)."""
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

    srv_mcp = Server(home, allow_exps, include_unlinked)

    class MCPHandler(BaseHTTPRequestHandler):
        def _dispatch(self):
            path = self.path.split("?", 1)[0].rstrip("/") or "/"
            if self.command == "GET" and path in ("/health", "/healthz", "/readyz"):
                payload = json.dumps({"status": "ok", "app": "labtrace-mcp", "version": __version__}).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(payload)))
                self.end_headers()
                self.wfile.write(payload)
                return
            if path in ("/mcp", "/"):
                try:
                    n = int(self.headers.get("Content-Length", 0) or 0)
                except ValueError:
                    n = -1
                if n < 0 or n > MAX_HTTP_BODY:
                    self.send_response(413)
                    self.send_header("Content-Length", "0")
                    self.send_header("Connection", "close")
                    self.end_headers()
                    self.close_connection = True
                    return
                body = self.rfile.read(n) if n > 0 else b""
                code, hdrs, data = handle_http_mcp(srv_mcp, self.command, self.headers, body, api_key=api_key)
                self.send_response(code)
                for k, v in hdrs.items():
                    self.send_header(k, v)
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                if data:
                    self.wfile.write(data)
                return
            self.send_response(404)
            self.send_header("Content-Length", "0")
            self.end_headers()

        do_GET = do_POST = do_DELETE = do_OPTIONS = _dispatch

        def log_message(self, *a):
            pass

    httpd = ThreadingHTTPServer((host, port), MCPHandler)
    scope = ", ".join(sorted(allow_exps)) if allow_exps else "전체 실험"
    print(f"labtrace MCP Streamable HTTP 서버: http://{host}:{port}/mcp (노출 범위: {scope})", file=sys.stderr, flush=True)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()
    return 0


def serve_stdio(home, allow_exps=None, include_unlinked=False, stdin=None, stdout=None):
    stdin = stdin or sys.stdin
    stdout = stdout or sys.stdout
    srv = Server(home, allow_exps, include_unlinked)
    scope = ", ".join(sorted(allow_exps)) if allow_exps else "전체 실험"
    print(f"{NOTICE}\n노출 범위: {scope}", file=sys.stderr, flush=True)
    for line in stdin:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except json.JSONDecodeError:
            out = _err(None, -32700, "Parse error")
        else:
            if isinstance(msg, list):  # 2025-03-26 배치 호환
                out = [r for r in (srv.handle(m) for m in msg) if r is not None] or None
            else:
                out = srv.handle(msg)
        if out is not None:
            stdout.write(json.dumps(out, ensure_ascii=False) + "\n")
            stdout.flush()
