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

import json
import re
import sys
from datetime import date

from . import __version__, brief as brief_mod, experiments, impact, locate, schedule, search, versions

SUPPORTED_VERSIONS = ("2024-11-05", "2025-03-26", "2025-06-18", "2025-11-25")
LATEST = "2025-11-25"
MAX_TEXT = 20000
RO = {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False}
FIELDS = ["formulation", "batch_id", "value", "unit"]

NOTICE = ("labtrace MCP 서버: 이 서버가 돌려주는 실험 자료는 연결한 MCP 클라이언트와 그 클라이언트가 쓰는 "
          "모델 제공자에게 전달됩니다. 미공개 데이터는 --allow-exp로 노출 범위를 제한하세요. "
          "모든 도구는 읽기 전용이며 승인·정정·발행은 할 수 없습니다.\n"
          "사용법: 설명·요약·'왜' 질문은 gather_evidence를 먼저 호출해 번호 붙은 근거 [E1]…를 받고, 문장마다 [E번호]를 달아 "
          "근거에 적힌 내용만으로 답하세요. 근거가 없으면 '자료에서 확인되지 않음'이라고 답하고 추측하지 마세요. "
          "특정 위치 찾기는 find, 고칠 곳은 where_to_fix, 실험·기간 정리는 brief_experiment·brief_schedule을 쓰세요.")

ANSWER_RULES = (
    "답변 규칙: ① 위 근거 [E번호]에 적힌 내용만으로 답한다. ② 사실을 말하는 문장마다 끝에 [E번호]를 붙인다. "
    "③ 숫자·날짜·단위·ID는 원문 그대로 옮긴다(반올림·환산 금지). ④ 근거가 질문에 답하기에 부족하면 "
    "'자료에서 확인되지 않음'이라고 쓰고 추측하지 않는다. ⑤ '왜'처럼 원인을 묻는데 근거에 원인 설명이 없으면 그렇게 밝히고, "
    "일반 지식을 덧붙일 때는 [자료 밖 일반 지식]이라고 표시해 근거와 섞지 않는다. ⑥ 상태가 '대체됨'인 근거는 최신이 아님을 알린다. "
    "⑦ 끝에 '출처' 목록으로 [E번호] 파일·위치를 적는다."
)

TOOLS = [
    {"name": "gather_evidence", "title": "질문에 대한 근거 모으기",
     "description": "자연어 질문을 그대로 넣으면 핵심어를 뽑아 모든 자료(엑셀 행·PPT 슬라이드·PDF 쪽·보고서 문장·진행표·설계 카드)를 찾고, "
                    "번호 붙은 근거 [E1], [E2]…를 원문 그대로(파일·위치·날짜·최신 여부 포함) 돌려준다. "
                    "'~가 뭐야?', '~ 왜 그랬어?', '~ 요약해줘', '~에 대해 알려줘'처럼 설명·요약이 필요한 질문에는 이 도구를 먼저 쓰고, "
                    "결과에 함께 오는 답변 규칙대로 문장마다 [E번호]를 달아 답한다. 근거가 0건이면 자료에 없다는 뜻이다.",
     "inputSchema": {"type": "object", "properties": {
         "question": {"type": "string", "description": "사용자 질문 원문(그대로 넣는다)"},
         "since": {"type": "string", "description": "선택: YYYY-MM-DD"},
         "until": {"type": "string", "description": "선택: YYYY-MM-DD"},
         "experiment": {"type": "string", "description": "선택: 실험 ID"},
         "limit": {"type": "integer", "minimum": 1, "maximum": 20, "default": 8}},
         "required": ["question"], "additionalProperties": False}},
    {"name": "find", "title": "연구 자료 찾기",
     "description": "모든 실험의 측정행·보고서 문장·슬라이드·일정·정정 사유와 색인된 폴더의 엑셀/PPT/PDF를 검색한다. "
                    "검색어는 조사·어미를 뺀 핵심 키워드 1~2개로 짧게 넣는다(예: 'm2', '프로브 교체', '오븐 예열', '재확인'). "
                    "모든 검색어를 포함(AND)한 결과마다 실험/버전/보고서 절/슬라이드/파일 위치와 최신 여부(최신 승인본/초안/대체됨)를 준다.",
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
                    "DB와 파일을 바꾸지 않는다. 실제 정정은 연구자가 labtrace propose로 한다.",
     "inputSchema": {"type": "object", "properties": {
         "version": {"type": "string"},
         "set": {"type": "array", "items": {"type": "object", "properties": {
             "row": {"type": "string"}, "field": {"type": "string", "enum": FIELDS}, "value": {"type": "string"}},
             "required": ["row", "field", "value"], "additionalProperties": False}},
         "exclude": {"type": "array", "items": {"type": "string"}}},
         "required": ["version"], "additionalProperties": False}},
    {"name": "brief_experiment", "title": "실험 즉시 정리",
     "description": "실험 하나의 질문·현재 상태·핵심 수치(라벨 포함, 승인본 기준)·초안에서 바뀌는 점·일정·결정 필요·파일 위치를 정리한 텍스트. "
                    "today는 사용자가 특정 기준일을 명시했을 때만 넣고 평소에는 생략한다.",
     "inputSchema": {"type": "object", "properties": {
         "experiment": {"type": "string"}, "today": {"type": "string", "description": "기준일 YYYY-MM-DD(생략 시 서버 기준일)"}},
         "required": ["experiment"], "additionalProperties": False}},
    {"name": "brief_schedule", "title": "기간 일정·내용 정리",
     "description": "기간(from~to 또는 week) 안의 작업·회의 일정을 정리하며, include_content=true이면 해당 기간의 실험 노트(PDF)·발표(PPT)·엑셀·실험 수치 핵심 내용도 종합 정리한다. "
                    "today는 사용자가 특정 기준일을 명시했을 때만 넣고 평소에는 생략한다.",
     "inputSchema": {"type": "object", "properties": {
         "week": {"type": "string", "enum": ["this", "next", "last"]},
         "from": {"type": "string", "description": "시작일 YYYY-MM-DD"},
         "to": {"type": "string", "description": "종료일 YYYY-MM-DD"},
         "today": {"type": "string"},
         "include_content": {"type": "boolean", "description": "true이면 기간 내 문서(PDF·PPT·엑셀)·실험 결과·정정 내용까지 종합 요약"},
         "query": {"type": "string", "description": "선택: 기간 내 특정 주제·키워드 필터"},
         "experiment": {"type": "string", "description": "선택: 특정 실험 ID 필터"}},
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
        res = search.search(self.home, a["query"], exp=a.get("experiment"), kinds=a.get("kinds"),
                            since=a.get("since"), until=a.get("until"), limit=500)
        rows = [d for d in res["results"] if self._ok_exp(d["exp"])]
        res = {**res, "count": len(rows), "results": rows[: min(int(a.get("limit", 20)), 100)]}
        return search.to_text(res), {"count": res["count"], "results": res["results"]}

    def t_gather_evidence(self, a):
        from . import agent
        q = (a.get("question") or "").strip()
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
        head = [f"질문: {q}", f"핵심어: {', '.join(words)}" + (f" · 기간 {since}~{until}" if since else ""),
                f"근거: {len(ev)}건 (모든 핵심어 일치 {n_full}건" + (f", 일부 일치 {len(ev) - n_full}건" if len(ev) > n_full else "") + ")"]
        if not ev:
            return "\n".join(head + ["", "이 질문에 대한 근거를 자료에서 찾지 못했습니다. 자료에 없는 내용이므로 추측해 답하지 말고, "
                                           "다른 표현(ID·영문·약어)으로 다시 묻도록 안내하세요."]), \
                {"question": q, "keywords": words, "count": 0, "evidence": [], "rules": ANSWER_RULES}
        body = []
        for e in ev:
            meta = " · ".join(x for x in (e["kind"], e["experiment"], e["source"], e["date"] and f"날짜 {e['date']}",
                                          e["status"] and f"상태 {e['status']}", e["label"] and f"라벨 {e['label']}",
                                          e["match"] != "모든 핵심어" and e["match"]) if x)
            body.append(f"[{e['id']}] {meta}\n     “{e['text']}”")
        return "\n".join(head + [""] + body + ["", ANSWER_RULES]), \
            {"question": q, "keywords": words, "count": len(ev), "evidence": ev, "rules": ANSWER_RULES}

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

    def call(self, params):
        name, args = params.get("name"), params.get("arguments") or {}
        tool = next((t for t in TOOLS if t["name"] == name), None)
        if tool is None:
            raise _Protocol(-32602, f"Unknown tool: {name}")
        schema = tool["inputSchema"]
        unknown = set(args) - set(schema["properties"])
        missing = [k for k in schema.get("required", []) if k not in args]
        if unknown or missing or not isinstance(args, dict):
            raise _Protocol(-32602, f"잘못된 인자: 모르는 {sorted(unknown)} / 빠짐 {missing}")
        try:
            text, structured = getattr(self, "t_" + name)(args)
        except (ToolError, KeyError, ValueError) as e:
            return {"content": [{"type": "text", "text": f"오류: {e}"}], "isError": True}
        except Exception as e:  # 검증 실패 등도 결과로 알린다
            return {"content": [{"type": "text", "text": f"오류({type(e).__name__}): {e}"}], "isError": True}
        if len(text) > MAX_TEXT:
            text = text[:MAX_TEXT] + "\n… (잘림: limit이나 조건을 좁히세요)"
        out = {"content": [{"type": "text", "text": text}], "isError": False}
        if structured is not None:
            out["structuredContent"] = json.loads(json.dumps(structured, ensure_ascii=False, default=str))
        return out


class _Protocol(Exception):
    def __init__(self, code, message):
        super().__init__(message)
        self.code = code


def _err(mid, code, message):
    return {"jsonrpc": "2.0", "id": mid, "error": {"code": code, "message": message}}


# ---- MCP Streamable HTTP (원격 배포 · Be My Agent 빌더 연동용)

CORS_HEADERS = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "GET, POST, DELETE, OPTIONS",
    "Access-Control-Allow-Headers": (
        "Content-Type, Accept, Authorization, x-api-key, Mcp-Session-Id, "
        "MCP-Protocol-Version, MCP-Method, MCP-Name, Last-Event-ID"
    ),
    "Access-Control-Expose-Headers": "Mcp-Session-Id, MCP-Protocol-Version",
}


def check_mcp_auth(headers, api_key: str | None) -> bool:
    """api_key가 설정된 경우 x-api-key 또는 Authorization: Bearer <key> 헤더를 확인한다."""
    if not api_key:
        return True
    xkey = (headers.get("x-api-key") or "").strip()
    if xkey == api_key:
        return True
    auth = (headers.get("Authorization") or "").strip()
    if auth.lower().startswith("bearer ") and auth[7:].strip() == api_key:
        return True
    return False


def handle_http_mcp(srv: Server, method: str, headers, body: bytes = b"",
                    api_key: str | None = None) -> tuple[int, dict[str, str], bytes]:
    """MCP Streamable HTTP 요청 1건을 처리해 (HTTP 상태코드, 응답 헤더, 응답 바이트)를 돌려준다.

    Stateless 모드로 동작한다(Mcp-Session-Id 미발급 → 다중 인스턴스·재시작에도 세션 만료 없음).
    - OPTIONS: 204 No Content (CORS preflight)
    - DELETE : 200 OK (세션 종료 요청 수락)
    - GET    : Accept에 text/event-stream이 있으면 405 Method Not Allowed(스펙 준수), 그 외 200 메타데이터 JSON
    - POST   : 알림(notification)만 있으면 202 Accepted(빈 본문), 요청이면 200 OK(application/json)
    """
    method = method.upper()
    if method == "OPTIONS":
        return 204, dict(CORS_HEADERS), b""
    if not check_mcp_auth(headers, api_key):
        err = _err(None, -32001, "Unauthorized: valid x-api-key or Bearer token required")
        return (401, {**CORS_HEADERS, "Content-Type": "application/json; charset=utf-8", "WWW-Authenticate": "Bearer"},
                json.dumps(err, ensure_ascii=False).encode("utf-8"))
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
                n = int(self.headers.get("Content-Length", 0) or 0)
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
