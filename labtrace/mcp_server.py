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
import sys
from datetime import date

from . import __version__, audit as audit_mod, brief as brief_mod, experiments, impact, locate, schedule, search, versions

SUPPORTED_VERSIONS = ("2024-11-05", "2025-03-26", "2025-06-18", "2025-11-25")
LATEST = "2025-11-25"
MAX_TEXT = 20000
RO = {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False}
FIELDS = ["formulation", "batch_id", "value", "unit"]

NOTICE = ("labtrace MCP 서버: 이 서버가 돌려주는 실험 자료는 연결한 MCP 클라이언트와 그 클라이언트가 쓰는 "
          "모델 제공자에게 전달됩니다. 미공개 데이터는 --allow-exp로 노출 범위를 제한하세요. "
          "모든 도구는 읽기 전용이며 승인·정정·발행은 할 수 없습니다.")

TOOLS = [
    {"name": "find", "title": "연구 자료 찾기",
     "description": "모든 실험의 측정행·보고서 문장·슬라이드·일정·정정 사유와 색인된 폴더의 엑셀/PPT/PDF를 검색한다. "
                    "검색어는 모두 포함(AND). 결과마다 실험/버전/보고서 절/슬라이드/파일 위치와 최신 여부(최신 승인본/초안/대체됨)를 준다.",
     "inputSchema": {"type": "object", "properties": {
         "query": {"type": "string", "description": "검색어(공백으로 여러 개)"},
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
     "description": "실험 하나의 질문·현재 상태·핵심 수치(라벨 포함, 승인본 기준)·초안에서 바뀌는 점·일정·결정 필요·파일 위치를 정리한 텍스트.",
     "inputSchema": {"type": "object", "properties": {
         "experiment": {"type": "string"}, "today": {"type": "string", "description": "기준일 YYYY-MM-DD(생략 시 오늘)"}},
         "required": ["experiment"], "additionalProperties": False}},
    {"name": "brief_schedule", "title": "일정 정리",
     "description": "기간 안의 작업·회의를 실험별로 정리(기한 경과는 기간 밖이어도 포함).",
     "inputSchema": {"type": "object", "properties": {
         "week": {"type": "string", "enum": ["this", "next", "last"]},
         "from": {"type": "string"}, "to": {"type": "string"}, "today": {"type": "string"}},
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
        res = search.search(self.home, a["query"], exp=a.get("experiment"), kinds=a.get("kinds"),
                            since=a.get("since"), until=a.get("until"), limit=500)
        rows = [d for d in res["results"] if self._ok_exp(d["exp"])]
        res = {**res, "count": len(rows), "results": rows[: min(int(a.get("limit", 20)), 100)]}
        return search.to_text(res), {"count": res["count"], "results": res["results"]}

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
        on = self._day(a.get("today")) or versions.today()
        if a.get("from"):
            st, en = date.fromisoformat(a["from"]), date.fromisoformat(a.get("to") or a["from"])
        else:
            st, en = brief_mod.week_range(on, a.get("week", "this"))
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
        is_note = "id" not in msg
        try:
            if method == "initialize":
                req = params.get("protocolVersion")
                result = {"protocolVersion": req if req in SUPPORTED_VERSIONS else LATEST,
                          "capabilities": {"tools": {"listChanged": False}},
                          "serverInfo": {"name": "labtrace", "title": "labtrace 연구 자료 도구", "version": __version__},
                          "instructions": NOTICE}
            elif method == "ping":
                result = {}
            elif method == "tools/list":
                result = {"tools": TOOLS}
            elif method == "tools/call":
                result = self.call(params)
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
