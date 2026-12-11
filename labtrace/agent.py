"""PC 로컬 에이전트: 한국어 질문 → labtrace 도구 실행 → 답.

원칙
1. 기본은 규칙 기반(언어모델 없음, 네트워크 없음). 질문 속 측정 ID·배치·실험 이름을 DB의 실제 어휘와 맞춰 해석한다.
2. 선택: PC 안의 로컬 LLM(Ollama 또는 OpenAI 호환 로컬 서버: LM Studio, llama.cpp 등).
   - 주소가 localhost/127.0.0.1/::1 이 아니면 거부한다(자료가 PC 밖으로 나가지 않게).
   - 시스템 프록시 설정을 무시하고 직접 연결한다.
   - LLM은 '어떤 도구를 어떤 인자로 부를지'만 고른다. 답의 수치·위치·문장은 labtrace 코드 결과를 그대로 보여 준다.
   - 규칙으로 해석하지 못했을 때만 쓴다.
3. 모든 도구는 읽기 전용(mcp_server.Server 재사용: 인자 검증·노출 범위 동일). 승인·정정·발행은 하지 않는다.
4. 질문 기록(agent_log.jsonl)은 로컬 홈에만 남긴다(설정으로 끌 수 있음) — 검색어·동의어 개선 근거용.
"""
from __future__ import annotations

import json
import re
import urllib.request
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from urllib.parse import urlparse

from . import experiments, versions
from .mcp_server import TOOLS, Server
from .util import now_iso, today

JOSA = sorted(["은", "는", "이", "가", "을", "를", "의", "에", "에서", "에게", "로", "으로", "도", "만", "랑", "이랑",
               "와", "과", "하고", "까지", "부터", "이나", "나", "요", "야", "이야", "라고", "이라고", "라는", "이라는"],
              key=len, reverse=True)
STOP = {"찾아줘", "찾아", "찾기", "찾아봐", "검색", "검색해줘", "어디", "어디에", "어디있어", "있었지", "있지", "있어", "있었나",
        "뭐였지", "뭐야", "좀", "줘", "알려줘", "보여줘", "해줘", "관련", "자료", "내용", "거", "것", "그", "그거", "있던",
        "나왔던", "했던", "언제", "적힌", "써있던", "들어간", "파일", "다시", "혹시", "말이야", "기억", "안나", "나는데",
        "곳", "데", "때", "적", "썼던", "쓴", "적었던", "부분",
        # 설명·요약형 질문의 의문사·요청어(검색어에 섞이면 AND 검색이 0건이 된다: '젤란검이 뭐야?' → '젤란검 뭐')
        "뭐", "왜", "무엇", "무엇인가", "무엇인지", "어떤", "어때", "어떻게", "설명", "설명해줘", "요약", "요약해줘",
        "정리", "알고", "싶어", "궁금해", "궁금", "대해", "대해서", "관해", "관해서"}
GENERIC_TITLE = {"비교", "실험", "농도별", "측정", "분석", "결과", "연구"}
FIELD_KO = {"배치": "batch_id", "제조배치": "batch_id", "값": "value", "측정값": "value", "단위": "unit", "배합": "formulation"}
LOCAL_HOSTS = {"localhost", "127.0.0.1", "::1"}
HELP = """할 수 있는 일 (모두 이 PC 안에서만 처리합니다)
- 찾기:        "m2 어디 있었지?", "프로브 교체 언제였지?", "11월 엑셀에서 C10-2 찾아줘"
- 고칠 곳:     "m2 잘못됐는데 어디 고쳐야 해?", "A2 배치 영향 범위"
- 미리 보기:   "m2 배치를 A1로 고치면 뭐가 바뀌어?", "m4 빼면?"  (저장하지 않음)
- 실험 정리:   "쿠키 실험 정리해줘", "겔 현황"
- 일정 정리:   "이번 주 일정 정리", "다음 주 일정", "2026-12-07~2026-12-13 일정"
- 숫자 대조:   "숫자 맞는지 확인해줘", "PPT 숫자 대조", "쿠키 불일치 점검"  (엑셀·PPT 숫자 ↔ 승인본)
- 목록:        "실험 목록"
승인·정정·발행은 연구자가 직접 합니다(웹 화면/명령)."""


# ---------------------------------------------------------------- 어휘

@dataclass
class Vocab:
    rows: dict = field(default_factory=dict)        # row/measurement id -> {exp}
    batches: dict = field(default_factory=dict)     # batch id -> {exp}
    forms: dict = field(default_factory=dict)       # formulation -> {exp}
    versions: dict = field(default_factory=dict)    # version id -> exp
    exp_words: dict = field(default_factory=dict)   # word -> {exp}
    exps: list = field(default_factory=list)


def build_vocab(home, allow=None) -> Vocab:
    v = Vocab()
    for e in experiments.list_experiments(home):
        if allow and e["id"] not in allow:
            continue
        v.exps.append(e)
        words = {e["id"].lower()} | {w for w in re.split(r"[\s()\[\]·,/_\-]+", e["title"]) if w and w not in GENERIC_TITLE}
        for w in words:
            v.exp_words.setdefault(w.lower(), set()).add(e["id"])
        for ver in versions.list_versions(home, e["id"]):
            v.versions[ver["id"].lower()] = e["id"]
            try:
                rows = versions.context(home, ver["id"])["rows"]
            except Exception:
                continue
            for r in rows:
                for key, bucket in ((r["row_ref"], v.rows), (r["measurement_id"], v.rows),
                                    (r["batch_id"], v.batches), (r["formulation"], v.forms)):
                    if key:
                        bucket.setdefault(key.lower(), set()).add(e["id"])
    return v


def _strip_josa(tok: str, known=None) -> str:
    for j in JOSA:
        if tok.endswith(j) and len(tok) > len(j):
            base = tok[: -len(j)]
            if len(base) < 2 and re.fullmatch(r"[가-힣]", base or "x"):
                continue      # '경도'·'결과'·'농도'의 끝 글자는 조사가 아니다(한 글자만 남기지 않음)
            if known is None or base.lower() in known:
                return base
    return tok


def _tokens(text: str) -> list[str]:
    # 숫자 뒤 단위 기호(%, ℃, ‰)는 붙여 둔다: '4.2%'가 '4.2'로 잘리면 14.2·24.2 같은 숫자에도 걸린다
    return [t.rstrip(".") if not re.search(r"\d\.\d", t) else t
            for t in re.findall(r"[A-Za-z0-9가-힣][\w\-.]*(?:(?<=\d)[%℃‰])?", text)]


def keywords(text: str) -> list[str]:
    """자연어 질문 → 검색 핵심어(조사·어미·의문사·요청어 제거). MCP gather_evidence가 쓴다."""
    out = []
    for raw in _tokens(text):
        w = _strip_josa(raw)
        if _is_function_word(w) or w.lower() in out:
            continue
        out.append(w)
    return out


# ---------------------------------------------------------------- 해석

_ENDING = re.compile(r"(였|었|했|됐|았|겠|하|되|있|없|나왔|봤)(지|나|니|냐|죠|어|어요|나요|지요|던가|더라|던|는지|을까|까|다)?[?？!]*$")


def _is_function_word(w: str) -> bool:
    """검색어에서 뺄 말: 불용어, 불용어로 시작하는 활용형(언제였지), 용언 어미(있었지·했나), 'N월'."""
    lw = w.lower()
    if lw in STOP or re.fullmatch(r"(1[0-2]|0?[1-9])월", w):
        return True
    if any(lw.startswith(x) and len(lw) > len(x) for x in ("언제", "어디", "뭐", "무슨", "어떻게", "있었", "찾아", "알려", "보여",
                                                         "설명", "요약", "궁금", "무엇")):
        return True
    if re.search(r"[가-힣](해줘|해 줘|해주세요|줘|주세요|수록|져|져요)$", w):
        return True       # 요청·서술 어미: '정리해줘', '높을수록', '커져'
    return bool(re.search(r"[가-힣]", w)) and len(w) >= 2 and bool(_ENDING.search(w))

@dataclass
class Intent:
    tool: str | None
    args: dict
    note: str = ""
    clarify: str | None = None
    source: str = "규칙"


def _match_ids(text, vb: Vocab):
    rows, batches, forms, vers, exps = [], [], [], [], []
    for raw in _tokens(text):
        for cand in {raw, _strip_josa(raw)} | {raw[: -len(j)] for j in JOSA if raw.endswith(j) and len(raw) > len(j)}:
            c = cand.lower()
            if c in vb.rows and cand not in rows:
                rows.append(cand)
            elif c in vb.batches and cand not in batches:
                batches.append(cand)
            if c in vb.versions and cand not in vers:
                vers.append(cand)
            if c in vb.exp_words:
                for e in vb.exp_words[c]:
                    if e not in exps:
                        exps.append(e)
            if c in vb.forms and cand not in forms and len(cand) > 1:
                forms.append(cand)
    return rows, batches, forms, vers, exps


def _month_range(text, on: date):
    m = re.search(r"(?<!\d)(1[0-2]|0?[1-9])\s*월", text)
    if not m:
        return None, None
    mo = int(m.group(1))
    y = on.year if mo <= on.month else on.year - 1
    end = date(y + (mo == 12), (mo % 12) + 1, 1)
    return date(y, mo, 1).isoformat(), date.fromordinal(end.toordinal() - 1).isoformat()


def parse(text: str, vb: Vocab, on: date | None = None) -> Intent:
    on = on or today()
    t = text.strip()
    low = t.lower()
    if not t or re.match(r"^(도움말|help|\?|뭐\s*할\s*수)", low):
        return Intent("help", {})
    if re.search(r"실험\s*(목록|리스트|뭐\s*있)|어떤\s*실험", t):
        return Intent("list_experiments", {})
    rows, batches, forms, vers, exps = _match_ids(t, vb)

    # 숫자 대조: "숫자 맞는지 확인", "불일치 점검", "교차 검증", "PPT 숫자 대조"
    if re.search(r"대조|교차\s*검증|불일치|숫자.{0,8}(맞|확인|점검|검증|틀린|다른)|값이\s*다른|맞는지\s*(확인|점검)|오타\s*(찾|점검|확인)", t):
        args = {"experiment": exps[0]} if len(exps) == 1 else {}
        return Intent("audit_numbers", args)

    # 정정 미리 보기: "<행> (의) 배치를 A1로 고치면/바꾸면", "<행> 빼면/제외하면"
    hypo = re.search(r"(고치|바꾸|수정하|변경하|빼|제외하)(면|려면|면은)", t)
    if hypo and rows:
        sets, excl = [], []
        for r in rows:
            m = re.search(re.escape(r) + r"\s*(?:의)?\s*(제조배치|측정값|배치|값|단위|배합)\s*(?:을|를|은|는)?\s*([A-Za-z0-9가-힣.\-]+?)\s*(?:으로|로)\s*(?:고치|바꾸|수정|변경)", t)
            if m:
                sets.append({"row": r, "field": FIELD_KO[m.group(1)], "value": m.group(2)})
            elif re.search(re.escape(r) + r"\s*(?:을|를|은|는)?\s*(?:빼|제외)", t):
                excl.append(r)
        if sets or excl:
            owners = set().union(*(vb.rows.get(r.lower(), set()) for r in rows))
            if vers:
                version = vers[0]
            elif len(owners) == 1:
                version = None  # 실행 시 그 실험의 최신 승인본(없으면 초안)으로 정함
            else:
                return Intent(None, {}, clarify=f"'{', '.join(rows)}'은(는) 여러 실험에 있습니다: {', '.join(sorted(owners))}. "
                                                 "어느 버전 기준인지 'v1에서'처럼 알려 주세요.")
            return Intent("preview_correction", {"version": version, "set": sets, "exclude": excl,
                                                 "_owner": next(iter(owners)) if owners else None})

    # 고칠 곳
    if (rows or batches) and re.search(r"고치|수정|틀렸|틀린|잘못|오류|영향|바뀌|어디어디|정정", t):
        args = {"row": rows[0]} if rows else {"batch": batches[0]}
        return Intent("where_to_fix", args)

    # 명시적 날짜 구간(YYYY-MM-DD ~ YYYY-MM-DD) 정리/일정
    m_range = re.search(r"(\d{4}-\d{2}-\d{2})\s*(?:~|부터|-|에서)\s*(\d{4}-\d{2}-\d{2})", t)
    want_summary = bool(re.search(r"정리|요약|브리핑|내용|자료|문서|노트|발표|종합|현황", t))
    only_sched = bool(re.search(r"일정|스케줄|마감|기한|데드라인", t)) and not bool(re.search(r"내용|자료|문서|노트|발표|종합", t))
    if m_range and (want_summary or only_sched):
        a_out = {"from": m_range.group(1), "to": m_range.group(2), "today": on.isoformat()}
        if not only_sched:
            a_out["include_content"] = True
            if len(exps) == 1:
                a_out["experiment"] = exps[0]
        return Intent("brief_schedule", a_out)

    # 월 단위 / 최근 N일·N주 / 전체 구간 내용 정리 (예: "11월 내용 정리해줘", "최근 2주 자료 요약", "전체 자료 내용 정리")
    since_m, until_m = _month_range(t, on)
    m_recent = re.search(r"최근\s*(\d+)\s*(일|주|달|개월)", t)
    want_content_period = bool(re.search(r"정리|요약|브리핑|종합", t)) and (
        bool(since_m) or bool(m_recent) or bool(re.search(r"지난\s*달|저번\s*달|이번\s*달|전체\s*(자료|내용|문서|기간)", t))
        or bool(re.search(r"(이번\s*주|지난\s*주|저번\s*주).*(내용|자료|문서|노트|발표)", t))
    )
    if want_content_period:
        from datetime import timedelta as _td
        if since_m:
            st_s, en_s = since_m, until_m
        elif m_recent:
            n_val, unit_s = int(m_recent.group(1)), m_recent.group(2)
            days = n_val * (7 if unit_s == "주" else 30 if unit_s in ("달", "개월") else 1)
            st_s, en_s = (on - _td(days=days)).isoformat(), on.isoformat()
        elif re.search(r"지난\s*달|저번\s*달", t):
            first_this = date(on.year, on.month, 1)
            last_prev = first_this - _td(days=1)
            st_s, en_s = date(last_prev.year, last_prev.month, 1).isoformat(), last_prev.isoformat()
        elif re.search(r"이번\s*달", t):
            end_m = date(on.year + (on.month == 12), (on.month % 12) + 1, 1) - _td(days=1)
            st_s, en_s = date(on.year, on.month, 1).isoformat(), end_m.isoformat()
        elif re.search(r"지난\s*주|저번\s*주", t):
            from .brief import week_range
            w1, w2 = week_range(on, "last")
            st_s, en_s = w1.isoformat(), w2.isoformat()
        elif re.search(r"이번\s*주", t):
            from .brief import week_range
            w1, w2 = week_range(on, "this")
            st_s, en_s = w1.isoformat(), w2.isoformat()
        else:
            st_s, en_s = "2000-01-01", "2099-12-31"
        a_out = {"from": st_s, "to": en_s, "today": on.isoformat(), "include_content": True}
        if len(exps) == 1:
            a_out["experiment"] = exps[0]
        return Intent("brief_schedule", a_out)

    # 일정 정리
    if re.search(r"일정|스케줄|마감|기한|데드라인", t):
        if exps and re.search(r"실험", t) and not re.search(r"주|월|~|부터", t):
            return Intent("brief_experiment", {"experiment": exps[0]}, note="실험 정리에 일정이 포함됩니다.")
        week = "next" if re.search(r"다음\s*주|차주", t) else "last" if re.search(r"지난\s*주|저번\s*주", t) else "this"
        return Intent("brief_schedule", {"week": week, "today": on.isoformat()})

    # 실험 정리
    if re.search(r"정리|요약|브리핑|현황|상태|어떻게\s*됐|진행\s*상황", t):
        if len(exps) == 1:
            return Intent("brief_experiment", {"experiment": exps[0], "today": on.isoformat()})
        if len(vb.exps) == 1:
            return Intent("brief_experiment", {"experiment": vb.exps[0]["id"], "today": on.isoformat()})
        cands = [e for e in vb.exps if e["id"] in exps] or vb.exps
        return Intent(None, {}, clarify="어느 실험을 정리할까요? " + " / ".join(f"{e['title']}({e['id']})" for e in cands))

    # 찾기(기본)
    ids = set(x.lower() for x in rows + batches + forms + vers)
    words = []
    for raw in _tokens(t):
        w = raw if raw.lower() in ids else _strip_josa(raw)
        if w.lower() not in ids and _is_function_word(w):
            continue
        if w.lower() in ("엑셀", "excel", "ppt", "피피티", "발표", "발표자료", "슬라이드", "pdf", "피디에프", "논문", "문헌"):
            continue
        words.append(w)
    args = {"query": " ".join(words), "limit": 20}
    if re.search(r"엑셀|excel|원자료", low):
        args["kinds"] = ["엑셀", "측정행"]
    elif re.search(r"ppt|피피티|발표|슬라이드|랩미팅", low):
        args["kinds"] = ["PPT", "문장"]
    elif re.search(r"pdf|피디에프|논문|문헌", low):
        args["kinds"] = ["PDF"]
    since, until = _month_range(t, on)
    if since:
        args["since"], args["until"] = since, until
    if not words:
        return Intent(None, {}, clarify="무엇을 찾을까요? 측정 ID(m2), 배치(A2), 단어(프로브) 등을 넣어 질문해 주세요.")
    return Intent("find", args)


# ---------------------------------------------------------------- 로컬 LLM (선택)

class LocalOnlyError(ValueError):
    pass


def check_local_url(url: str, allow_remote: bool = False) -> str:
    u = urlparse(url)
    if allow_remote:
        if u.scheme not in ("http", "https") or not u.hostname:
            raise LocalOnlyError(f"올바른 HTTP(S) 주소가 아닙니다: {url}")
        return url.rstrip("/")
    if u.scheme not in ("http", "https") or (u.hostname or "").lower() not in LOCAL_HOSTS:
        raise LocalOnlyError(f"로컬 주소만 허용합니다(localhost/127.0.0.1/::1). 거부: {url}")
    return url.rstrip("/")


_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))  # 시스템 프록시 무시: 로컬 직접 연결만


def _post(url, payload, timeout, api_key: str | None = None, allow_remote: bool = False):
    hdrs = {"Content-Type": "application/json"}
    if api_key:
        hdrs["Authorization"] = f"Bearer {api_key}"
    req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), headers=hdrs, method="POST")
    opener = urllib.request.build_opener() if allow_remote else _OPENER
    with opener.open(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


class LocalLLM:
    """kind='ollama' → POST {url}/api/chat ; kind='openai' → POST {url}/v1/chat/completions (LM Studio·llama.cpp·외부 호환 API)."""

    def __init__(self, url, model, kind="ollama", timeout=120, api_key: str | None = None, allow_remote: bool = False):
        self.allow_remote = allow_remote
        self.url = check_local_url(url, allow_remote=allow_remote)
        self.model, self.kind, self.timeout, self.api_key = model, kind, timeout, api_key

    def route(self, question: str, vb: Vocab) -> Intent | None:
        tools = [{"type": "function", "function": {"name": t["name"], "description": t["description"],
                                                    "parameters": t["inputSchema"]}} for t in TOOLS]
        exps = "; ".join(f"{e['id']}={e['title']}" for e in vb.exps)
        sample = ", ".join(sorted(vb.rows)[:15])
        system = ("너는 연구 자료 도우미에서 '도구 선택'만 담당한다. 질문에 맞는 도구 하나를 골라 호출하라. "
                  "답을 직접 쓰거나 수치를 만들지 마라. 실험: " + exps + f". 측정 ID 예: {sample}. "
                  f"오늘: {today().isoformat()}.")
        msgs = [{"role": "system", "content": system}, {"role": "user", "content": question}]
        if self.kind == "ollama":
            data = _post(self.url + "/api/chat", {"model": self.model, "messages": msgs, "tools": tools, "stream": False},
                         self.timeout, api_key=self.api_key, allow_remote=self.allow_remote)
            calls = (data.get("message") or {}).get("tool_calls") or []
        else:
            data = _post(self.url + "/v1/chat/completions", {"model": self.model, "messages": msgs, "tools": tools,
                                                              "tool_choice": "auto"}, self.timeout,
                         api_key=self.api_key, allow_remote=self.allow_remote)
            calls = ((data.get("choices") or [{}])[0].get("message") or {}).get("tool_calls") or []
        if not calls:
            return None
        fn = calls[0].get("function") or {}
        args = fn.get("arguments") or {}
        if isinstance(args, str):
            try:
                args = json.loads(args)
            except json.JSONDecodeError:
                return None
        label = "원격 LLM" if self.allow_remote else "로컬 LLM"
        return Intent(fn.get("name"), args if isinstance(args, dict) else {}, source=f"{label}({self.model})")


# ---------------------------------------------------------------- 실행

def load_settings(home) -> dict:
    import os
    p = Path(home.path) / "settings.json"
    s = {"llm": {"enabled": False, "kind": "ollama", "url": "http://127.0.0.1:11434", "model": ""}, "log_questions": True}
    if p.exists():
        user = json.loads(p.read_text("utf-8"))
        s["llm"].update(user.get("llm", {}))
        s["log_questions"] = user.get("log_questions", True)
    if os.environ.get("LABTRACE_ALLOW_REMOTE_LLM") == "1" and os.environ.get("LABTRACE_LLM_URL") and os.environ.get("LABTRACE_LLM_MODEL"):
        s["llm"] = {
            "enabled": True,
            "kind": os.environ.get("LABTRACE_LLM_KIND", "openai"),
            "url": os.environ["LABTRACE_LLM_URL"],
            "model": os.environ["LABTRACE_LLM_MODEL"],
            "api_key": os.environ.get("LABTRACE_LLM_API_KEY"),
            "allow_remote": True,
        }
    if os.environ.get("LABTRACE_NO_LOG") == "1":
        s["log_questions"] = False
    return s


def save_settings(home, s: dict):
    if s["llm"].get("url"):
        check_local_url(s["llm"]["url"], allow_remote=bool(s["llm"].get("allow_remote")))
    (Path(home.path) / "settings.json").write_text(json.dumps(s, ensure_ascii=False, indent=2), "utf-8")


@dataclass
class Answer:
    question: str
    intent: Intent
    text: str
    is_error: bool = False
    structured: dict | None = None

    def render(self) -> str:
        it = self.intent
        if it.clarify:
            return f"❓ {it.clarify}"
        if it.tool == "help":
            return HELP
        shown = {k: v for k, v in it.args.items() if not k.startswith("_")}
        head = f"🔎 해석: {it.tool}({json.dumps(shown, ensure_ascii=False)}) · {it.source}"
        if it.note:
            head += f" · {it.note}"
        return head + "\n" + self.text


TOOL_KO = {"find": "찾기", "where_to_fix": "고칠 곳", "preview_correction": "정정 미리 보기(저장 안 함)",
           "brief_experiment": "실험 정리", "audit_numbers": "숫자 대조", "brief_schedule": "일정 정리", "list_experiments": "실험 목록"}


class Agent:
    def __init__(self, home, allow=None, llm: LocalLLM | None = None, settings: dict | None = None):
        self.home = home
        self.allow = allow
        self.server = Server(home, allow, include_unlinked=allow is None)
        self.settings = settings or load_settings(home)
        if llm is None and self.settings["llm"].get("enabled") and self.settings["llm"].get("model"):
            c = self.settings["llm"]
            llm = LocalLLM(c["url"], c["model"], c.get("kind", "ollama"),
                           api_key=c.get("api_key"), allow_remote=bool(c.get("allow_remote")))
        self.llm = llm

    def _run(self, it: Intent):
        if it.tool == "preview_correction" and not it.args.get("version"):
            owner = it.args.get("_owner")
            lv = versions.latest(self.home, owner) if owner else {"approved": None, "draft": None}
            base = lv["approved"] or lv["draft"]
            if base is None:
                return "기준이 될 버전이 없습니다.", True, None
            it.args["version"] = base["id"]
            it.note = (it.note + " " if it.note else "") + f"기준: {base['id']}({'최신 승인본' if base['status']=='approved' else '초안'})"
        args = {k: v for k, v in it.args.items() if not k.startswith("_")}
        if it.tool == "preview_correction":
            args = {k: v for k, v in args.items() if v not in ([], None)}
        res = self.server.call({"name": it.tool, "arguments": args}, full=True)
        return res["content"][0]["text"], res.get("isError", False), res.get("structuredContent")

    def ask(self, question: str, on: date | None = None) -> Answer:
        vb = build_vocab(self.home, self.allow)
        it = parse(question, vb, on)
        if it.tool in (None, "help") and not (it.clarify and self.llm):
            ans = Answer(question, it, "")
            self._log(ans)
            return ans
        text, err, st = ("", False, None)
        if it.tool:
            try:
                text, err, st = self._run(it)
            except Exception as e:  # 프로토콜 오류(잘못된 인자 등)
                text, err = f"오류: {e}", True
        weak = it.clarify or err or (it.tool == "find" and st is not None and st.get("count", 0) == 0)
        if weak and self.llm is not None:
            try:
                alt = self.llm.route(question, vb)
            except LocalOnlyError:
                raise
            except Exception as e:
                alt = None
                text += f"\n(로컬 LLM 연결 실패: {type(e).__name__}: {e})"
            if alt and alt.tool in TOOL_KO:
                try:
                    t2, e2, s2 = self._run(alt)
                    if not e2:
                        it, text, err, st = alt, t2, e2, s2
                except Exception as e:
                    text += f"\n(로컬 LLM이 고른 도구 실행 실패: {e})"
        if it.tool == "find" and st is not None and st.get("count", 0) == 0 and not err and len(it.args["query"].split()) >= 2:
            from .search import search_partial
            kw = {k: it.args[k] for k in ("kinds", "since", "until") if k in it.args}
            pr = search_partial(self.home, it.args["query"].split(), **kw)
            pr["results"] = [d for d in pr["results"] if self.server._ok_exp(d["exp"])]
            pr["count"] = len(pr["results"])
            if pr["count"]:
                from .search import to_text
                it.note = (it.note + " " if it.note else "") + "모든 단어 일치 결과가 없어 부분 일치로 찾음"
                text, st = to_text(pr), {"count": pr["count"], "results": pr["results"], "partial": True}
        if it.tool == "find" and st is not None and st.get("count", 0) == 0 and not err:
            text += "\n찾지 못했습니다. 다른 표현(영문/약어/ID)으로 다시 물어보거나 '도움말'을 입력하세요."
        ans = Answer(question, it, text, err, st)
        self._log(ans)
        return ans

    def _log(self, ans: Answer):
        if not self.settings.get("log_questions", True):
            return
        rec = {"at": now_iso(), "q": ans.question, "tool": ans.intent.tool, "source": ans.intent.source,
               "clarify": bool(ans.intent.clarify), "error": ans.is_error,
               "count": (ans.structured or {}).get("count")}
        with open(Path(self.home.path) / "agent_log.jsonl", "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
