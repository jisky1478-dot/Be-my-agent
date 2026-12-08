"""기간 정리용 '문서 요지' 만들기 — 언어모델 없이, 원문 발췌와 코드 계산만으로.

왜 이렇게 만드는가
- 이전 구간 정리는 문서마다 '앞부분 조각 4개'를 잘라 붙였다. PPT는 표지, 엑셀은 열 이름 줄, PDF는 머리말이 나와
  "무슨 내용인지"가 드러나지 않았다.
- 사람은 기간을 돌아볼 때 ① 언제 무엇이 있었나(날짜 흐름) ② 각 문서의 요지 ③ 여러 문서에 공통으로 나온 주제
  ④ 믿어도 되는가(날짜 기준·읽지 못한 문서)를 본다. 이 모듈은 그 네 가지를 결정적으로 만든다.

문서 유형별 요지
- PPT: 슬라이드 수와 제목 목록(발표의 뼈대) + 신호어(결론·결과·문제·변경·다음 계획 등)가 든 문장.
- 엑셀: 시트·행 수·열 이름 + 숫자 열의 범위·평균·개수(코드 계산). 어떤 데이터인지가 한 줄로 보인다.
- PDF: 쪽 수 + 신호어가 든 문장. 첫 줄이 제목일 가능성이 높아 제목 후보로 쓴다.

한계(화면에도 표시)
- '핵심 문장'은 신호어·숫자·검색어 점수로 고른 원문 발췌이다. 의미를 이해해 요약한 것이 아니다.
- 한국어 형태소 분석기를 쓰지 않아 주제어는 단순 토큰(조사 일부 제거) 빈도이다.
"""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from statistics import mean

CUES = ("결론", "결과", "요약", "확인", "결정", "문제", "이슈", "원인", "변경", "교체", "오류", "재측정", "재확인", "개선",
        "향후", "다음", "계획", "예정", "필요", "특이", "주의", "조치", "한계", "증가", "감소", "높", "낮", "차이",
        "conclusion", "result", "issue", "next", "plan", "higher", "lower", "increase", "decrease")
_NUM_UNIT = re.compile(r"\d+(?:\.\d+)?\s*(?:%|°C|℃|N|g|mm|cm|kg|mg|mL|ml|s|초|분|시간|일|개|회|배|점)")
_SPLIT = re.compile(r"(?<=[.!?。])\s+|(?<=다\.)\s*|(?<=요\.)\s*|\s+[·/]\s+|\n")
_TOKEN = re.compile(r"[가-힣]{2,}|[A-Za-z][A-Za-z\-]{2,}")
_JOSA = ("에서는", "으로는", "에서", "으로", "에게", "까지", "부터", "보다", "처럼", "하고", "이며", "이고",
         "은", "는", "이", "가", "을", "를", "의", "에", "로", "와", "과", "도", "만", "한", "된", "인")
STOP = set("""
있다 없다 하였다 했다 한다 되었다 이다 위해 대한 통해 따라 경우 사용 수행 진행 내용 관련 기준 이번 해당 그리고 또한 하지만
합성 데이터 예시 자료 파일 평균 시트 슬라이드 발표자 노트 쪽 표 차트 항목 계열 이미지 글자 검색 텍스트 없음 the and for with from that this were was are
""".split())


def _strip_josa(tok: str) -> str:
    if re.fullmatch(r"[가-힣]+", tok) and len(tok) >= 3:
        for j in _JOSA:
            if tok.endswith(j) and len(tok) - len(j) >= 2:
                return tok[: -len(j)]
    return tok


def tokens(text: str) -> list[str]:
    out = []
    for t in _TOKEN.findall(text or ""):
        t = _strip_josa(t.lower() if t.isascii() else t)
        if len(t) >= 2 and t not in STOP:
            out.append(t)
    return out


def _segments(text: str) -> list[str]:
    segs = []
    for part in _SPLIT.split(re.sub(r"\s+", " ", text or "")):
        p = part.strip(" ·/|")
        if p.startswith("표:") or p.startswith("차트:") or p.startswith("(이미지"):
            continue
        if 8 <= len(p) <= 220:
            segs.append(p)
    return segs


def score_sentence(s: str, terms: list[str]) -> float:
    low = s.lower()
    sc = 0.0
    sc += min(3, sum(1 for c in CUES if c in low)) * 2
    sc += min(2, len(_NUM_UNIT.findall(s)))
    sc += sum(3 for t in terms if t in low)
    digits = sum(ch.isdigit() for ch in s)
    if digits > len(s) * 0.4:          # 숫자 나열(축 눈금·표 행)은 문장이 아님
        sc -= 3
    if len(s) < 14:
        sc -= 1
    return sc


def key_sentences(chunks: list[dict], terms: list[str], k: int = 3) -> list[tuple[str, str]]:
    """반환: [(위치, 원문 발췌)] — 점수 상위 k개를 원래 순서대로. 점수가 0 이하이면 고르지 않는다(억지 요약 금지)."""
    cands = []
    seen = set()
    for ci, c in enumerate(chunks):
        if "발표자 노트" in c["loc"]:
            bonus = 1.0                    # 노트에는 '말로 할 핵심'이 자주 적힌다
        else:
            bonus = 0.0
        for si, s in enumerate(_segments(c["text"])):
            key = re.sub(r"\s+", "", s)
            if key in seen:
                continue
            seen.add(key)
            sc = score_sentence(s, terms) + bonus
            if sc > 0:
                cands.append((sc, ci, si, c["loc"], s))
    top = sorted(cands, key=lambda x: (-x[0], x[1], x[2]))[:k]
    return [(loc, s) for _, _, _, loc, s in sorted(top, key=lambda x: (x[1], x[2]))]


def _num(v: str) -> float | None:
    v = v.strip().replace(",", "")
    if re.fullmatch(r"-?\d+(?:\.\d+)?(?:[eE]-?\d+)?", v):
        return float(v)
    return None


def _fmt(x: float) -> str:
    return f"{x:.0f}" if abs(x - round(x)) < 1e-9 else f"{x:.2f}".rstrip("0").rstrip(".")


def excel_digest(chunks: list[dict]) -> dict:
    """색인 조각('시트 'X' · N행' / '열: 값 | 열: 값')에서 시트별 행 수·열 이름·숫자 열 통계를 계산한다."""
    sheets: dict[str, dict] = {}
    for c in chunks:
        m = re.match(r"시트 '(.+?)' · (\d+)행(\(열 이름\))?", c["loc"])
        if not m:
            continue
        sh = sheets.setdefault(m.group(1), {"rows": 0, "cols": [], "nums": defaultdict(list)})
        if m.group(3):
            sh["cols"] = [x.strip() for x in c["text"].split("|") if x.strip()]
            continue
        sh["rows"] += 1
        for part in c["text"].split(" | "):
            if ": " in part:
                k, v = part.split(": ", 1)
                x = _num(v)
                if x is not None:
                    sh["nums"][k.strip()].append(x)
    out = []
    for name, sh in sheets.items():
        stats = []
        for col, xs in sh["nums"].items():
            if len(xs) >= 2 and len(set(xs)) > 1:
                stats.append({"col": col, "n": len(xs), "min": min(xs), "max": max(xs), "mean": mean(xs)})
        out.append({"sheet": name, "rows": sh["rows"], "cols": sh["cols"], "stats": stats[:4]})
    return {"sheets": out}


def excel_lines(d: dict) -> list[str]:
    lines = []
    for sh in d["sheets"][:3]:
        cols = ", ".join(sh["cols"][:8]) + (" …" if len(sh["cols"]) > 8 else "")
        lines.append(f"시트 '{sh['sheet']}': 데이터 {sh['rows']}행" + (f" · 열: {cols}" if cols else ""))
        for st in sh["stats"]:
            lines.append(f"[계산] {st['col']}: {_fmt(st['min'])}~{_fmt(st['max'])} (평균 {_fmt(st['mean'])}, n={st['n']})")
    return lines


def pptx_outline(chunks: list[dict]) -> tuple[int, list[str]]:
    titles, n = [], 0
    for c in chunks:
        m = re.match(r"슬라이드 (\d+)(?: '(.+)')?$", c["loc"])
        if m:
            n = max(n, int(m.group(1)))
            if m.group(2):
                titles.append(m.group(2))
    return n, titles


def pdf_pages(chunks: list[dict]) -> int:
    ps = [int(m.group(1)) for c in chunks if (m := re.match(r"(\d+)쪽", c["loc"]))]
    return max(ps) if ps else 0


def topics(doc_tokens: dict[int, list[str]], k: int = 8) -> list[tuple[str, int, int]]:
    """주제어: (단어, 등장 문서 수, 총 빈도). 문서 2개 이상에 나온 단어를 우선한다."""
    df: Counter = Counter()
    tf: Counter = Counter()
    for toks in doc_tokens.values():
        tf.update(toks)
        df.update(set(toks))
    multi = len(doc_tokens) >= 2
    ranked = sorted(tf, key=lambda w: (-(df[w] if multi else 0), -tf[w], w))
    return [(w, df[w], tf[w]) for w in ranked[:k] if tf[w] >= 2]


def shared_threads(doc_tokens: dict[int, list[str]], names: dict[int, str], k: int = 5) -> list[tuple[str, list[str]]]:
    """여러 문서에 함께 나온 단어 → 그 문서 이름들. 같은 주제를 다룬 문서를 이어 준다."""
    where: dict[str, set] = defaultdict(set)
    for fid, toks in doc_tokens.items():
        for t in set(toks):
            where[t].add(fid)
    cand = [(w, ids) for w, ids in where.items() if len(ids) >= 2 and len(w) >= 2]
    cand.sort(key=lambda x: (-len(x[1]), -len(x[0]), x[0]))
    out, used = [], set()
    for w, ids in cand:
        key = frozenset(ids)
        if key in used:          # 같은 문서 묶음을 가리키는 단어는 하나만(가장 긴 단어)
            continue
        used.add(key)
        out.append((w, sorted(names[i] for i in ids)))
        if len(out) >= k:
            break
    return out
