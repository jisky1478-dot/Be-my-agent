"""마스터 프롬프트의 '고정 합격 시험'을 그대로 옮긴 테스트."""
import hashlib
import json

import pytest
from pptx import Presentation

from labtrace import impact, versions


def sha(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()


def deck_texts(path):
    prs = Presentation(str(path))
    out = []
    for s in prs.slides:
        out.append("\n".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame))
    return out


# ---------- v1 ----------

def test_v1_values_and_counts(scenario):
    r = versions.context(scenario, "v1")["result"]
    A, B = r["groups"]["A"], r["groups"]["B"]
    assert (A["mean"], A["n_batches"], A["n_meas"]) == (12.0, 3, 3)
    assert (B["mean"], B["n_batches"], B["n_meas"]) == (17.0, 3, 3)
    assert A["between_sd"] == 2.0


def test_v1_published_report_and_5_slide_deck(scenario):
    d = scenario.path / "published" / "v1"
    for f in ("report.html", "deck.pptx", "figure1.svg", "manifest.json", "result.json"):
        assert (d / f).exists()
    html = (d / "report.html").read_text("utf-8")
    for sec in ("1. 목적과 설계", "2. 계획 대비 실제", "3. 결과", "4. 한계", "5. 다음 결정"):
        assert sec in html
    assert "승인본" in html and "독립 제조 배치 3개" in html and "측정 3회" in html
    texts = deck_texts(d / "deck.pptx")
    assert len(texts) == 5
    for i, title in enumerate(["질문과 설계", "진행과 일탈", "결과", "한계", "결정 요청"], 1):
        assert texts[i - 1].startswith(f"{i}. {title}")
        assert "버전 v1" in texts[i - 1] and "승인본" in texts[i - 1]
    assert "그림 1. 배합별 경도(N)" in texts[2]
    assert "A: 독립 배치 3개·측정 3회" in texts[2]


def test_v1_deck_has_no_embedded_raw_data(scenario):
    import zipfile
    z = zipfile.ZipFile(scenario.path / "published" / "v1" / "deck.pptx")
    names = z.namelist()
    assert not any(n.startswith("ppt/embeddings") or n.endswith((".xlsx", ".csv")) for n in names)
    blob = b"".join(z.read(n) for n in names)
    assert b"measurement_id" not in blob and b"m1,A,A1" not in blob


# ---------- v2 정정 ----------

def test_v2_expected_values(scenario):
    r = versions.context(scenario, "v2")["result"]
    A, B = r["groups"]["A"], r["groups"]["B"]
    assert (A["mean"], A["n_batches"], A["n_meas"]) == (12.0, 1, 3)
    assert (B["mean"], B["n_batches"], B["n_meas"]) == (17.0, 3, 3)
    assert A["between_sd"] is None and A["between_sd_status"] == "not_estimable"  # 0이 아님
    texts = " ".join(e["text"] for e in versions.context(scenario, "v2")["elements"])
    assert "추정 불가" in texts and "0이 아님" in texts
    assert "유의" in texts  # '유의성 검정 하지 않음' 명시
    assert "유의하" not in texts and "효과가 있다" not in texts


def test_v2_measurements_unchanged_only_batch_link(scenario):
    ctx1, ctx2 = versions.context(scenario, "v1"), versions.context(scenario, "v2")
    assert ctx1["provenance"]["원본 sha256"] == ctx2["provenance"]["원본 sha256"]
    v1 = {r["row_ref"]: r["value_num"] for r in ctx1["rows"]}
    v2 = {r["row_ref"]: r["value_num"] for r in ctx2["rows"]}
    assert v1 == v2


def test_v2_is_draft_and_v1_bytes_preserved(scenario):
    d = scenario.path / "published" / "v1"
    before = {p.name: sha(p) for p in d.iterdir()}
    versions.render_draft(scenario, "v2")
    impact.compute(scenario, "v1", "v2")
    assert versions.get_version(scenario, "v2")["status"] == "draft"
    assert not (scenario.path / "published" / "v2").exists()
    assert {p.name: sha(p) for p in d.iterdir()} == before
    assert versions.verify_published(scenario, "v1")["ok"]


def test_impact_map_identifies_exactly_the_right_items(scenario):
    im = impact.compute(scenario, "v1", "v2")
    st = {e["id"]: e["status"] for e in im["elements"]}
    must = ["fig.caption", "fig.bar.A", "count.A", "compare.observed", "interp.main", "limit.var.A"]
    for k in must:
        assert st[k] == "재검토 필요", k
    for k in ["fig.bar.B", "count.B", "mean.B", "limit.var.B", "design.question", "design.plan"]:
        assert st[k] == "영향 없음", k
    assert im["deck"]["3. 결과"] == "재검토 필요"
    assert im["deck"]["4. 한계"] == "재검토 필요"
    assert im["deck"]["1. 질문과 설계"] == "영향 없음"
    # 변경 이유와 출처
    assert im["change_reason"].startswith("m2·m3")
    rc = {r["row_ref"]: r for r in im["row_changes"]}
    assert set(rc) == {"m2", "m3"}
    assert rc["m2"]["fields"] == [{"field": "batch_id", "from": "A2", "to": "A1"}]
    # 평균이 같아도 근거(배치 구성)가 바뀌면 재검토
    assert im["changed_keys"]["A.mean"]["value_changed"] is False
    assert im["changed_keys"]["A.mean"]["basis_changed"] is True
    assert not any(k.startswith("B.") for k in im["changed_keys"])


def test_after_approval_both_versions_reproduce(scenario):
    versions.approve(scenario, "v2", "연구자1", confirm=True)
    r1, r2 = versions.reproduce(scenario, "v1"), versions.reproduce(scenario, "v2")
    assert r1["ok"] and r2["ok"], (r1, r2)
    assert sha(scenario.path / "published" / "v1" / "deck.pptx") != sha(scenario.path / "published" / "v2" / "deck.pptx")
    t2 = deck_texts(scenario.path / "published" / "v2" / "deck.pptx")
    assert "A: 독립 배치 1개·측정 3회" in t2[2] and "버전 v2" in t2[2]


def test_approved_version_is_immutable(scenario):
    with pytest.raises(versions.ApprovalError):
        versions.add_correction(scenario, "v1", "m1", "value", "11", "사유", "누군가")
    with pytest.raises(versions.ApprovalError):
        versions.publish(scenario, "v1")


def test_approval_requires_explicit_human_confirmation(scenario):
    with pytest.raises(versions.ApprovalError):
        versions.approve(scenario, "v2", "연구자1")  # confirm 없음
    with pytest.raises(versions.ApprovalError):
        versions.approve(scenario, "v2", "", confirm=True)
