# -*- coding: utf-8 -*-
"""交付物自检：结构、覆盖、实测一致性、禁用词。

运行：pytest tests/ -q
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "audit"))
from wcag import evaluate  # noqa: E402

FINDINGS = json.loads((ROOT / "audit" / "findings.json").read_text(encoding="utf-8"))
SUGGESTIONS = json.loads((ROOT / "audit" / "suggestions.json").read_text(encoding="utf-8"))
PAGES = json.loads((ROOT / "corpus" / "pages.json").read_text(encoding="utf-8"))["pages"]
RAW = {p["id"]: json.loads((ROOT / "docs" / "evidence" / "raw" / (p["id"] + ".json")).read_text(encoding="utf-8")) for p in PAGES}
SUG_IDS = {s["id"] for s in SUGGESTIONS}
CATS = {"色彩", "对比度", "字体", "标志", "图标", "间距", "插图", "文案"}
KINDS = {"contrast", "font", "logo", "icon", "emoji", "gap", "radius", "margin", "image", "copy"}


def test_findings_count():
    assert len(FINDINGS) >= 40


def test_ids_sequential():
    assert [f["id"] for f in FINDINGS] == ["B-%03d" % i for i in range(1, len(FINDINGS) + 1)]


def test_every_page_sampled():
    assert {f["page"] for f in FINDINGS} == {p["id"] for p in PAGES}


def test_required_fields():
    for f in FINDINGS:
        for key in ("id", "cat", "page", "pageName", "loc", "kind", "type", "sev", "clause", "require", "fix", "note"):
            assert f.get(key), (f["id"], key)
        assert f["cat"] in CATS, f["id"]
        assert f["kind"] in KINDS, f["id"]
        assert f["type"] in ("执行偏差", "规范缺失"), f["id"]
        assert f["sev"] in ("高", "中", "低"), f["id"]


def test_suggestion_refs_resolve():
    for s in SUGGESTIONS:
        for ref in s["refs"]:
            assert ref in {f["id"] for f in FINDINGS}, (s["id"], ref)


def test_every_finding_has_suggestion():
    referenced = {ref for s in SUGGESTIONS for ref in s["refs"]}
    missing = [f["id"] for f in FINDINGS if f["id"] not in referenced]
    assert not missing, missing


def test_contrast_has_measured_value():
    n = 0
    for f in FINDINGS:
        if f["cat"] != "对比度" and f["kind"] != "contrast":
            continue
        n += 1
        t = next((t for t in RAW[f["page"]]["texts"] if f["match"].get("text", "") in t["text"]
                  and f["match"].get("cls", "") in t["selector"]), None)
        assert t is not None, f["id"]
        assert t["ratio"] < t["required"], f["id"]
        assert t["fg"].startswith("rgb") and t["background"].startswith("#"), f["id"]
    assert n >= 15


def test_contrast_recompute_matches_raw():
    for f in FINDINGS:
        if f["kind"] != "contrast":
            continue
        t = next(t for t in RAW[f["page"]]["texts"] if f["match"]["text"] in t["text"]
                 and f["match"].get("cls", "") in t["selector"])
        again = evaluate(t["fg"], [t["background"]], t["size"], t["weight"])
        assert abs(again["ratio"] - t["ratio"]) <= 0.02, (f["id"], again["ratio"], t["ratio"])
        assert again["required"] == t["required"], f["id"]


def test_copy_findings_have_context():
    for f in FINDINGS:
        if f["kind"] != "copy":
            continue
        hit = RAW[f["page"]]["copyHits"][f["match"]["idx"]]
        assert hit["context"].strip(), f["id"]


def test_annotated_images():
    ann = ROOT / "docs" / "evidence" / "annotated"
    crops = ROOT / "docs" / "evidence" / "crops"
    for f in FINDINGS:
        a = ann / (f["id"] + ".png")
        c = crops / (f["id"] + ".png")
        assert a.exists() and a.stat().st_size > 5000, f["id"]
        assert c.exists() and c.stat().st_size > 3000, f["id"]


def test_excel_structure():
    from openpyxl import load_workbook
    wb = load_workbook(ROOT / "deliverables" / "brand-audit-findings.xlsx")
    ws = wb["偏差清单"]
    assert ws.max_row == len(FINDINGS) + 1
    heads = [c.value for c in ws[1]]
    assert heads[0] == "编号" and heads[-1] == "截图标注"
    assert len(ws._images) == len(FINDINGS)
    assert wb["对比度实测"].max_row >= 15
    assert wb["抽样覆盖"].max_row == 41
    assert wb["修订建议索引"].max_row == len(SUGGESTIONS) + 1


def test_revision_markdown_sections():
    text = (ROOT / "deliverables" / "brand-revision-proposal.md").read_text(encoding="utf-8")
    for ch in ("第 2 章 色彩", "第 3 章 字体", "第 4 章 标志", "第 5 章 图标", "第 6 章 间距",
               "第 7 章 插图", "第 8 章 文案", "第 9 章 物料", "第 10 章 可访问性"):
        assert ch in text, ch
    for s in SUG_IDS:
        assert s in text, s


def test_six_leakage_scan():
    # 以字符拼装，避免自检脚本本身成为命中项
    banned = ["".join(x) for x in (
        ("c", "p", "h", "_"), ("g", "h", "o", "_"), ("B", "e", "a", "r", "e", "r", " "),
        ("l", "o", "c", "a", "l", "h", "o", "s", "t"), ("1", "2", "7", ".", "0", ".", "0", ".", "1"),
        ("T", "O", "D", "O"), (chr(21344), chr(20301)), ("x", "x", "x"),
    )]
    exts = {".md", ".json", ".py", ".html", ".css", ".csv", ".txt", ".js", ".svg"}
    hits = []
    for p in ROOT.rglob("*"):
        if not p.is_file() or p.suffix.lower() not in exts:
            continue
        if "docs/evidence/raw" in p.as_posix():
            continue
        try:
            text = p.read_text(encoding="utf-8")
        except UnicodeDecodeError:
            continue
        for pat in banned:
            if re.search(re.escape(pat), text, re.I):
                hits.append((p.relative_to(ROOT).as_posix(), pat))
    assert not hits, hits


def test_no_40_hex():
    for p in ROOT.rglob("*"):
        if p.is_file() and p.suffix.lower() in {".md", ".json", ".py"}:
            assert not re.search(r"\b[0-9a-f]{40}\b", p.read_text(encoding="utf-8"), re.I), p
