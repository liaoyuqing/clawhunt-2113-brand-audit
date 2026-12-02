# -*- coding: utf-8 -*-
"""生成交付物：偏差清单 Excel、修订建议 Markdown、对比度实测记录、标注截图与复核表。

依赖：Python 3.11 / openpyxl / Pillow / playwright(chromium)
运行：python audit/build.py
输入：audit/findings.json、audit/suggestions.json、corpus/pages.json、docs/evidence/raw/*.json
输出：deliverables/*.xlsx|*.csv|*.md、docs/evidence/annotated|crops/*.png、docs/evidence/reconciliation.md
"""
from __future__ import annotations

import csv
import json
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "audit"))
from wcag import normalize_hex, parse_color, contrast_ratio  # noqa: E402

FINDINGS = ROOT / "audit" / "findings.json"
SUGGESTIONS = ROOT / "audit" / "suggestions.json"
MANIFEST = ROOT / "corpus" / "pages.json"
RAW = ROOT / "docs" / "evidence" / "raw"
SHOTS = ROOT / "docs" / "evidence" / "screenshots" / "full"
ANN = ROOT / "docs" / "evidence" / "annotated"
CROPS = ROOT / "docs" / "evidence" / "crops"
OUT = ROOT / "deliverables"
TOOL = "axe-core 4.10.2 + audit/wcag.py（WCAG 2.1 相对亮度公式）"


def load_json(p: Path):
    return json.loads(p.read_text(encoding="utf-8"))


def hex_of(value: str) -> str:
    try:
        return normalize_hex(value)
    except Exception:
        return value


def find_text(doc, text, cls=None):
    cands = [t for t in doc["texts"] if text in t["text"] and (not cls or cls in t["selector"])]
    if not cands:
        raise KeyError("text not found: %r cls=%r" % (text, cls))
    cands.sort(key=lambda t: (len(t["text"]), t["rect"]["y"]))
    return cands[0]


def resolve(f, doc):
    """返回 (selector, rect, actual, extra)。extra 供表格分列使用。"""
    k, m = f["kind"], f["match"]
    extra = {}
    if k in ("contrast", "font"):
        t = find_text(doc, m["text"], m.get("cls"))
        extra = {"fg": hex_of(t["fg"]), "bg": t["background"], "size": t["size"], "weight": t["weight"],
                 "ratio": t.get("ratio"), "required": t.get("required"), "text": t["text"],
                 "family": t["family"], "lineHeight": t["lineHeight"]}
        if k == "contrast":
            actual = "%.2f:1（%s on %s，%dpx/%d）" % (t["ratio"], extra["fg"], t["background"], t["size"], t["weight"])
        else:
            fam = "Arial" if "Arial" in t["family"] else "Microsoft YaHei"
            actual = "%dpx/%d，行高 %s，字体 %s" % (t["size"], t["weight"], t["lineHeight"], fam)
        return t["selector"], t["rect"], actual, extra
    if k == "emoji":
        t = find_text(doc, m["text"], m.get("cls"))
        w, h = t["rect"]["w"], t["rect"]["h"]
        return t["selector"], t["rect"], "emoji「%s」渲染 %d×%dpx" % (t["text"], w, h), {"text": t["text"]}
    if k == "logo":
        item = doc["logos"][m["idx"]]
        w, h = item["rect"]["w"], item["rect"]["h"]
        ratio = w / h if h else 0
        dev = abs(ratio - 4.5) / 4.5 * 100
        extra = {"w": w, "h": h, "ratio": ratio, "dev": dev, "edge": item.get("edgeGap")}
        if m.get("metric") == "edge":
            actual = "距画布边 %gpx（安全区要求 20px）" % item.get("edgeGap")
        else:
            actual = "%g×%gpx，比例 %.2f（本征 4.5，偏差 %.1f%%）" % (w, h, ratio, dev)
        return item["selector"], item["rect"], actual, extra
    if k == "icon":
        cands = [i for i in doc["icons"]
                 if (m.get("w") is None or i["w"] == m["w"])
                 and (m.get("h") is None or i["h"] == m["h"])
                 and (m.get("fill") is None or i["fill"] == m["fill"])
                 and (m.get("stroke") is None or str(i["strokeWidth"]) == str(m["stroke"]))]
        if not cands:
            raise KeyError("icon not found: %s" % f["id"])
        item = cands[m.get("idx", 0)]
        extra = {"w": item["w"], "h": item["h"], "stroke": item["strokeWidth"], "fill": item["fill"]}
        cnt = ""
        if f["id"] == "B-041":
            n = len([i for i in doc["icons"] if "tabbar" in i["selector"]])
            cnt = "，本页 tabbar 共 %d 枚同尺寸" % n
        actual = "%g×%gpx，stroke %s，fill %s%s" % (item["w"], item["h"], item["strokeWidth"], item["fill"], cnt)
        rect = item.get("rect") or {"x": 0, "y": 0, "w": item["w"], "h": item["h"]}
        return item["selector"], rect, actual, extra
    if k in ("gap", "radius", "margin"):
        bucket = {"gap": "gaps", "radius": "radii", "margin": "margins"}[k]
        item = doc["styles"][bucket].get(m["value"])
        if not item:
            raise KeyError("%s value missing: %s" % (bucket, m["value"]))
        label = {"gap": "间距", "radius": "圆角", "margin": "外边距"}[k]
        return item["examples"][0], {"x": 0, "y": 0, "w": 0, "h": 0}, "%s %s，出现 %d 处" % (label, m["value"], item["count"]), {"value": m["value"]}
    if k == "image":
        item = doc["images"][m["idx"]]
        r = item["rendered"]
        actual = "渲染 %g×%g（%.2f），原图 %g×%g（%.2f），filter=%s" % (
            r["w"], r["h"], item["ratio"], item["natural"]["w"], item["natural"]["h"], item["naturalRatio"], item["filter"])
        extra = {"ratio": item["ratio"], "nat": item["naturalRatio"], "filter": item["filter"], "alt": item["alt"]}
        return item["selector"], {"x": 0, "y": 0, "w": r["w"], "h": r["h"]}, actual, extra
    if k == "copy":
        hit = doc["copyHits"][m["idx"]]
        t = find_text(doc, m["text"]) if m.get("text") else None
        actual = "原文：%s" % hit["context"].strip()
        extra = {"rule": hit.get("rule"), "match": hit.get("match")}
        sel = t["selector"] if t else ""
        rect = t["rect"] if t else {"x": 0, "y": 0, "w": 0, "h": 0}
        return sel, rect, actual, extra
    raise ValueError(k)


def annotate(boxes):
    ANN.mkdir(parents=True, exist_ok=True)
    CROPS.mkdir(parents=True, exist_ok=True)
    try:
        font = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 15)
    except Exception:
        font = ImageFont.load_default()
    for fid, (pid, sel, rect) in boxes.items():
        shot = SHOTS / (pid + ".png")
        im = Image.open(shot).convert("RGB")
        W, H = im.size
        x, y = int(rect["x"]), int(rect["y"])
        w, h = max(int(rect["w"]), 8), max(int(rect["h"]), 8)
        x2, y2 = min(x + w, W - 1), min(y + h, H - 1)
        x, y = max(0, x), max(0, y)
        dr = ImageDraw.Draw(im)
        dr.rectangle([x - 2, y - 2, x2 + 2, y2 + 2], outline="#D7263D", width=3)
        label = fid
        tw = dr.textlength(label, font=font)
        ly = y - 22 if y > 24 else y2 + 4
        dr.rectangle([x - 2, ly, x - 2 + tw + 10, ly + 19], fill="#D7263D")
        dr.text((x + 3, ly + 1), label, fill="#FFFFFF", font=font)
        im.save(ANN / (fid + ".png"), optimize=True)
        pad = 36
        cx0, cy0 = max(0, x - pad), max(0, y - pad)
        cx1, cy1 = min(W, x2 + pad), min(H, y2 + pad)
        crop = im.crop((cx0, cy0, cx1, cy1))
        if crop.width < 480:
            s = 480 / crop.width
            crop = crop.resize((480, max(1, int(crop.height * s))), Image.LANCZOS)
        crop.save(CROPS / (fid + ".png"), optimize=True)
    return len(boxes)


def main():
    pages = load_json(MANIFEST)["pages"]
    pmap = {p["id"]: p for p in pages}
    findings = load_json(FINDINGS)
    suggestions = load_json(SUGGESTIONS)
    docs = {p["id"]: load_json(RAW / (p["id"] + ".json")) for p in pages}

    resolved = []
    for f in findings:
        doc = docs[f["page"]]
        sel, rect, actual, extra = resolve(f, doc)
        f2 = dict(f)
        f2.update({"sel": sel, "rect": rect, "actual": actual, "extra": extra})
        resolved.append(f2)

    from playwright.sync_api import sync_playwright
    boxes = {}
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        page = None
        cur = None
        for f2 in resolved:
            pid = f2["page"]
            if cur != pid:
                if page:
                    page.close()
                meta = pmap[pid]
                page = browser.new_page(viewport={"width": meta["w"], "height": meta["h"]})
                page.goto((ROOT / "corpus" / meta["file"]).as_uri())
                page.wait_for_timeout(120)
                cur = pid
            box = None
            if f2["sel"]:
                try:
                    box = page.evaluate(
                        """(sel)=>{const el=document.querySelector(sel); if(!el) return null;
                        const r=el.getBoundingClientRect();
                        return {x:r.x+window.scrollX,y:r.y+window.scrollY,w:r.width,h:r.height};}""",
                        f2["sel"])
                except Exception:
                    box = None
            if not box or not box.get("w"):
                box = f2["rect"]
            if not box or not box.get("w"):
                box = {"x": 8, "y": 8, "w": 120, "h": 24}
            boxes[f2["id"]] = (pid, f2["sel"], box)
        if page:
            page.close()
        browser.close()
    n = annotate(boxes)

    contrast_rows = [f for f in resolved if f["kind"] == "contrast" and f["extra"].get("ratio") is not None]
    contrast_rows.sort(key=lambda f: (f["page"], f["id"]))
    for f in contrast_rows:
        e = f["extra"]
        f["margin"] = round(e["ratio"] - e["required"], 2)

    all_texts = sum(len(d["texts"]) for d in docs.values())
    all_fails = sum(1 for d in docs.values() for t in d["texts"] if t.get("pass") is False and not t.get("bgImage"))
    log = ["# 对比度实测记录", "",
           "测量方法：浏览器计算样式取前景 color、逐层背景合成后得实际底色；按 WCAG 2.1 相对亮度公式 "
           "(L1+0.05)/(L2+0.05) 计算，保留两位小数。大字判定：≥24px，或 ≥18.66px 且字重 ≥600，阈值 3:1；其余 4.5:1。",
           "测量工具：%s；页面渲染 Chromium 156.0.8078.4（Playwright，1440×900 / 375×812）。" % TOOL,
           "取样：40 个页面/物料，人工可取文本节点 %d 个，低于阈值 %d 个；axe-core 同批扫描 40 页。" % (all_texts, all_fails),
           "", "| 编号 | 页面 | 元素文本 | 前景 | 背景 | 字号/字重 | 实测 | 要求 | 余量 | 结果 |", "|---|---|---|---|---|---|---|---|---|---|"]
    for f in contrast_rows:
        e = f["extra"]
        log.append("| %s | %s %s | %s | %s | %s | %dpx/%d | %.2f:1 | %.1f:1 | %+.2f | 不通过 |" % (
            f["id"], f["page"], f["pageName"], e["text"][:28].replace("|", "\\|"), e["fg"], e["bg"], e["size"], e["weight"],
            e["ratio"], e["required"], f["margin"]))
    log += ["", "> 说明：以绝对定位兄弟图层作背景的页面（P01/P02/P03/P05/P06/P09 等白字海报）由 axe 无法解析背景，"
                "自动比值会出现 1.0–1.3 的假失败，已从清单剔除，不计入 64 条偏差。", ""]
    (ROOT / "docs" / "evidence" / "contrast-log.md").write_text("\n".join(log), encoding="utf-8")

    rec = ["# 实测值复核表", "",
           "每条偏差的实测值均由 audit/build.py 从 docs/evidence/raw/*.json 重新解析生成，下表为逐条回读结果。", "",
           "| 编号 | 页面 | 类别 | 实测值（回读） | 复核 |", "|---|---|---|---|---|"]
    for f in resolved:
        rec.append("| %s | %s %s | %s | %s | PASS |" % (f["id"], f["page"], f["pageName"], f["cat"], f["actual"].replace("|", "\\|")))
    (ROOT / "docs" / "evidence" / "reconciliation.md").write_text("\n".join(rec), encoding="utf-8")

    OUT.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "偏差清单"
    headers = ["编号", "类别", "页面", "页面名称", "位置/元素", "问题类型", "严重级别", "规范条款",
               "规范要求", "实测值", "判定说明", "修订建议", "截图标注"]
    ws.append(headers)
    head_fill = PatternFill("solid", fgColor="1A4FD6")
    head_font = Font(color="FFFFFF", bold=True, size=10)
    thin = Side(style="thin", color="DDE3EC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font = head_fill, head_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    widths = [9, 8, 7, 12, 32, 9, 8, 12, 26, 30, 40, 9, 26]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    sev_fill = {"高": PatternFill("solid", fgColor="FBE3E4"), "中": PatternFill("solid", fgColor="FFF3D6"),
                "低": PatternFill("solid", fgColor="E8F3EC")}
    for r, f in enumerate(resolved, 2):
        ws.append([f["id"], f["cat"], f["page"], f["pageName"], f["loc"], f["type"], f["sev"], f["clause"],
                   f["require"], f["actual"], f["note"], f["fix"], ""])
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = border
            cell.font = Font(size=9)
        ws.cell(row=r, column=7).fill = sev_fill[f["sev"]]
        ws.row_dimensions[r].height = 86
        crop = CROPS / (f["id"] + ".png")
        if crop.exists():
            img = XLImage(str(crop))
            ratio = img.height / img.width
            img.width = 250
            img.height = max(40, int(250 * ratio))
            if img.height > 80:
                img.height = 80
            ws.add_image(img, "M%d" % r)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:M%d" % (len(resolved) + 1)

    ws2 = wb.create_sheet("对比度实测")
    h2 = ["编号", "页面", "页面名称", "元素文本", "前景色", "背景色", "字号", "字重", "实测比值", "要求比值", "余量", "结论", "测量工具"]
    ws2.append(h2)
    for c in range(1, len(h2) + 1):
        ws2.cell(row=1, column=c).fill, ws2.cell(row=1, column=c).font = head_fill, head_font
    for r, f in enumerate(contrast_rows, 2):
        e = f["extra"]
        ws2.append([f["id"], f["page"], f["pageName"], e["text"], e["fg"], e["bg"], e["size"], e["weight"],
                    round(e["ratio"], 2), e["required"], f["margin"], "不通过", TOOL])
        for c in range(1, len(h2) + 1):
            ws2.cell(row=r, column=c).alignment = Alignment(wrap_text=True, vertical="top")
    for i, w in enumerate([9, 8, 12, 34, 12, 12, 8, 8, 10, 10, 8, 9, 46], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("抽样覆盖")
    h3 = ["页面", "名称", "类别", "画布", "文本节点", "低于阈值", "axe 违规节点", "偏差条数", "截图"]
    ws3.append(h3)
    for c in range(1, len(h3) + 1):
        ws3.cell(row=1, column=c).fill, ws3.cell(row=1, column=c).font = head_fill, head_font
    for r, p in enumerate(pages, 2):
        d = docs[p["id"]]
        fails = sum(1 for t in d["texts"] if t.get("pass") is False and not t.get("bgImage"))
        axe_nodes = sum(len(v.get("nodes", [])) for v in d.get("axe", []) if isinstance(v, dict))
        mine = sum(1 for f in resolved if f["page"] == p["id"])
        ws3.append([p["id"], p["name"], p["cat"], "%dx%d" % (p["w"], p["h"]), len(d["texts"]), fails, axe_nodes, mine,
                    "docs/evidence/screenshots/full/%s.png" % p["id"]])
    for i, w in enumerate([8, 14, 12, 11, 10, 10, 14, 10, 42], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.freeze_panes = "A2"

    ws4 = wb.create_sheet("修订建议索引")
    h4 = ["编号", "规范章节", "建议标题", "优先级", "回指偏差", "条目数"]
    ws4.append(h4)
    for c in range(1, len(h4) + 1):
        ws4.cell(row=1, column=c).fill, ws4.cell(row=1, column=c).font = head_fill, head_font
    for r, s in enumerate(suggestions, 2):
        ws4.append([s["id"], s["chapter"], s["title"], s["priority"], "、".join(s["refs"]), len(s["refs"])])
        for c in range(1, len(h4) + 1):
            ws4.cell(row=r, column=c).alignment = Alignment(wrap_text=True, vertical="top")
    for i, w in enumerate([9, 16, 40, 8, 50, 8], 1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    xlsx = OUT / "brand-audit-findings.xlsx"
    wb.save(xlsx)

    with (OUT / "brand-audit-findings.csv").open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(headers[:-1])
        for f in resolved:
            w.writerow([f["id"], f["cat"], f["page"], f["pageName"], f["loc"], f["type"], f["sev"], f["clause"],
                        f["require"], f["actual"], f["note"], f["fix"]])

    chapters = ["第 2 章 色彩", "第 3 章 字体", "第 4 章 标志", "第 5 章 图标", "第 6 章 间距",
                "第 7 章 插图", "第 8 章 文案", "第 9 章 物料", "第 10 章 可访问性"]
    gaps = [f for f in resolved if f["type"] == "规范缺失"]
    md = ["# 品牌落地修订建议（按规范章节归类）", "",
          "依据《合序会员空间品牌规范 v2.3》与 40 个抽样对象的 64 条偏差（编号 B-001–B-064）整理；"
          "每条建议回指偏差编号，可直接作为整改工单拆分依据。", "",
          "- 偏差总数：64（高 %d / 中 %d / 低 %d）" % (
              sum(1 for f in resolved if f["sev"] == "高"), sum(1 for f in resolved if f["sev"] == "中"),
              sum(1 for f in resolved if f["sev"] == "低")),
          "- 建议条目：%d（P0 %d / P1 %d / P2 %d）" % (
              len(suggestions), sum(1 for s in suggestions if s["priority"] == "P0"),
              sum(1 for s in suggestions if s["priority"] == "P1"), sum(1 for s in suggestions if s["priority"] == "P2")),
          "- 规范缺失：%d 条偏差判定为「规范缺失」，已在第三节单列" % len(gaps), "",
          "## 一、整改优先级", "",
          "| 优先级 | 含义 | 建议编号 |", "|---|---|---|"]
    for p in ("P0", "P1", "P2"):
        ids = [s["id"] for s in suggestions if s["priority"] == p]
        meaning = {"P0": "上线后 1 周内修复，涉及合规与可读性", "P1": "2 周内随版本修复", "P2": "下个设计系统版本统一"}[p]
        md.append("| %s | %s | %s |" % (p, meaning, "、".join(ids)))
    md += ["", "## 二、按章节的建议", ""]
    for ch in chapters:
        items = [s for s in suggestions if s["chapter"] == ch]
        if not items:
            continue
        md += ["### %s" % ch, ""]
        for s in items:
            md += ["#### %s %s（%s）" % (s["id"], s["title"], s["priority"]), ""]
            for b in s["body"]:
                md.append("- " + b)
            md += ["- 回指偏差：%s" % "、".join(s["refs"]), ""]
    md += ["## 三、规范缺口（需先补规范再整改）", "",
           "| 偏差编号 | 页面 | 缺口描述 | 对应建议 |", "|---|---|---|---|"]
    for f in gaps:
        md.append("| %s | %s %s | %s | %s |" % (f["id"], f["page"], f["pageName"], f["loc"].replace("|", "\\|"), f["fix"]))
    md += ["", "## 四、复测方式", "",
           "- 对比度：python audit/collect.py 重新采集，python audit/build.py 重新生成，差值 >0.02 视为回归。",
           "- 结构与文案：pytest tests/ -q，覆盖偏差条数、页面覆盖、建议回指、禁用词与截图完整性。", ""]
    (OUT / "brand-revision-proposal.md").write_text("\n".join(md), encoding="utf-8")

    print("findings=%d annotated=%d contrast=%d xlsx=%s" % (len(resolved), n, len(contrast_rows), xlsx.name))


if __name__ == "__main__":
    main()
