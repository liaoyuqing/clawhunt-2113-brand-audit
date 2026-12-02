"""用 Playwright 采集 40 个抽样对象的截图、axe-core 结果与实测样式数据。

运行：python audit/collect.py [--only W01,M01]
输出：docs/evidence/raw/{id}.json、docs/evidence/screenshots/full/{id}.png
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

from playwright.sync_api import sync_playwright

sys.path.insert(0, str(Path(__file__).resolve().parent))
from wcag import evaluate  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "docs" / "evidence" / "raw"
SHOTS = ROOT / "docs" / "evidence" / "screenshots" / "full"

TEXT_JS = r"""() => {
function pathOf(el){
  const parts=[];
  while(el && el.nodeType===1 && el!==document.documentElement){
    let seg=el.tagName.toLowerCase();
    if(el.classList && el.classList.length){ seg += '.' + el.classList[0]; }
    const parent=el.parentElement;
    if(parent){
      const same=[...parent.children].filter(c=>c.tagName===el.tagName);
      seg += ':nth-of-type(' + (same.indexOf(el)+1) + ')';
    }
    parts.unshift(seg);
    el=parent;
  }
  return parts.join('>');
}
  const out=[];
  for(const el of document.querySelectorAll('body *')){
    if(['SCRIPT','STYLE','NOSCRIPT'].includes(el.tagName)) continue;
    let text='';
    for(const n of el.childNodes) if(n.nodeType===3) text += n.textContent;
    text=text.replace(/\s+/g,' ').trim();
    if(!text) continue;
    const r=el.getBoundingClientRect();
    if(r.width<1||r.height<1) continue;
    const cs=getComputedStyle(el);
    if(cs.visibility==='hidden'||cs.display==='none'||parseFloat(cs.opacity)===0) continue;
    const stack=[]; let node=el; let bgImage=false;
    while(node && node.nodeType===1){
      const s=getComputedStyle(node);
      if(s.backgroundImage && s.backgroundImage!=='none') bgImage=true;
      const bg=s.backgroundColor;
      if(bg && bg!=='rgba(0, 0, 0, 0)' && bg!=='transparent') stack.push(bg);
      node=node.parentElement;
    }
    out.push({selector:pathOf(el), text:text.slice(0,90), fg:cs.color, bg:stack, bgImage,
      size:Math.round(parseFloat(cs.fontSize)*100)/100, weight:parseInt(cs.fontWeight,10),
      family:cs.fontFamily, lineHeight:cs.lineHeight, tabular:cs.fontVariantNumeric,
      rect:{x:Math.round(r.x),y:Math.round(r.y),w:Math.round(r.width),h:Math.round(r.height)}});
  }
  return out;
}"""

STYLE_JS = r"""() => {
function pathOf(el){
  const parts=[];
  while(el && el.nodeType===1 && el!==document.documentElement){
    let seg=el.tagName.toLowerCase();
    if(el.classList && el.classList.length){ seg += '.' + el.classList[0]; }
    const parent=el.parentElement;
    if(parent){
      const same=[...parent.children].filter(c=>c.tagName===el.tagName);
      seg += ':nth-of-type(' + (same.indexOf(el)+1) + ')';
    }
    parts.unshift(seg);
    el=parent;
  }
  return parts.join('>');
}
  const fontSizes={},weights={},families={},lineHeights={},gaps={},paddings={},margins={},radii={},rowHeights={},fgColors={},bgColors={};
  function add(bucket,key,sel){ if(!bucket[key]) bucket[key]={count:0,examples:[]}; bucket[key].count++; if(bucket[key].examples.length<3) bucket[key].examples.push(sel); }
  for(const el of document.querySelectorAll('body *')){
    const r=el.getBoundingClientRect();
    if(r.width<1||r.height<1) continue;
    const cs=getComputedStyle(el); const sel=pathOf(el);
    if(el.textContent.trim()){
      const fs=Math.round(parseFloat(cs.fontSize)*100)/100;
      add(fontSizes,fs,sel); add(weights,cs.fontWeight,sel); add(families,cs.fontFamily,sel);
      add(lineHeights,Math.round((parseFloat(cs.lineHeight)/fs)*100)/100,sel);
      add(fgColors,cs.color,sel);
    }
    if((cs.display==='flex'||cs.display==='grid') && cs.gap && cs.gap!=='normal') add(gaps,cs.gap,sel);
    if(parseFloat(cs.paddingTop)>0||parseFloat(cs.paddingLeft)>0) add(paddings,cs.paddingTop+'/'+cs.paddingLeft,sel);
    if(parseFloat(cs.marginTop)>0||parseFloat(cs.marginBottom)>0) add(margins,cs.marginTop+'/'+cs.marginBottom,sel);
    if(parseFloat(cs.borderTopLeftRadius)>0) add(radii,cs.borderTopLeftRadius,sel);
    if(el.tagName==='TD') add(rowHeights,Math.round(r.height),sel);
    if(cs.backgroundColor && cs.backgroundColor!=='rgba(0, 0, 0, 0)') add(bgColors,cs.backgroundColor,sel);
  }
  return {fontSizes,weights,families,lineHeights,gaps,paddings,margins,radii,rowHeights,fgColors,bgColors};
}"""

LOGO_JS = r"""() => {
function pathOf(el){
  const parts=[];
  while(el && el.nodeType===1 && el!==document.documentElement){
    let seg=el.tagName.toLowerCase();
    if(el.classList && el.classList.length){ seg += '.' + el.classList[0]; }
    const parent=el.parentElement;
    if(parent){
      const same=[...parent.children].filter(c=>c.tagName===el.tagName);
      seg += ':nth-of-type(' + (same.indexOf(el)+1) + ')';
    }
    parts.unshift(seg);
    el=parent;
  }
  return parts.join('>');
}
  const name='合序会员空间';
  const res=[];
  for(const img of document.querySelectorAll('img')){
    if(img.alt!==name) continue;
    const r=img.getBoundingClientRect(); const cs=getComputedStyle(img);
    let minGap=1e9, nearest=null;
    const W=document.documentElement.scrollWidth, H=document.documentElement.scrollHeight;
    for(const el of document.querySelectorAll('body *')){
      if(el===img||el.contains(img)||img.contains(el)) continue;
      const s=getComputedStyle(el);
      if(s.visibility==='hidden'||s.display==='none') continue;
      const hasText=[...el.childNodes].some(n=>n.nodeType===3&&n.textContent.trim());
      const isVis=el.tagName==='IMG'||el.tagName==='svg'||el.classList.contains('qr');
      if(!hasText&&!isVis) continue;
      const q=el.getBoundingClientRect();
      if(q.width<1||q.height<1) continue;
      if(q.x<=r.x&&q.y<=r.y&&q.width>=r.width&&q.height>=r.height) continue;
      const dx=Math.max(r.x-(q.x+q.width), q.x-(r.x+r.width), 0);
      const dy=Math.max(r.y-(q.y+q.height), q.y-(r.y+r.height), 0);
      const gap=Math.max(dx,dy);
      if(gap<minGap){ minGap=gap; nearest=el.tagName.toLowerCase() + (el.classList.length?'.'+el.classList[0]:''); }
    }
    const edge=Math.min(r.x, r.y, W-r.x-r.width, H-r.y-r.height);
    res.push({selector:pathOf(img), src:img.getAttribute('src'), rect:{x:r.x,y:r.y,w:r.width,h:r.height},
      natural:{w:img.naturalWidth,h:img.naturalHeight},
      ratio:r.w/r.h, naturalRatio:img.naturalWidth/img.naturalHeight,
      filter:cs.filter, boxShadow:cs.boxShadow,
      gap: Math.min(minGap===1e9?edge:minGap, edge), nearest, edgeGap: edge});
  }
  return res;
}"""

ICON_JS = r"""() => {
function pathOf(el){
  const parts=[];
  while(el && el.nodeType===1 && el!==document.documentElement){
    let seg=el.tagName.toLowerCase();
    if(el.classList && el.classList.length){ seg += '.' + el.classList[0]; }
    const parent=el.parentElement;
    if(parent){
      const same=[...parent.children].filter(c=>c.tagName===el.tagName);
      seg += ':nth-of-type(' + (same.indexOf(el)+1) + ')';
    }
    parts.unshift(seg);
    el=parent;
  }
  return parts.join('>');
}
  const out=[];
  for(const s of document.querySelectorAll('svg')){
    const r=s.getBoundingClientRect();
    if(r.width<1||r.height<1) continue;
    out.push({selector:pathOf(s), w:Math.round(r.width), h:Math.round(r.height),
      strokeWidth:s.getAttribute('stroke-width'), fill:s.getAttribute('fill'),
      stroke:s.getAttribute('stroke'), viewBox:s.getAttribute('viewBox'),
      context:(s.parentElement.textContent||'').replace(/\s+/g,' ').trim().slice(0,40)});
  }
  return out;
}"""

IMG_JS = r"""() => {
function pathOf(el){
  const parts=[];
  while(el && el.nodeType===1 && el!==document.documentElement){
    let seg=el.tagName.toLowerCase();
    if(el.classList && el.classList.length){ seg += '.' + el.classList[0]; }
    const parent=el.parentElement;
    if(parent){
      const same=[...parent.children].filter(c=>c.tagName===el.tagName);
      seg += ':nth-of-type(' + (same.indexOf(el)+1) + ')';
    }
    parts.unshift(seg);
    el=parent;
  }
  return parts.join('>');
}
  const out=[];
  for(const img of document.querySelectorAll('img')){
    const r=img.getBoundingClientRect(); if(r.width<1||r.height<1) continue;
    const cs=getComputedStyle(img);
    out.push({selector:pathOf(img), alt:img.alt, src:img.getAttribute('src'),
      natural:{w:img.naturalWidth,h:img.naturalHeight}, rendered:{w:Math.round(r.width),h:Math.round(r.height)},
      ratio:r.width/r.height, naturalRatio:img.naturalWidth/img.naturalHeight,
      filter:cs.filter, objectFit:cs.objectFit, borderRadius:cs.borderRadius});
  }
  return out;
}"""

AXE_JS = (ROOT / "audit" / "vendor-axe.min.js").read_text(encoding="utf-8")

COPY_RULES = [
    ("人称误用", r"(?<!您)你(?!们)"),
    ("语气词", r"(亲[，,]|哦[！!～~]|呀[！!])"),
    ("感叹号叠用", r"[！!]{2,}"),
    ("绝对化用语", r"(最强|第一|唯一|顶级|最好|最佳)"),
    ("按钮文案", r"点击这里|点我"),
    ("产品名倒序", r"空间会员平台"),
    ("日期格式", r"(?<!\d)(20\d{2})[./](0?[1-9]|1[0-2])[./](0?[1-9]|[12]\d|3[01])(?!\d)"),
]


def probe(page, meta):
    texts = page.evaluate(TEXT_JS)
    for item in texts:
        bg = item["bg"] or ["#FFFFFF"]
        try:
            result = evaluate(item["fg"], bg, item["size"], item["weight"])
        except ValueError:
            item["error"] = "unsupported-color"
            continue
        item.update(result)
        item["bgImage"] = item["bgImage"] or any(
            "gradient" in b or "url(" in b for b in bg
        )
    body_text = page.inner_text("body")
    copy_hits = []
    for label, pattern in COPY_RULES:
        for m in re.finditer(pattern, body_text):
            start = max(0, m.start() - 12)
            copy_hits.append({"rule": label, "match": m.group(0),
                              "context": body_text[start:m.end() + 12].replace("\n", " ")})
    return {
        "id": meta["id"],
        "category": meta["cat"],
        "name": meta["name"],
        "file": meta["file"],
        "viewport": {"w": meta["w"], "h": meta["h"]},
        "texts": texts,
        "styles": page.evaluate(STYLE_JS),
        "logos": page.evaluate(LOGO_JS),
        "icons": page.evaluate(ICON_JS),
        "images": page.evaluate(IMG_JS),
        "copyHits": copy_hits,
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--only", default="")
    args = parser.parse_args()
    only = {s.strip() for s in args.only.split(",") if s.strip()}
    manifest = json.loads((ROOT / "corpus" / "pages.json").read_text(encoding="utf-8"))
    pages = [p for p in manifest["pages"] if not only or p["id"] in only]
    RAW.mkdir(parents=True, exist_ok=True)
    SHOTS.mkdir(parents=True, exist_ok=True)
    failures = 0
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        for meta in pages:
            ctx = browser.new_context(viewport={"width": meta["w"], "height": meta["h"]},
                                      device_scale_factor=1)
            page = ctx.new_page()
            url = (ROOT / "corpus" / meta["file"]).resolve().as_uri()
            try:
                page.goto(url, wait_until="load")
                page.wait_for_timeout(120)
                data = probe(page, meta)
                page.add_script_tag(content=AXE_JS)
                axe = page.evaluate(
                    """async () => await axe.run(document, {runOnly: {type: "rule", values: ["color-contrast"]}})"""
                )
                data["axe"] = {
                    "violations": axe.get("violations", []),
                    "incomplete": axe.get("incomplete", []),
                    "testEngine": axe.get("testEngine", {}),
                }
                page.screenshot(path=str(SHOTS / f"{meta['id']}.png"), full_page=True)
                (RAW / f"{meta['id']}.json").write_text(
                    json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
                fails = [t for t in data["texts"] if t.get("pass") is False and not t.get("bgImage")]
                print(f"{meta['id']}: texts={len(data['texts'])} contrast_fail={len(fails)} "
                      f"axe={len(axe.get('violations', []))} logos={len(data['logos'])}")
            except Exception as exc:  # noqa: BLE001
                failures += 1
                print(f"{meta['id']}: ERROR {exc}", file=sys.stderr)
            finally:
                ctx.close()
        browser.close()
    print(f"pages={len(pages)} failures={failures}")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())