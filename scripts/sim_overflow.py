# -*- coding: utf-8 -*-
"""全片折行模拟审计：微软雅黑度量模拟 PowerPoint 折行 → 真实块高 vs 声明"""
import math
from pptx import Presentation
from lxml import etree
import pymupdf

EMU = 914400
MCC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
NSP = {"a": A[1:-1], "m": M[1:-1]}
def q(el): return etree.QName(el).localname
def a_text(el):
    return "".join(t.text or "" for t in el.iter(A + "t"))

FONT = pymupdf.Font(fontfile="/Users/tiantianye/Library/Fonts/msyh.ttc")
LINE_W = (12.33 - 0.12 - 0.375) * 72   # 有效行宽 ~850pt
PAD = 0.06                              # 块内 padding (in)
H_TEXT, H_FRAC, H_NEST = 0.30, 0.44, 0.65

def block_runs(el):
    """块的 (文字宽pt, 公式宽pt, 单层分式数, 嵌套分式数)"""
    tw = fw = 0.0
    n_single = n_nested = 0
    for pa in el.iter():
        if q(pa) != "p": continue
        for r in pa:
            if q(r) == "r":
                t = r.find(f"{A}t")
                if t is not None and t.text:
                    tw += FONT.text_length(t.text, fontsize=16)
            elif q(r) == "AlternateContent":
                om = next((x for x in r.iter() if q(x) == "oMath"), None)
                if om is not None:
                    chars = "".join(x.text or "" for x in om.iter(f"{M}t"))
                    fw += len(chars) * 0.85 * 16
                    for f in om.iter():
                        if q(f) != "f": continue
                        if any(True for g in f.iter() if q(g) == "f" and g is not f):
                            n_nested += 1
                        else:
                            n_single += 1
    return tw, fw, n_single, n_nested

def get_blocks(slide):
    out = []
    for el in slide.shapes._spTree:
        if q(el) not in ("sp", "AlternateContent", "graphicFrame"): continue
        target = el
        if q(el) == "AlternateContent":
            t2 = el.find(MCC) or el
            nv = next((x for x in t2.iter() if q(x) == "cNvPr" and x.get("id")), None)
        else:
            nv = next((x for x in el.iter() if q(x) == "cNvPr" and x.get("id")), None)
        off = el.find(f".//{A}off"); ext = el.find(f".//{A}ext")
        if off is None or nv is None: continue
        ts = a_text(el).strip()
        if not ts: continue
        top = int(off.get("y")) / EMU
        if top < 0.90 or top > 6.50: continue
        out.append({"el": el, "top": top, "h": int(ext.get("cy")) / EMU if ext is not None else 0,
                    "head": ts.replace("\n", "")[:18]})
    out.sort(key=lambda b: b["top"])
    return out

def sim_height(b):
    tw, fw, n_single, n_nested = block_runs(b["el"])
    total = tw + fw
    lines = max(1, math.ceil(total / LINE_W + 0.02))
    h = lines * H_TEXT
    h += min(n_single, lines) * (H_FRAC - H_TEXT)   # 单层分式行加高
    h += min(n_nested, lines) * (H_NEST - H_TEXT)   # 嵌套行加高
    return h, lines, H_TEXT

def main(pptx_path):
    prs = Presentation(pptx_path)
    print("===== 全片折行模拟审计（微软雅黑度量） =====")
    issues = []
    for pno, slide in enumerate(prs.slides):
        blocks = get_blocks(slide)
        if not blocks: continue
        # 模拟每块
        for b in blocks:
            b["sim_h"], b["lines"], b["row_h"] = sim_height(b)
            if b["lines"] > 15 or b["h"] > 3.0:
                b["skip"] = True   # 表格/超大块：文本行模型不适用
        # 重叠判定：模拟字形底 > 下一块 top
        for i, b in enumerate(blocks):
            sim_bottom = b["top"] + b["sim_h"]
            nxt = blocks[i + 1] if i + 1 < len(blocks) else None
            nxt_top = nxt["top"] if nxt else 6.95
            if sim_bottom > nxt_top + 0.02:
                issues.append((pno + 1, b, sim_bottom, nxt_top))
    for pg, b, bot, nxt in issues:
        print(f"p{pg} [{b['head']}] 声明={b['h']:.2f} 模拟={b['sim_h']:.2f}({b['lines']}行×{b['row_h']:.2f}) "
              f"模拟底={bot:.2f} > 下一块top={nxt:.2f} (压{bot-nxt:.2f}in)")
    print(f"\n模拟重叠块总数: {len(issues)}")
    return issues

if __name__ == "__main__":
    import sys
    main(sys.argv[1])
