# -*- coding: utf-8 -*-
"""全片折行模拟审计：微软雅黑度量模拟 PowerPoint 折行 → 真实块高 vs 声明

原理（EA-89~94）：LO 用 HiraginoSansGB 折行与 PowerPoint（微软雅黑）字宽不同，
LO 截图对"折行型重叠"是盲区——本脚本用微软雅黑真实度量模拟 PPT 折行。
行高锚点依赖工程行距参数（EA-91）：默认 0.30/0.44/0.65 为"行距 100% 段后 5pt"口径，
行距不同的工程先用真机渲染校准后再套用。
"""
import math
import os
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

def _find_msyh():
    """微软雅黑字体探测：用户字体目录 → Office DFonts（macOS）"""
    candidates = [
        os.path.expanduser("~/Library/Fonts/msyh.ttc"),
        "/Applications/文档编辑/Microsoft Word.app/Contents/Resources/DFonts/msyh.ttc",
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts/msyh.ttc",
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    raise FileNotFoundError(
        "未找到微软雅黑 msyh.ttc：请从 Office 安装目录复制到 ~/Library/Fonts/"
        "（cp '/Applications/文档编辑/Microsoft Word.app/Contents/Resources/DFonts/msyh.ttc' ~/Library/Fonts/）"
    )

FONT = pymupdf.Font(fontfile=_find_msyh())
BOX_W = (12.33 - 0.12) * 72             # 有效行宽基线 ~879pt（全宽减框内边距）
H_TEXT, H_FRAC, H_NEST = 0.30, 0.44, 0.65

def block_line_w(el):
    """块的有效行宽：全宽基线 − 段落缩进（marL+indent，pt）——缩进全局扣 0.375 会对
    无缩进段产生假警报（真机 2 行模拟 3 行），必须按块实际段落属性动态算（EA-93）"""
    marl = 0.0
    for pPr in el.iter(f"{A}pPr"):
        if pPr.get("marL"): marl = max(marl, float(pPr.get("marL")) / EMU * 72)
        if pPr.get("indent"): marl += max(0.0, float(pPr.get("indent")) / EMU * 72)
    return BOX_W - marl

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
        cy = int(ext.get("cy")) / EMU if ext is not None and ext.get("cy") else 0
        out.append({"el": el, "top": top, "h": cy, "kind": q(el),
                    "head": ts.replace("\n", "")[:18]})
    out.sort(key=lambda b: b["top"])
    return out

def sim_height(b):
    tw, fw, n_single, n_nested = block_runs(b["el"])
    total = tw + fw
    line_w = block_line_w(b["el"])
    lines = max(1, math.ceil(total / line_w + 0.02))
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
            # 表格/超大块：文本行模型不适用（EA-93/94——真机表行高由行距属性压缩）
            has_tbl = any(True for x in b["el"].iter() if q(x) == "tbl")
            if b["kind"] == "graphicFrame" or has_tbl or b["lines"] > 15 or b["h"] > 3.0:
                b["skip"] = True
        # 重叠判定：模拟字形底 > 下一块 top（skip 块不参与判定，也不作为"下一块"边界）
        kept = [b for b in blocks if not b.get("skip")]
        for i, b in enumerate(kept):
            sim_bottom = b["top"] + b["sim_h"]
            nxt = kept[i + 1] if i + 1 < len(kept) else None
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
