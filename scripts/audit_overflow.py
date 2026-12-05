# -*- coding: utf-8 -*-
"""全片真机字形重叠审计：79版每块 → 87版真机PDF定位 → 真机字形范围 vs 声明高度"""
import re, sys
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
import pymupdf

EMU = 914400
MCC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
def q(el): return etree.QName(el).localname
def a_text(el):
    return "".join(t.text or "" for t in el.iter(A + "t"))
def cn(s):
    """中文核心串（过滤公式字符）"""
    return "".join(c for c in s if '\u4e00' <= c <= '\u9fff' or c in '（）、．？')

def rows_of(pg, ytop=74, ybot=505):
    spans = []
    for blk in pg.get_text("dict")["blocks"]:
        if blk.get("type") != 0: continue
        for ln in blk["lines"]:
            for sp in ln["spans"]:
                if sp["text"].strip():
                    spans.append((sp["bbox"][1], sp["bbox"][3], sp["bbox"][0], sp["text"]))
    spans.sort()
    rows = []
    for y0, y1, x0, t in spans:
        if y0 < ytop or y0 > ybot: continue
        if rows and y0 - rows[-1]["y0"] < 3.0:
            r = rows[-1]; r["y1"] = max(r["y1"], y1); r["t"] += t
        else:
            rows.append({"y0": y0, "y1": y1, "t": t})
    return rows

def get_blocks(slide):
    """顶层内容块（排除页眉/页脚/装饰）"""
    out = []
    for el in slide.shapes._spTree:
        if q(el) not in ("sp", "AlternateContent", "graphicFrame"): continue
        target = el
        if q(el) == "AlternateContent":
            target = el.find(MCC) or el
        nv = next((x for x in target.iter() if q(x) == "cNvPr" and x.get("id")), None)
        off = el.find(f".//{A}off")
        ext = el.find(f".//{A}ext")
        if off is None or nv is None: continue
        top = int(off.get("y")) / EMU
        h = int(ext.get("cy")) / EMU if ext is not None else 0
        ts = a_text(el).strip()
        if not ts: continue  # 装饰
        if top < 0.9 or top > 6.5: continue  # 页眉区/页脚区
        out.append({"top": top, "h": h, "txt": ts, "head": ts.replace("\n", "")[:20], "el": el})
    out.sort(key=lambda b: b["top"])
    return out

def main(pptx_path, true_pdf):
    prs = Presentation(pptx_path)
    d = pymupdf.open(true_pdf)
    cache = {p: rows_of(d[p]) for p in range(len(d))}
    # 预计算每页每行的中文串
    row_cn = {p: [cn(r["t"]) for r in cache[p]] for p in cache}

    results = []
    for pno, slide in enumerate(prs.slides):
        blocks = get_blocks(slide)
        if len(blocks) < 2: continue
        # 找真机源页：顺序锚定得分最高的页
        best = None
        for p in cache:
            rows = cache[p]; rcs = row_cn[p]
            ri, hits = 0, 0
            for b in blocks:
                key = cn(b["head"])[:8]
                if len(key) < 4: continue
                for j in range(ri, len(rows)):
                    if rcs[j].startswith(key):
                        hits += 1; ri = j + 1; break
            if hits >= max(1, int(len(blocks) * 0.6)):
                if best is None or hits > best[1]:
                    best = (p, hits)
        if best is None:
            results.append({"page": pno + 1, "status": "未定位真机页", "overlaps": []})
            continue
        p_true = best[0]
        rows, rcs = cache[p_true], row_cn[p_true]
        # 顺序锚定每块
        anchors = []
        ri = 0
        for b in blocks:
            key = cn(b["head"])[:8]
            y0 = None
            if len(key) >= 4:
                for j in range(ri, len(rows)):
                    if rcs[j].startswith(key):
                        y0 = rows[j]["y0"]; ri = j; break
            anchors.append(y0)
        # 块真机范围：仅对"本块与下一块均锚定成功"的块对判定（双锚约束，防跨块误吞）
        for bi, b in enumerate(blocks):
            if anchors[bi] is None: continue
            nxt_bi = None
            for bj in range(bi + 1, len(blocks)):
                if anchors[bj] is not None:
                    nxt_bi = bj; break
            if nxt_bi is None: continue   # 本块是最后一个锚定块 → 无法界定 → 跳过
            if anchors[nxt_bi] <= anchors[bi]: continue  # 锚序异常 → 跳过
            end_y = anchors[nxt_bi]
            span_rows = [r for r in rows if r["y0"] >= anchors[bi] - 2 and r["y0"] < end_y - 2]
            if not span_rows: continue
            true_top = min(r["y0"] for r in span_rows)
            true_bot = max(r["y1"] for r in span_rows)
            span_in = (true_bot - true_top) / 72
            ov = span_in + 0.06 - b["h"]
            # 字形底 vs 下一块 top
            nxt = next((blocks[k] for k in range(bi + 1, len(blocks))), None)
            true_bottom_in = b["top"] + span_in
            hit = nxt is not None and true_bottom_in > nxt["top"] + 0.01
            results.append({"page": pno + 1, "block": b["head"][:16], "decl": b["h"],
                            "true": span_in, "ov": ov, "bottom": true_bottom_in,
                            "next_top": nxt["top"] if nxt else None, "hit": hit,
                            "true_page": p_true + 1})
    return results

if __name__ == "__main__":
    pptx_path = sys.argv[1]
    true_pdf = sys.argv[2]
    res = main(pptx_path, true_pdf)
    print("===== 溢出块（真机字形底 > 下一块 top） =====")
    n = 0
    for r in res:
        if r.get("hit"):
            n += 1
            print(f"p{r['page']} [{r['block']}] 声明h={r['decl']:.2f} 真机={r['true']:.2f} "
                  f"字形底={r['bottom']:.2f} > 下一块top={r['next_top']:.2f} (溢出{r['bottom']-r['next_top']:.2f}in, 真机页{r['true_page']})")
    print(f"\n重叠块总数: {n}")
    unmatched = [r for r in res if r.get("status")]
    if unmatched:
        print("未定位页:", [r["page"] for r in unmatched])
