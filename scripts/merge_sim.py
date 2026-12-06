#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# Designed by TiantianYe
"""合并可行性模拟（EA-105 真机口径裁决）：给定候选合并页的块清单，用微软雅黑
真实度量（与 sim_overflow.py 同款模型，EA-89~94 校准）计算合并后内容底边，
≤7.35 放行（余量 0.14）、7.35~7.49 compact 临界、>7.49 物理不可行。
表格块不参与模拟（真机表行高由行距压缩，EA-93）——含表格的对用渲染实测把关。
用法：python merge_sim.py  →  打印每对合并的模拟底边与裁决
"""
import json, math, os, re, sys
from lxml import etree
import pymupdf

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"

with open(os.path.join(ROOT, "extract", "content.json"), encoding="utf-8") as f:
    D = json.load(f)
BLOCKS = D["blocks"]
RID2T = D["rid2target"]
IMG_INFO = D["img_info"]

M_T = re.compile(r"<m:t(?:\s[^>]*)?>([^<]*)</m:t>")
HAS_F = re.compile(r"<m:f[ >]")

def _find_msyh():
    for p in [os.path.expanduser("~/Library/Fonts/msyh.ttc"),
              "/Applications/文档编辑/Microsoft Word.app/Contents/Resources/DFonts/msyh.ttc",
              "/Applications/Microsoft Word.app/Contents/Resources/DFonts/msyh.ttc"]:
        if os.path.exists(p):
            return p
    raise FileNotFoundError("msyh.ttc not found")

FONT = pymupdf.Font(fontfile=_find_msyh())
BOX_W = (12.33 - 0.12) * 72
# 八年级 130% 行距锚点：LO PDF 行顶间距实测 25pt = 0.347in/行 → 取 0.35 保守
H_TEXT, H_FRAC, H_NEST = 0.35, 0.48, 0.70
TOP = 1.14
LIMIT = 7.35          # 放行线（底边）
LIMIT_COMPACT = 7.49  # compact 临界线（=物理底）

# 与 plan_slides.IMG_MAX_H 同步的图限高（手改这里不影响管线；仅用于模拟预判）
IMG_CAP = {}
with open(os.path.join(ROOT, "scripts", "plan_slides.py"), encoding="utf-8") as f:
    m = re.search(r"IMG_MAX_H\s*=\s*\{(.*?)\}", f.read(), re.S)
    if m:
        for km in re.finditer(r'"(media/[^"]+|[^"]+)":\s*([0-9.]+)', m.group(1)):
            IMG_CAP[km.group(1).replace("media/", "")] = float(km.group(2))

def img_disp_h(b):
    # 与 plan.img_display_size 同口径：默认限高 2.2（放大规则偏保守忽略）、IMG_MAX_H cap
    for r in b.get("runs", []):
        if "img" in r:
            fn = RID2T.get(r["img"]["rid"], "")
            base = fn.split("/")[-1]
            cy = r["img"].get("cy", 0) / 914400
            cap = IMG_CAP.get(base, 2.2)
            return min(max(cy if cy > 0 else 2.2, 2.2), cap) if False else min(2.2, cap)
    return None

def para_sim_h(bi):
    """单块模拟高（EA-91 模型）；返回 (h, is_table)"""
    b = BLOCKS[bi]
    if b.get("kind") == "table":
        return None, True
    if b.get("kind") != "para":
        return 0.3, False
    ih = img_disp_h(b)
    if ih is not None and not any("t" in r and r.get("t", "").strip() for r in b.get("runs", [])):
        return ih, False  # 纯图块
    tw = fw = 0.0
    n_single = n_nested = 0
    for r in b.get("runs", []):
        if "t" in r and r.get("t"):
            tw += FONT.text_length(r["t"], fontsize=16)
        elif "math" in r:
            chars = "".join(M_T.findall(r["math"]))
            fw += len(chars) * 0.85 * 16
            om = f"<root>{r['math']}</root>"
            root = etree.fromstring(om)
            for f_el in root.iter(M + "f"):
                if any(True for g in f_el.iter(M + "f") if g is not f_el):
                    n_nested += 1
                else:
                    n_single += 1
    total = tw + fw
    lines = max(1, math.ceil(total / BOX_W + 0.02))
    h = lines * H_TEXT
    h += min(n_single, lines) * (H_FRAC - H_TEXT)
    h += min(n_nested, lines) * (H_NEST - H_TEXT)
    if ih is not None:
        h += ih  # 文字+图混合段（图随段）
    return h, False

PAIRS = [
    ("extra 4.2(6) 290+291 闵行23 答案解析", [290, 291]),
    ("extra 4.2(10) 明珠20 题干图+答案解析", [328, 329, 330, 331, 332, 333, 334, 335]),
    ("6+7   2.3 选择题", [40, 41, 42, 43, 44]),
    ("8+9   2.4 选择题", [47, 48, 49, 50, 51]),
    ("14+15 2.7 选择题", [72, 73, 74, 75, 76, 77]),
    ("23+24 3.2(4) 闵行17", [128, 129, 130, 131, 132, 133, 134]),
    ("30+31 3.3(1)+(2)", [166, 167, 168, 169, 170, 172, 173, 174, 175]),
    ("32+33 3.3(3)+(4)", [177, 178, 179, 180, 182, 183, 184, 185]),
    ("50+51 4.2(7) 杨浦21", [293, 294, 295, 296, 297, 298, 299, 300]),
    ("52+53 4.2(8) 风华26", [305, 306, 307, 308, 309, 310, 311, 312]),
    ("54+55 4.2(9) 闵行25", [318, 319, 320, 321, 322, 323, 324]),
    ("63+64 5.2(1) 建平26 图上提", [368, 369, 370, 371, 372, 373, 374, 375]),
    ("64+65 5.2(1) 答案解析合并", [376, 377, 378, 379, 380]),
    ("66+67 5.2(2) 浦东26 图上提", [382, 383, 384, 385, 386, 387, 388]),
    ("67+68 5.2(2) 答案解析合并", [389, 390, 391, 392]),
    ("69+70 5.2(3) 闵行27 图上提", [393, 395, 396, 397, 398, 399, 400, 401]),
    ("70+71 5.2(3) 答案解析合并", [402, 403, 404, 405]),
    ("73+74 5.3(1) 杨浦25 图4-5并上", [416, 417, 418, 419]),
    ("74+75 5.3(1) 答案解析合并", [420, 421, 422, 423, 424]),
    ("77+78 5.3(2) 明珠25 答案解析合并", [433, 434, 435, 436, 437]),
]

def main():
    print(f"{'合并对':<32} {'模拟底边':>8}  {'表格':>4}  裁决")
    for name, blk in PAIRS:
        total = 0.0
        gap_n = 0
        has_table = False
        prev = None
        for bi in blk:
            h, is_t = para_sim_h(bi)
            if is_t:
                has_table = True
                continue
            if prev is not None and bi - prev > 1:
                total += 0.20  # 组间 GAP（compact 后）
                gap_n += 1
            total += h + 0.02  # compact 块间
            prev = bi
        bottom = TOP + total
        if has_table:
            verdict = "含表格→force+渲染实测把关"
        elif bottom <= LIMIT:
            verdict = "✓ 放行"
        elif bottom <= LIMIT_COMPACT:
            verdict = "△ compact 临界（渲染实测把关）"
        else:
            verdict = "✗ 模拟放不下（物理不可行）"
        print(f"{name:<32} {bottom:>7.2f}in  {'是' if has_table else '否':>4}  {verdict}")

if __name__ == "__main__":
    main()
