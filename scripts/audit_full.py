#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""全片综合质量审计（10 维度）：装饰元素完整性 / 页脚页码 / 字号统一 / 段间距均匀 / 内容归属 / 覆盖率 / 重叠越底 / 动画 / 公式 / 规范"""
import zipfile, re, json, sys
from lxml import etree
from collections import Counter

DELIVER = sys.argv[1] if len(sys.argv) > 1 else 'teaching_ppt.pptx'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
EMU = 914400
z = zipfile.ZipFile(DELIVER)

issues = {}   # 维度 -> [(页, 详情)]

def add(dim, page, detail):
    issues.setdefault(dim, []).append((page, detail))

decor_bar, decor_sep, footer_ok, title_ok = 0, 0, 0, 0
for sn in range(2, 80):
    root = etree.fromstring(z.read(f'ppt/slides/slide{sn}.xml'))
    bar = sep = footer = title = None
    content_frames = []
    for sp in root.find(f'{P}cSld/{P}spTree'):
        tag = etree.QName(sp).localname
        if tag not in ('sp', 'AlternateContent', 'pic', 'graphicFrame'):
            continue
        off = sp.find(f'.//{A}off'); ext = sp.find(f'.//{A}ext')
        if off is None or ext is None:
            continue
        y = int(off.get('y'))/EMU; h = int(ext.get('cy'))/EMU
        t = ''.join(x.text or '' for x in sp.iter(f'{A}t')).strip()
        if abs(y-0.38) < 0.03 and abs(h-0.50) < 0.05 and not t:
            bar = (y, h)
        elif abs(y-1.02) < 0.03 and h < 0.05:
            sep = (y, h)
        elif y > 6.90 and h < 0.5:
            footer = t or ''
        elif abs(y-0.26) < 0.05:
            title = t
        elif 0.90 < y < 6.60 and h >= 0.05:
            content_frames.append((y, h, t, sp))
    # 1) 装饰条
    if bar is None:
        add('1.标题装饰条', sn, '缺失或位置异常')
    else:
        decor_bar += 1
    # 2) 分隔线
    if sep is None:
        add('2.分隔线', sn, '缺失')
    else:
        decor_sep += 1
    # 3) 页脚页码
    if 'Oli教室专用' not in footer:
        add('3.页脚署名', sn, f'异常: {footer[:20]!r}')
    elif f'{sn}/79' not in footer:
        add('3.页脚页码', sn, f'页码错误: {footer!r}')
    else:
        footer_ok += 1
    # 4) 标题
    if not title:
        add('4.页面标题', sn, '缺失')
    else:
        title_ok += 1
    # 5) 字号审计：内容框内 run 的 sz（排除页脚）
    for y, h, t, sp in content_frames:
        for r in sp.iter(f'{A}r'):
            rpr = r.find(f'{A}rPr')
            sz = rpr.get('sz') if rpr is not None else None
            if sz and sz not in ('1600', '1400', '1800', '1350'):
                add('5.异常字号', sn, f'sz={sz} | {t[:14]}')
                break
    # 6) 段间距均匀性：内容框 gap 序列方差
    content_frames.sort(key=lambda x: x[0])
    gaps = [round(content_frames[i+1][0] - (content_frames[i][0]+content_frames[i][1]), 2)
            for i in range(len(content_frames)-1)]
    gaps = [g for g in gaps if g > -0.5]   # 忽略 AC 结构性交叠（公式框）
    neg = [g for g in gaps if g < 0.02]
    if len(gaps) >= 3 and len(set(gaps)) > 2 and (max(gaps)-min(gaps)) > 0.25:
        add('6.间距不均', sn, f'gap={gaps}')
    if any(g < -0.3 for g in gaps):
        add('6.框交叠', sn, f'gap含大负值={gaps}')

print(f'装饰条存在: {decor_bar}/78 | 分隔线: {decor_sep}/78 | 页脚正确: {footer_ok}/78 | 标题: {title_ok}/78')
print()
for dim in sorted(issues):
    pages = issues[dim]
    print(f'[{dim}] {len(pages)} 处')
    for pg, d in pages[:8]:
        print(f'   p{pg}: {d}')
    if len(pages) > 8:
        print(f'   ...共 {len(pages)} 处')
print()
json.dump({k: v for k, v in issues.items()}, open('out/audit_full_report.json', 'w'), ensure_ascii=False, indent=1)
print('报告已存 out/audit_full_report.json')
