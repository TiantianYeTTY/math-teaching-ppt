#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""整篇内容归属审计：每页段落文本唯一前缀匹配 content.json 组，报告跨组/乱序页"""
import json, zipfile, re, sys
from lxml import etree

with open('extract/content.json', encoding='utf-8') as f:
    D = json.load(f)
BLOCKS = D['blocks']
group_of = {}
cur = None
gid = 0
for idx, b in enumerate(BLOCKS):
    st = b.get('style')
    if b.get('kind') == 'para' and st in ('1', '2', '4'):
        gid += 1
        cur = gid
    group_of[idx] = cur if cur else 1
group_label = {}
for idx, b in enumerate(BLOCKS):
    g = group_of[idx]
    if g not in group_label:
        t = ''.join(r.get('t', '') for r in b.get('runs', []))
        group_label[g] = t[:16] if t else f'(非段落组 {g})'

def norm(t):
    return t.replace('\u2062', '').replace('\u2060', '').replace('\xa0', ' ').replace('\t', '  ').strip()

prefix_map = {}
for idx, b in enumerate(BLOCKS):
    if b.get('kind') != 'para':
        continue
    t = norm(''.join(r.get('t', '') for r in b.get('runs', [])))
    if len(t) < 14:
        continue
    pre = t[:16]
    prefix_map.setdefault(pre, set()).add(group_of[idx])
unique_pre = {}
for pre, gs in prefix_map.items():
    if len(gs) == 1:
        unique_pre[pre] = next(iter(gs))
print(f'唯一前缀段数: {len(unique_pre)} / {len(prefix_map)}')

DELIVER = sys.argv[1] if len(sys.argv) > 1 else 'teaching_ppt.pptx'
z = zipfile.ZipFile(DELIVER)
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
MCF = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback'

def page_seq(sn):
    root = etree.fromstring(z.read(f'ppt/slides/slide{sn}.xml'))
    seq = []
    for sp in root.find(f'{P}cSld/{P}spTree'):
        tag = etree.QName(sp).localname
        if tag not in ('sp', 'AlternateContent', 'pic', 'graphicFrame'):
            continue
        el = etree.fromstring(etree.tostring(sp))
        for fb in list(el.iter(MCF)):
            fb.getparent().remove(fb)
        t = ''.join(x.text or '' for x in el.iter(f'{A}t')).strip()
        t = norm(t)
        if len(t) < 14:
            continue
        g = None
        for L in range(16, 9, -1):
            pre = t[:L]
            if pre in unique_pre:
                g = unique_pre[pre]
                break
        if g:
            seq.append((g, t[:14]))
    return seq

mis = []
for sn in range(2, 80):
    seq = page_seq(sn)
    if not seq:
        continue
    gids = [g for g, t in seq]
    ugs = sorted(set(gids))
    if len(ugs) <= 1:
        continue
    contiguous = all(ugs[i + 1] - ugs[i] in (0, 1) for i in range(len(ugs) - 1))
    if (not contiguous) or gids != sorted(gids):
        labels = [f'G{g}:{group_label[g][:12]}' for g in ugs]
        mis.append((sn, labels, seq))

print('=== 精确审计：跨组/乱序页 ===')
for sn, labels, seq in mis:
    print(f'--- p{sn}: {labels}')
    for g, t in seq:
        print(f'    G{g} | {t}')
print(f'\n共 {len(mis)} 页标记')
