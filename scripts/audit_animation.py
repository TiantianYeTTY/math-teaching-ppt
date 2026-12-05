#!/usr/bin/env python3
"""全片动画深度自检（7 项维度）——validate.py B 项（拍数）之外的动画语义审计。

用法：python scripts/audit_animation.py <pptx路径> [plan/slides.json]
检查维度：
  1. mainSeq 唯一（多序列=自动播放常显 bug，EA-46页教训）
  2. 顶层拍数 = 计划拍数（units 数；merged_box 页=1；合并页=两页之和）
  3. 每拍 nodeType 模式：首=clickEffect、其余=withEffect
  4. 效果类型：全部 animEffect transition=in + filter=fade
  5. spTgt 引用的形状 id 全部存在
  6. 无常显形状：正文区（y 1.05~7.0）有文字的 sp/pic 必须有动画目标
     （graphicFrame 表格豁免——随拍内其他目标出现）
  7. 拍顺序 = 内容视觉顺序（每拍目标 min-y ≥ 上一拍 max-y，表格按其坐标参与）
输出：逐页 OK/问题清单；exit 1 若有问题。
"""
import zipfile, re, json, sys
from lxml import etree

NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'

def audit(path, plan_json=None):
    z = zipfile.ZipFile(path)
    S = json.load(open(plan_json, encoding='utf-8')) if plan_json else None
    def plan_beats(n):
        if not S: return None
        pages = ([S[25], S[26]] if n == 26 else
                 [S[46], S[47]] if n == 46 else
                 [S[(n if n < 26 else (n + 1 if n < 46 else n + 2)) - 1]])
        return sum(1 if pg.get('merged_box') else len(pg.get('units', [])) for pg in pages)
    names = sorted([f for f in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', f)],
                   key=lambda s: int(re.search(r'\d+', s).group(0)))
    issues, detail = [], []
    for f in names:
        n = int(re.search(r'\d+', f).group(0))
        x = z.read(f).decode('utf-8')
        if n == 1:
            detail.append((n, '封面', '-', 'OK')); continue
        m = re.search(r'<p:timing[ >].*</p:timing>', x, re.S)
        probs = []
        if not m:
            issues.append((n, '无 timing')); detail.append((n, '-', '-', '无 timing')); continue
        root = etree.fromstring(('<root xmlns:p="%s" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">%s</root>'
                                 % (NS_P, m.group(0))).encode())[0]
        seqs = root.findall('.//{%s}seq' % NS_P)
        if len(seqs) != 1: probs.append(f'mainSeq 数={len(seqs)}')
        ctl = seqs[0].find('{%s}cTn' % NS_P).find('{%s}childTnLst' % NS_P)
        tops = [c for c in ctl if etree.QName(c).localname == 'par']
        plan = plan_beats(n)
        if plan is not None and len(tops) != plan: probs.append(f'拍数 {len(tops)}≠计划 {plan}')
        beat_tgts = []
        for bi, par in enumerate(tops):
            tgts = [t.get('spid') for t in par.iter('{%s}spTgt' % NS_P)]
            nts = [c.get('nodeType') for c in par.iter('{%s}cTn' % NS_P) if c.get('nodeType')]
            beat_tgts.append(tgts)
            if not nts or nts[0] != 'clickEffect': probs.append(f'拍{bi+1}首节点={nts[0] if nts else "无"}')
            bad = set(t for t in nts[1:] if t != 'withEffect')
            if bad: probs.append(f'拍{bi+1}节点含{bad}')
        bad_fx = sum(1 for a in root.iter('{%s}animEffect' % NS_P)
                     if a.get('transition') != 'in' or not (a.get('filter') or '').startswith('fade'))
        if bad_fx: probs.append(f'非 fade-in {bad_fx}')
        ids = set(re.findall(r'<p:cNvPr id="(\d+)"', x))
        all_tgts = [t for tg in beat_tgts for t in tg]
        miss = [t for t in set(all_tgts) if t not in ids]
        if miss: probs.append(f'引用缺失 {miss}')
        no_anim, id2y = [], {}
        for sp in re.findall(r'<p:sp>.*?</p:sp>|<p:pic>.*?</p:pic>|<p:graphicFrame>.*?</p:graphicFrame>', x, re.S):
            mid = re.search(r'<p:cNvPr id="(\d+)"', sp)
            off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>', sp)
            txt = ''.join(re.findall(r'<a:t>([^<]*)</a:t>', sp)).strip()
            if not (mid and off): continue
            y = int(off.group(2))/914400
            kind = 'tbl' if 'graphicFrame' in sp[:40] else ('pic' if sp.startswith('<p:pic') else 'sp')
            id2y[mid.group(1)] = y
            if kind != 'tbl' and 1.05 <= y <= 7.0 and txt and mid.group(1) not in set(all_tgts):
                no_anim.append((mid.group(1), txt[:10]))
        if no_anim: probs.append(f'常显 {no_anim[:3]}')
        prev_y = -1
        for bi, tg in enumerate(beat_tgts):
            ys = [id2y.get(t, 99) for t in tg]
            if ys and min(ys) < prev_y - 0.05: probs.append(f'拍{bi+1} y 回跳')
            if ys: prev_y = max(prev_y, max(ys))
        status = 'OK' if not probs else '；'.join(probs[:3])
        detail.append((n, f'{len(tops)}拍/{plan if plan else "-"}计划', f'目标{len(all_tgts)}', status))
        if probs: issues.append((n, probs))
    return issues, detail

if __name__ == '__main__':
    path = sys.argv[1] if len(sys.argv) > 1 else 'out/deck.pptx'
    plan = sys.argv[2] if len(sys.argv) > 2 else None
    issues, detail = audit(path, plan)
    ok = sum(1 for d in detail if d[3] == 'OK')
    print(f'动画深度自检：通过 {ok}/{len(detail)} 页')
    for n, b, t, s in detail:
        if s != 'OK':
            print(f'  ✗ p{n}: {b} {t} → {s}')
    if issues:
        sys.exit(1)
    print('全部通过')
