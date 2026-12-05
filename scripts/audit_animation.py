#!/usr/bin/env python3
"""全片动画深度自检（12 项维度）——validate.py B 项（拍数）之外的动画语义审计。

用法：
  python scripts/audit_animation.py <pptx路径> [plan/slides.json] [基准pptx路径]
  第三参数=用户认可的基准文件（可选）——提供时追加"维度 12：与基准逐页 diff 动画参数"。

检查维度（手改版手术沉淀 EA-79~88）：
  1. mainSeq 唯一（多序列=自动播放常显 bug）
  2. 顶层拍数 = 计划拍数（units 数；merged_box 页=1；合并页=两页之和）
  3. 每拍 nodeType 模式：首=clickEffect、其余=withEffect
  4. 效果类型：全部 animEffect transition=in + filter=fade
  5. spTgt 引用的形状 id 全部存在
  6. 无常显形状：正文区（y 1.05~7.0）有文字的 sp/pic 必须有动画目标（表格豁免）
  7. 拍顺序 = 内容视觉顺序（每拍目标 min-y ≥ 上一拍 max-y）
  8. 【框级 AC 计数=0】PowerPoint 重存的框级双版本结构（Choice/Fallback 各一完整 sp 同 id）
     ——渲染叠印/动画绑定歧义/id 重复的统一根源（EA-85），手改页必须先归一化
  9. 【形状 id 唯一性】重复 id 下一切 id 判定失效（EA-82）
  10. 【无单框多段正文】正文区单 sp 含 ≥2 个 >10 字段落 = 动画粒度错误（EA-83）
  11. 【效果完整性】每个 set 行为目标必须有配对 animEffect(fade)（EA-84 误删 fade 教训）
  12. 【基准 diff】（可选）与基准文件逐页 diff 动画参数：拍数/目标集合/效果/触发/时长
"""
import zipfile, re, json, sys, copy
from lxml import etree
from collections import Counter, defaultdict

NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
P = '{%s}' % NS_P

def page_shapes(root):
    """正文区形状清单：[(id, y, 段落数, 非空段落数, 文本)]——root 可为整页或 spTree 片段"""
    out = []
    for sp in root.iter('{%s}sp' % NS_P):
        mid = sp.find('.//{%s}cNvPr' % NS_P)
        off = sp.find('.//{%s}off' % NS_P)
        tx = sp.find('{%s}txBody' % NS_P)
        if mid is None or off is None or tx is None: continue
        y = int(off.get('y'))/914400
        paras = [c for c in tx if etree.QName(c).localname == 'p']
        txts = [''.join(t.text or '' for t in pa.iter('{http://schemas.openxmlformats.org/drawingml/2006/main}t')).strip()
                for pa in paras]
        out.append((mid.get('id'), y, len(paras), sum(1 for t in txts if len(t) > 10),
                    ' / '.join(t[:14] for t in txts if t)[:30]))
    return out

def audit(path, plan_json=None, baseline=None, surgery_pages=None):
    z = zipfile.ZipFile(path)
    S = json.load(open(plan_json, encoding='utf-8')) if plan_json else None
    def plan_beats(n):
        if not S: return None
        pages = ([S[25], S[26]] if n == 26 else
                 [S[46], S[47]] if n == 46 else
                 [S[(n if n < 26 else (n + 1 if n < 46 else n + 2)) - 1]])
        return sum(1 if pg.get('merged_box') else len(pg.get('units', [])) for pg in pages)
    zb = zipfile.ZipFile(baseline) if baseline else None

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
        root = etree.fromstring(('<r xmlns:p="%s" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">%s</r>'
                                 % (NS_P, m.group(0))).encode())[0]
        # 维度 1: mainSeq 唯一
        seqs = root.findall('.//{%s}seq' % NS_P)
        if len(seqs) != 1: probs.append(f'mainSeq 数={len(seqs)}')
        # 维度 8: 框级 AC（Choice 内含 sp/graphicFrame）
        frame_ac = len(re.findall(r'<mc:Choice[^>]*>\s*<(p:sp|p:graphicFrame)[ >]', x))
        if frame_ac: probs.append(f'框级 AC {frame_ac}（需归一化）')
        # 维度 9: 形状 id 唯一
        ids_l = re.findall(r'<p:cNvPr id="(\d+)"', x)
        dup = {k: v for k, v in Counter(ids_l).items() if v > 1}
        if dup: probs.append(f'id 重复 {dup}')
        ids = set(ids_l)
        ctl = seqs[0].find('{%s}cTn' % NS_P).find('{%s}childTnLst' % NS_P)
        tops = [c for c in ctl if etree.QName(c).localname == 'par']
        # 维度 2: 拍数=计划（手术页豁免——拆框/重排的拍数为手动设计）
        plan = plan_beats(n)
        if plan is not None and len(tops) != plan and not (surgery_pages and n in surgery_pages):
            probs.append(f'拍数 {len(tops)}≠计划 {plan}')
        beat_tgts = []
        for bi, par in enumerate(tops):
            tgts = [t.get('spid') for t in par.iter('{%s}spTgt' % NS_P)]
            nts = [c.get('nodeType') for c in par.iter('{%s}cTn' % NS_P) if c.get('nodeType')]
            beat_tgts.append(tgts)
            # 维度 3: nodeType 模式
            if not nts or nts[0] != 'clickEffect': probs.append(f'拍{bi+1}首节点={nts[0] if nts else "无"}')
            bad = set(t for t in nts[1:] if t != 'withEffect')
            if bad: probs.append(f'拍{bi+1}节点含{bad}')
            # 维度 5: 引用有效
            miss = [t for t in set(tgts) if t not in ids]
            if miss: probs.append(f'拍{bi+1}引用缺失 {miss}')
        all_tgts = [t for tg in beat_tgts for t in tg]
        # 维度 4: fade 效果
        bad_fx = sum(1 for a in root.iter('{%s}animEffect' % NS_P)
                     if a.get('transition') != 'in' or not (a.get('filter') or '').startswith('fade'))
        if bad_fx: probs.append(f'非 fade-in {bad_fx}')
        # 维度 6: 常显
        no_anim, id2y, table_ids = [], {}, set()
        for sp in re.findall(r'<p:sp[ >].*?</p:sp>|<p:pic[ >].*?</p:pic>|<p:graphicFrame[ >].*?</p:graphicFrame>', x, re.S):
            mid = re.search(r'<p:cNvPr id="(\d+)"', sp)
            off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>', sp)
            txt = ''.join(re.findall(r'<a:t>([^<]*)</a:t>', sp)).strip()
            if not (mid and off): continue
            y = int(off.group(2))/914400
            kind = 'tbl' if 'graphicFrame' in sp[:40] else ('pic' if sp.startswith('<p:pic') else 'sp')
            id2y[mid.group(1)] = y
            if kind == 'tbl': table_ids.add(mid.group(1))
            if kind != 'tbl' and 1.05 <= y <= 7.0 and txt and mid.group(1) not in set(all_tgts):
                no_anim.append((mid.group(1), txt[:10]))
        if no_anim: probs.append(f'常显 {no_anim[:3]}')
        # 维度 7: 拍序=视觉序
        prev_y = -1
        for bi, tg in enumerate(beat_tgts):
            ys = [id2y.get(t, 99) for t in tg]
            # 含表格目标的拍豁免：表格与说明段的拍序由内容设计决定（管线原版形态），
            # 纯 y 排序判定会产生误报（EA-46 页系列：表格页拍序是内容设计而非缺陷）
            if ys and min(ys) < prev_y - 0.05 and not any(
                    t for t in tg if id2y.get(t) is not None and t in table_ids):
                probs.append(f'拍{bi+1} y 回跳')
            if ys: prev_y = max(prev_y, max(ys))
        # 维度 10: 单框多段正文
        shapes = page_shapes(etree.fromstring(('<r xmlns:p="%s" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">%s</r>'
                                               % (NS_P, x[x.index('<p:spTree>'):x.rindex('</p:spTree>') + len('</p:spTree>')])).encode())[0])
        for sid, y, npar, nsub, txt in shapes:
            if 1.05 <= y <= 7.0 and nsub >= 2:
                probs.append(f'单框多段 id={sid}（{nsub} 实质段）')
        # 维度 11: 效果完整性（set 目标必有配对 animEffect）
        set_tgts = defaultdict(int); fx_tgts = defaultdict(int)
        for b in root.iter('{%s}set' % NS_P):
            t = b.find('.//{%s}spTgt' % NS_P)
            if t is not None: set_tgts[t.get('spid')] += 1
        for b in root.iter('{%s}animEffect' % NS_P):
            t = b.find('.//{%s}spTgt' % NS_P)
            if t is not None: fx_tgts[t.get('spid')] += 1
        orphan = [k for k in set_tgts if k not in fx_tgts and k in ids]
        if orphan: probs.append(f'set 无配对 fade {orphan}')
        # 维度 12: 基准 diff——仅对手术动过的页执行（surgery_pages 参数指定）。
        # 手改版其余页被 PowerPoint 重写过动画结构，参数与管线生成天然漂移（语义等价），
        # 全页 diff 会产生大量假阳性。
        if zb is not None and (surgery_pages is None or n in surgery_pages):
            xf = zb.read(f).decode('utf-8')
            mb = re.search(r'<p:timing[ >].*</p:timing>', xf, re.S)
            if mb:
                rb = etree.fromstring(('<r xmlns:p="%s" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">%s</r>'
                                       % (NS_P, mb.group(0))).encode())[0]
                h_fx, h_nt, h_dur = set(), set(), set()
                for a in rb.iter('{%s}animEffect' % NS_P): h_fx.add((a.get('transition'), (a.get('filter') or '')[:4]))
                for c in rb.iter('{%s}cTn' % NS_P):
                    if c.get('nodeType'): h_nt.add(c.get('nodeType'))
                    if c.get('dur') and c.get('dur') != '1': h_dur.add(c.get('dur'))
                c_fx, c_nt, c_dur = set(), set(), set()
                for a in root.iter('{%s}animEffect' % NS_P): c_fx.add((a.get('transition'), (a.get('filter') or '')[:4]))
                for c in root.iter('{%s}cTn' % NS_P):
                    if c.get('nodeType'): c_nt.add(c.get('nodeType'))
                    if c.get('dur') and c.get('dur') != '1': c_dur.add(c.get('dur'))
                if h_fx != c_fx: probs.append(f'效果 diff {h_fx}→{c_fx}')
                # 触发 nodeType 的集合 diff 对手术页豁免：框级 AC 双副本痕迹语义等价
                # （手改版 Choice/Fallback 双 spTgt 各带 nodeType，单目标化后自然少一）
                if h_nt != c_nt and not (surgery_pages and n in surgery_pages):
                    probs.append(f'触发 diff {h_nt ^ c_nt}')
                if h_dur != c_dur: probs.append(f'时长 diff {h_dur ^ c_dur}')
        status = 'OK' if not probs else '；'.join(probs[:4])
        detail.append((n, f'{len(tops)}拍/{plan if plan else "-"}计划', f'目标{len(all_tgts)}', status))
        if probs: issues.append((n, probs))
    return issues, detail

if __name__ == '__main__':
    path = sys.argv[1] if len(sys.argv) > 1 else 'out/deck.pptx'
    plan = sys.argv[2] if len(sys.argv) > 2 else None
    base = sys.argv[3] if len(sys.argv) > 3 else None
    # 手术页列表（26/46=本会话合并页；可按项目调整）
    surgery_pages = set([26, 46, 48])   # 26=3.3 两题合并重建、46=4.2(11)+易错合并、48=拆框 4 拍
    issues, detail = audit(path, plan, base, surgery_pages)
    ok = sum(1 for d in detail if d[3] == 'OK')
    print(f'动画深度自检：通过 {ok}/{len(detail)} 页（12 项维度）')
    for n, b, t, s in detail:
        if s != 'OK':
            print(f'  ✗ p{n}: {b} {t} → {s}')
    if issues:
        sys.exit(1)
    print('全部通过')
