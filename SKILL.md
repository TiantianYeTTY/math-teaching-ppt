---
name: math-teaching-ppt
description: 初中数学教学 PPT 全自动生成：输入一份考点梳理 Word 稿（.docx），产出逐字镜像内容、原生可编辑 OMML 公式、逐拍点击动画、版式合规的教学 PPT（.pptx）。触发词：教学PPT、Word转PPT、数学课件、根据word做ppt、期中/期末复习课件、teaching ppt。
---

# math-teaching-ppt —— 从 Word 考点梳理稿生成教学 PPT

## 目标与产出

输入：一份初中数学考点梳理 Word 稿（结构：标题层级 H1/H2/H4、典型原题、答案行、解析段、表格、题图、图注）。
产出：16:9 教学 PPT——内容与 Word **逐字一致**、477 级公式全部原生可编辑 OMML、每页 fade 过渡 + 逐拍点击渐显动画、每页页脚署名、字号/色板/字体统一、无遮挡无大面积空白。

## 硬规则速查（违反任意一条即返工；详细判定与实现见 references/format-rules.md）

1. **逐字镜像**：Word 每个非空段（含纯公式段、纯图片段、表格单元格）必须出现在 PPT 且文本逐字一致。校验：`validate.py` D 项覆盖率 100%。
2. **公式 = 原生 OMML**：从 Word 原样提取，以 `mc:AlternateContent > mc:Choice(Requires=a14, xmlns:a14 声明在本元素) + mc:Fallback` 嵌入。校验：validate E 项公式数一致 + 每个 Choice 带 xmlns:a14。
3. **原子组不拆 + 能合尽合（2026-12-05 用户定稿）**：板块/整道题（题干+选项+图+答案+解析+易错点）/变式题是不可拆组，组放不下整组移下一页；仅当组超过一整页时在"题目|解析"边界拆。**"题干页+答案/表格续页"形态在容量允许时必须合并为一页**（用户："分页太保守、能合尽合"）——自动靠 repack_uniform 统一档贪心 + CONTENT_H=5.75，用户点名靠 `MANUAL_PAGES` merge_next（est≤7.45 放行带 / force+渲染实测，见 pipeline.md §5b）。**选择题专项：一道选择题的目标形态是一页 PPT**（题干+选项+答案+选项拆解表+策略同页）——est 对"题干+拆解表"页系统性虚高 0.7~0.9in，勿用 est 拒绝合并；决策树见 pipeline.md §6b-9（EA-77）。校验：`check_plan.py` 覆盖 100% 无重复 + 目检。
4. **无遮挡 + 段间距均匀**：行高三层估算——纯文本与线性小公式同 1.72 倍（真机不撑行）、行内分式 2.11 倍、显示公式段 3.3；**严禁一刀切加大余量**（会全片稀疏、图题分离）。est 的段尾/表格行缓冲/块间口径逐项对齐 build 推进（间距不均=est 虚高漂移）。长段列表页与人工调页后段间距不均时整页合框（merged_box）根治。详见 format-rules.md UC/UC-2（EA-56~61）。
5. **动画逐拍**：每页 fade 250ms；题干（含选项/题图）第一拍，答案、解析逐段、拆解表、易错点各一拍。校验：validate B 项拍数=计划。
6. **格式统一**：微软雅黑单一字族；色板白名单（标题 1A237E/正文 1A2230/答案·引导词蓝 3E6FC9/警示红 D9534F/图注 5A6472/页脚灰 8A93A6）。**蓝色语义**仅限：答案行整行、粗体引导词（到冒号）、标题/变式标题行、板块行粗体段、封面标题——正文编号与括号说明必须黑色。交付前跑 run 级颜色审计（见 pipeline.md Phase 5）。
7. **每页页脚署名**：`PPT_FOOTER`（默认"Oli教室专用"）+ 页码/总页数，右下 10pt 灰。校验：validate C 项。
8. **图片**：按原图宽高比等比缩放（校验 ±1%），限高 2.2in 放大≤1.6 倍；**相邻两张题图左右并排**（imgpair，限宽 5.9in），不上下堆叠。
9. **同页多组空行**：同页不同题/组之间留 GROUP_GAP=0.42in 空行。
10. **交付前必须逐页截图目检** + 全部自动化校验 0 错误，二者缺一不可（错误档案 EA-2/EA-8 教训）。
11. **同题同页——题干与图不拆页（UG，用户 2026-10-23 定为硬规则）**：同一道大题（解答题）的**题干（含小问）和图片必须在同一张 PPT 上**，禁止图单独甩到下一页。放不下时优先序：①等比缩小题图（`IMG_MAX_H` 按文件名限高，取图片最大可保留值，参照 3.3(2) 图 0.8in 先例）；②降档（最低 0.78、用户知情）；③答案/解析移到下一页（题干页保留到图注为止，即题目|解析边界拆分）。实现模式：new_page（小节起始）+ new_page（答案锚点推答案下页）+ pull_prev（回收图注孤行）+ **move_blocks_to_prev（把下一页的图+图注块上提题干页，六年级 2026-12-05 新增 action）**。⚠️ 限高文件名以 rid2target 实测为准，改后重读 plan 日志；est 通过≠渲染不越底，validate 越界项与 LO 渲染越底项双查迭代（EA-46/47/50/73）。
12. **大标题/新章节/新段落新开页（UH）**："压轴二（几何探究型）——代表题：…""同型压轴真题演练："之类的大标题/新章节/新段落**必须新开一页 PPT 写，不要跟在前面内容的后边**；新页从后续内容吸收填实、不得独占空页（UA 的精细化）。
13. **字号全片统一（用户 2026-12-05 硬规则）**：所有页面正文字号必须一致（1.0 档 16pt）；1.0 档装不下 → 拆页，绝不降档（EA-66/67）。孤小标题（（N）引导块）必须跟内容同页，跟不下退到下一页（move_block_next，EA-72）。
14. **公式字号（EA-55）**：OMML 公式字号写 DrawingML a:rPr（PowerPoint 忽略 w:rPr），值=所在段落字号×1.125（MATH_SCALE）；颜色随段落（答案行内公式为蓝色）。
15. **表格（EA-70/71）**：字号 14pt 固定不随页档缩放；表头行任何列不得换行（列宽先扣表头整行宽×1.1+0.18）。
16. **跨页搬块必带三件套（EA-95~100，七年级定稿）**：从其他页搬 shape 到本页时，①搬入块重编 id（目标页 max 顶层 id+10 起段）+ 源页动画步骤同步映射 spid 并 append（cTn id 按目标页 max 偏移重编）；②块内 a:blip 的 r:embed 用 `dst.part.relate_to` 复制图片关系；③块几何改 Choice/Fallback 双分支全部 off/ext 同步。事后跑 `audit_animation.py` 全片语义级自检（EA-82：存在性判定会假绿）。
17. **重叠自查必须用微软雅黑度量模拟（EA-89~94，七年级定稿）**：LO 用 HiraginoSansGB 折行与 PowerPoint（微软雅黑）字宽不同——LO 截图对"折行型重叠"是盲区。交付前必跑 `python scripts/sim_overflow.py <pptx>`（模拟输出 0 重叠才算过），工具沉淀见 scripts/。行高真机锚点：纯文字行 0.30/单层分式 0.44/嵌套 0.65/PAD=0；表格块（graphicFrame）跳过。

## 手改版手术纪律（用户在 PowerPoint/WPS 手动修改后的协作流程 · EA-117~130）

用户手动修改并保存的 pptx 是**唯一基准**——任何情况下不得重建覆盖。全部手术遵循以下纪律（详细事故档案 references/error-archive.md 第十五节 EA-117~130）：

1. **修改前**：①`cp` 备份手改版（带时间戳）；②跑 `scripts/audit_ownership.py` 建立内容归属基线；③**提醒用户已保存**（未保存的编辑器手改不可恢复，EA-119）。
2. **修改方式**：①**只做用户指定或审计确认的最小修改**——检查=只读（EA-120），发现问题报告而非重建；②**文本/结构修改走 python-pptx 规范路径**（Presentation→修改→save，序列化器与管线 build 同源——裸 lxml 重写整页 XML 会产出 PowerPoint 判"内容有问题"的文件，触发"修复"弹窗=删除不可解析部分=内容静默丢失，EA-117/118）；③**几何微调走数字级手术**（只改 xfrm off/ext 数值，最小规范风险）。
3. **匹配铁律**：①文本匹配定位框（框文本前缀，graphicFrame 表格同法）；②**空文本框（图框/装饰条/分隔线）必须限定内容区 y∈(0.90,6.50) 且按 y/h 双条件定位**——页面上空文本框 ≥3 类，靠遍历顺序命中=灾难（EA-123 装饰条事故）；③graphicFrame 的 xfrm 是 `p:xfrm`（非 a:xfrm，EA-130）。
4. **双分支同步**：凡改几何/文本，Choice 与 Fallback 两个分支的 off/ext 全部同步（EA-100）。
5. **修改后**：①**内容零改动验证**（逐页段落文本快照 diff——只允许目标修改产生差异）；②**语义快照 diff**（几何+文本快照，确认"只改了该改的"）；③LO 渲染目检 + ④**请用户 PowerPoint 打开验证**（修复弹窗 = 立即回退，EA-118）。
6. **重 build 后**：必须重跑手改应用步骤（重 build 不含手改，EA-126）；审计报告"问题突然消失"与"突然出现"同样可疑。
7. **品牌参数**：PPT 页脚 =「Oli教室专用 · N/M」（用户明确要求，EA-128）；代码署名 = TiantianYe。

## 六阶段流程（命令均可直接执行；环境变量见 references/pipeline.md）

### Phase 0 建工程目录
中间产物一律进独立工程目录，不污染交付目录：
```
mkdir -p <工程目录>/scripts && cp <skill>/scripts/*.py <工程目录>/scripts/
```

### Phase 1 提取（Word → content.json）
```
python scripts/extract_docx.py <word稿路径>      # 输出 extract/content.json + extract/media/
python scripts/preview_content.py                # 生成 extract/preview.txt
```
**必读** `extract/preview.txt` 开头的样式映射与标题大纲：确认题干/答案/解析/图注/表格形态与本 skill 预期一致（典型原题加粗、答案行"答案："开头、H1/H2/H4 层级）。形态异常先改 extract 的样式识别，再进 Phase 2。

### Phase 2 分页计划
```
python scripts/plan_slides.py     # 产出 plan/slides.json + plan/plan_preview.txt
python scripts/check_plan.py      # 必须输出：dup blocks: []；覆盖率 100%
```
通读 plan_preview.txt 检查：每道题完整成组、超长组拆分点在"题目|解析"边界、表格拆页带表头。

### Phase 3 构建
```
python scripts/build_pptx.py      # 产出 out/<PPT_DECK_NAME>；交付字体默认微软雅黑
```

### Phase 4 自动化校验（全绿才可进入 Phase 5）
```
python scripts/validate.py        # 8 项硬校验必须 0 错误
```
另跑 **run 级颜色审计**（脚本见 references/pipeline.md §颜色审计）：输出全片蓝色 run 清单，逐条核对符合硬规则 6 的蓝色语义；正文编号/括号说明出现蓝色即为 bug。

### Phase 5 视觉验收（不可省略）
```
soffice --headless --convert-to pdf --outdir <dir> <pptx>   # 或 /Applications/LibreOffice.app/Contents/MacOS/soffice
python scripts/check_render.py <pdf>                        # 文本重叠/越底检测，必须 0 问题
```
然后 **90dpi 逐页出 PNG 截图并一页一页目检**（重点：颜色语义、图题同页、双图并排、组间空行、无遮挡、无大面积空白）。两点环境事实：
- 本机 LibreOffice 无微软雅黑：渲染交付文件时自动回退 Hiragino Sans GB（可正常目检布局/颜色/图题）。**勿把 msyh.ttc 装给 LO**（实测无效，EA-89），**勿用 `PPT_FONT="Hiragino Sans GB"` 重新构建验证版**——validate 字体白名单只认微软雅黑，会爆全片字体错误且度量漂移（七年级实测）。
- LO **只渲染公式 Fallback 线性文本**（如 `x^2`），截图中的线性文本是兜底非最终效果；真公式需 PowerPoint/WPS 查看。这决定了 bbox 检测对"真公式撑行遮挡"是盲区——防线是 Phase 4 前的分页估算余量（硬规则 4）+ 下述 5.5 折行模拟审计。**截图只用于布局/颜色目检；重叠判定以 5.5 为准**（LO 与 PowerPoint 字宽不同，折行型重叠对截图是盲区）。

### Phase 5.5 微软雅黑折行模拟审计（LO 截图的必配防线，见硬规则 17）
```bash
python scripts/sim_overflow.py <pptx>    # 模拟重叠块总数必须 0（表格块假警报除外）
```
原理与行高锚点见硬规则 17（EA-89~94）；修复模式（块 h = 模拟高+0.04 + 页内重排 + 超底页 gap 上限压 0.03 / LO 余量块再平衡）见 error-archive.md EA-109。⚠️ 修复→cp→重跑审计三步闭环，确认审计读的是修复后文件（EA-94）。

### Phase 5.7 交付前全片综合审计（audit_full.py，八年级沉淀 EA-129）
```bash
python scripts/audit_full.py    # 10 维度：装饰条/分隔线/页脚/标题/字号/间距/归属/覆盖率/重叠越底/动画
```
输出问题清单分级修复后**复跑清零**。注意：组间 0.42 = 设计规范（GROUP_GAP，硬规则 9），与真不均区分；用户手改页的框重叠 = 用户意图，豁免并汇报。

### Phase 6 交付
拷贝 pptx 到交付目录，`shasum` 双份核对一致；更新记忆日志。

**有跨页搬块/合并/拆页的交付，Phase 6 前追加动画自检**（EA-79~88、95~96）：
```bash
python scripts/audit_animation.py <pptx>   # 语义级 12 维度自检（拍丢失/常显/双 mainSeq/效果完整性）
```
另做 spid 悬空初筛（每页 timing 的 spTgt spid ∈ 顶层 shape id 集合）——⚠️ 存在性判定会假绿（EA-82），"通过"必须以语义级为准。自检范围**全片**（打印白名单=抽查残留，EA-96），页码映射每轮重算写进脚本注释；修复→cp→重跑审计闭环（EA-94）。

## 参数约定（build 与 validate 必须同口径）

| 环境变量 | 默认 | 说明 |
|---|---|---|
| `PPT_TITLE` | Word 文档标题块 | 封面大标题（40pt 蓝粗，无装饰条） |
| `PPT_FOOTER` | `Oli教室专用` | 每页右下页脚署名 |
| `PPT_DECK_NAME` | `teaching_ppt.pptx` | out/ 下默认输出文件名 |
| `PPT_FONT` | `微软雅黑` | 全片字族；渲染验证时临时换本机有的中文字体 |
| `PPT_OUT` | `out/<PPT_DECK_NAME>` | 输出路径 |
| `PPT_CALIB` | `1.0` | 分页高度全局校准系数（渲染反馈迭代用） |

## 协作约定

- **用户手改后的文件是唯一基准（覆盖前句）**：用户在 PowerPoint/WPS 手改保存后的 pptx，其手改内容优先于任何管线产物——后续修改一律在用户版本上做最小手术（见"手改版手术纪律"），**重建前必须征得用户同意**。用户手改后提醒保存（未保存的编辑器修改不可恢复，EA-119）。
- 定稿 pptx 只读：用户认可的成品是模板基准，任何情况下不得修改；改版式=改脚本常量后重建。
- 分页参数调整（字号/容量/档位）集中在 `plan_slides.py` 头部常量；改完必须全链重跑（plan→check→build→validate→render→目检）。⚠️ **plan_slides 是模块级执行脚本：build_pptx import 它的副作用=重跑分页并覆写 plan/slides.json**（EA-76）——读取 json 前确认配置未被改动；通用化（清项目配置）只在 skill 副本做，工程副本保留配置。
- 页级合并工具带（2026-12-05 定稿）：`merge_next`（est≤7.45 放行 / force 跳过守卫+渲染实测）、`move_blocks_to_prev`（图题同页）、`move_block_next`（孤标题）、`tag_page`（合框兜底）——详见 pipeline.md §5b/§6b。
- 版式/结构细节见 `references/design-spec.md`；管线细节与排查手册见 `references/pipeline.md`；所有历史错误与修复见 `references/error-archive.md`（新错误必须追加，保留用户反馈原话）。
- **审计工具（交付前/手改合并必跑）**：`scripts/audit_full.py`（全片 10 维度综合审计，EA-129）、`scripts/audit_ownership.py`（内容归属+页序单调性，EA-121/122）、`scripts/merge_sim.py`（合并可行性模拟，EA-105）。
- 参考样例：
  - `assets/九年级期中考点梳理教学课件_定稿参考.pptx`（77 页**定稿**，2026-10-23 用户在管线 v2.7 基础上手动修改后冻结，**只读禁改**）——同题同页缩图合并（UG）、大标题新开页（UH）、4.2 每小节新页+题干图同页（规则 11）、压轴一三并二等全部页级形态的样式基准；
  - `assets/九年级工程设计与结构记录.md`（版式常量/页面形态样本/分页引擎要点/op 新键 img_cap·absorb_pages·cont/版本史）；
  - `assets/九年级分页计划样例.txt`（77 页分页计划原样，含整题页/续页/拆表标记/题图对）。

  （原七年级三件套样例已由九年级定稿完全替换，七年级版本见 git 历史；68 页旧定稿三件套已于 2026-10-23 被 77 页新版取代。）
