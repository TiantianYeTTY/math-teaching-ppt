# 管线详解与排查手册

## 0. 依赖

- Python ≥3.11 + `python-pptx`、`lxml`、`pymupdf`、`Pillow`（venv 安装，勿污染全局）
- LibreOffice（`soffice`，渲染验收用；交付不依赖）
- 字体验收：见 SKILL.md Phase 5 环境事实

## 1. 数据流

```
Word(.docx)
  │ extract_docx.py <docx>
  ▼
extract/content.json  ←  按文档顺序的 blocks[]：para（runs: 文本/OMML XML/图片 rId）/ table
extract/media/        ←  图片原文件
  │ preview_content.py → extract/preview.txt（人工核对解析形态）
  │ plan_slides.py     → plan/slides.json（单元切分→拍分组→打包→再平衡）
  │ check_plan.py      → 覆盖率 100% + 无重复
  ▼
plan/slides.json
  │ build_pptx.py（python-pptx + lxml 手写 XML：公式/表格/timing/transition）
  ▼
out/<PPT_DECK_NAME>.pptx
  │ validate.py（8 项硬校验）+ 颜色审计（§3）
  │ soffice → pdf → check_render.py + 逐页 PNG 目检
  ▼
交付目录
```

## 2. content.json 关键字段

- `blocks[]`: `kind: para|table`；para 的 `runs[]`：`{"t","b"(粗体),"va"(上下标)}` / `{"math": "<m:oMath>...</m:oMath>", "disp"(显示公式)}` / `{"img":{"rid","cx","cy"(EMU 显示尺寸)}}` / `{"br":true}`
- `blocks[].style`: Word 段落样式 ID（"1"=H1、"2"=H2、"4"=H4、ImageCaption=图注…）
- `blocks[].num/numid`: 项目符号列表
- `rid2target`: rId → media 文件名；`img_info`: 文件 → 像素尺寸
- 排版语义分层（plan_slides）：`板块`开头=板块行、`变式`=变式标题行、`答案`开头=答案行、`易错`/`关键突破口`等粗体到冒号=引导词

## 3. run 级颜色审计（交付前必跑）

```bash
PPT_DECK_NAME=<交付文件名> python scripts/color_audit.py > out/color_audit.txt
```

脚本 `scripts/color_audit.py`（zipfile+lxml，无第三方依赖）：解包 pptx，逐 slide 逐 a:p 逐 a:r
扫描 rPr/solidFill/srgbClr，输出所有 3E6FC9（蓝）与 D9534F（红）run 的 (页码, 段落文本, run 文本)。
人工核对语义白名单：
- 合法蓝：答案行整行 / 粗体引导词(≤24字到冒号) / 标题行粗体run / 板块行粗体段 / 变式标题行 / 封面标题（含副题）
- 违规：正文编号、括号说明、任何非粗体正文出现蓝色
- 红：只允许出现在"易错点/易错位置"类标签

## 4. 环境变量速查

见 SKILL.md「参数约定」。**build 与 validate 必须同口径**（PPT_TITLE/PPT_FOOTER/PPT_DECK_NAME 三处联动），否则校验误报。

## 5. 常见症状 → 排查

| 症状 | 首查 | 关联错误 |
|---|---|---|
| PowerPoint 打开公式全是 `x^2` 线性文本 | mc:Choice 是否带 `xmlns:a14`；全包 grep `ns0:` | EA-2, EA-3 |
| LO 渲染整页空白 | 是否存在裸 `a14:m`（未用 mc:AC 包裹） | EA-1 |
| 内容互相遮挡（仅 PowerPoint/腾讯文档可见） | 含分式/根号段落的行高档位；规划容量 | EA-21, EA-22 |
| 页面整体下坠溢出 | add_textbox 是否删了默认空 a:p | EA-30 |
| 某板块标题与内容分离 | 再平衡是否整组搬移 | EA-12 |
| 图和题目分离/孤图页 | 题干吸收规则、图片限高、多图不吸收 | EA-13 |
| 页数骤降/单页超载 | page_fit 是否真拟合（不是把档位当缩放传参） | EA-15 |
| validate 覆盖率缺失 | 纯公式/纯图片段是否入块；封面标题是否同源豁免 | EA-9, EA-34 |
| 计划页数异常多（稀疏） | 行高余量是否被一刀切 | EA-22 |
| 颜色"莫名其妙" | run 级颜色审计清单 | EA-23, EA-24 |
| 题图描述文字/图注公式丢失 | 是否"文字+公式+图"混合段未拆块；图注是否用 caption_runs | EA-38 |
| check_render 报"重叠"但截图目检干净 | 字体接缝伪影（同块同行被拆）；确认已含同块同行合并规则 | EA-42 |
| 公式全片按 18pt 渲染（XML 里明明写了别的字号） | 公式 run 是否用了 w:rPr——PowerPoint 只认 a:rPr | EA-55 |
| 同组各页字号大大小小 | emit 层是否逐页 fit_scale 覆盖了 repack 统一档；_uniform 是否保档 | EA-58 |
| 段间距两两不一样（怎么调 est 都不均） | 是否独立文本框模式——长段列表页应整页合框 merged_box | EA-59/60 |
| 个别页字号仍偏小 | 四条降档路径逐一排查（repack/chunk/pack/absorb 是否残留 MIN_SC 口径） | EA-67 |
| json 页数与交付版对不上、页号内容错位 | plan_slides 被 import 重跑覆写 json（配置被清？）；三方对账页数 | EA-76 |
| 合并页底部内容被裁切 | 合并 est 是否超 7.45 物理线；force 合并后是否渲染实测 ≤7.49 | EA-68 |
| 表格某列表头文字换行 | table_col_widths 是否先扣表头整行宽最小值 | EA-71 |
| 小标题孤零零在页尾/页首 | 小节引导块是否与内容同页（move_block_next / new_page 吸收） | EA-72/49 |
| 选择题被拆成"题干页+表格续页"两页（拆分太散） | est 对表格页虚高 0.7~0.9in——merge_next+compact（est>7.45 时 force+渲染实测） | EA-77 |
| 合并页段间大空白（题干与选项/答案与表格间） | est 段高虚高变可见空白——查三层行高口径；用户手排模板=框体贴合（顶距 0~0.06in） | EA-78 |
| 手改过的 pptx LO 渲染大面积空白/公式消失 | PowerPoint 重存剥离 Fallback+cy=0 自适应框——LO 渲染手改版不可信，手术验证用 python-pptx 结构检查+文本逐字比对 | EA-53/78 |
| PowerPoint 里重叠但 LO 截图/ check_render 全净 | 折行型重叠（LO 与 PPT 字宽不同）——跑 `sim_overflow.py` 折行模拟，0 重叠才算过 | EA-89~94 |
| 合并可行性拿不准（est 说不行用户说可以） | est 只是初筛——用微软雅黑模拟口径算内容总高裁决；模拟可行即合并（EA-77），模拟也放不下才物理不可行如实告知（EA-105） | EA-77/105 |
| XML 手术后 python-pptx 打开报 "Namespace prefix a14 not defined" | 搬入片段的裸 a14:m 依赖源页根声明——给目标页根 <p:sld> 注入 xmlns:a14 声明 | EA-2/手术 |
| XML 手术后页码/内容错位 | 手改版文件名与视觉序可能不一致——先读 presentation.xml sldIdLst 建立视觉页→文件映射再操作 | 手术 |

## 5b. 手工页级 override 与图高限额（用户点名"某两页并一页/某图挪页/大标题起新页"时用）

自动分页无法满足用户点名的个别页布局时，用脚本内配置做**页级手术**，其余页保持自动结果：

- `IMG_MAX_H`（plan_slides.py 头部，硬规则 UG）：`{"<media 文件名>": <限高 in>}`——
  est 与 build 同走 img_display_size，等比缩小口径一致；空 = 全部走默认限高 2.2in。
  ⚠️ 文件名以 extract/content.json 的 `rid2target` 实测为准，勿按清单顺序猜（EA-46）。
- `MANUAL_PAGES`（plan_slides.py 头部，九年级 v2 扩展为四动作；在 post_balance 之后执行，结果为最终态）：
  - `merge_next`：anchor 所在页与下一页（同 H1）合一页，组列表拼接（保留组间距）；
  - `pull_prev`：anchor 单元移到前一页末尾（同 gtitle 并入末组，否则新开组）；
  - `pull_text`：figure_entry 拆文——仅文字上移、图（含图注字段）留原页（用于"②题目并上一页"类需求）；
  - `new_page`：anchor 单元另起新页（硬规则 UH 实现），随后从下一页前部吸收组填实；
    `absorb_any: True` 跳过 gtitle 同组限制（节标记后接异组条目时用）；吸收环拟合下限用 op 自带 `scale` 而非 MIN_SC；
    `absorb_pages: N` 限制最多吸收几页（防吸完目标页后继续吞下一节同 gtitle 标题组，EA-54）；
    `cont` 覆盖新页的（续）标记（缺省 0=无（续）；续解析类新页传 1）。
  - `merge_next` / `new_page` / `pull_prev` 均支持 `cont` 覆盖。
  - `pull_prev` 支持 **`img_cap`**（单元级图限高，est 的 img_unit_h 与 build 的 image 分支同口径）——
    手工挪图要缩图时**必须用它**，勿把键加进 IMG_MAX_H（那是全局打包参数，会偏移后续自动布局、
    令全部既有锚点错位，EA-54）。
  - **`move_blocks_to_prev`（六年级 2026-12-05 新增，UG 图题同页）**：把下一页的指定块单元
    （图+图注）上提到锚点页尾——`{"anchor_block": X, "action": "move_blocks_to_prev", "blocks": [a, b]}`；
    块号按 content.json 语义实查，精确匹配整单元。图上提后页高超物理高时配 IMG_MAX_H 限高（EA-73）。
  - **`move_block_next`（孤小标题）**：锚点块单元整体下移到下一页首与内容同页——
    （N）小节引导块必须跟内容，跟不下退到下一页（EA-72）。
  - **`tag_page`（页级标记注入）**：`{"anchor_block": X, "action": "tag_page", "merged_box": true}`——
    人工调页改动页内块构成后段间距不均时，整页合框由 PowerPoint 原生 spcAft 统一（EA-60）。
  - **`compact`（页级紧凑段距）**：merge_next 可带 `compact: true`——spcAft 6→1pt、块间 0.06→0.02、
    GAP 0.12→0.04、组间 0.42→0.20、footer 下移 7.28 避让，**字号不变**。合并页 est≤7.45 放行；
    `force: true` 跳过 est 守卫（用户明确点名"肯定可以合并"且 est 对表格页虚高可达 0.9in 时），
    **合并后必须渲染 bbox 实测内容底 ≤7.49 把关**（EA-68/十二轮实测：est 8.15 的对真实底 7.47）。
  - `scale` 缺省自动下探至 0.82，可显式指定档位；**2026-12-05 起页面正文字号全片统一 1.0 档，
    降档仅剩"单元自身任何档都超页"的拆流兜底**（EA-67：字号统一必须排查 repack/chunk/pack/absorb
    四条降档路径全链 1.0 口径）。
- `MANUAL_MERGE_TAIL`（八年级新增）：按组标题把组尾两页合并（在 chunk_group 内生效）。
- **通用纪律**：
  - 改完必须全链重跑（plan→check→build→validate→render→目检），并 diff 新旧 slides.json
    确认**只有点名页变化、其余页逐块一致**（用块签名+SequenceMatcher 比对）；
  - **合并可行性三重裁决**：估算器网格搜索（scale × 图高）找图片最大可保留值 → validate
    0 错误（形状越界即否决）→ check_render 渲染实测；估算器不放行时勿强行硬塞；
  - ⚠️ 限额/限高会改变自动打包布局：手工 op 可能被自动合并**抢先实现**（此时删掉冗余 op）
    或锚点错位（EA-47），每次改参后必须重跑并读 plan 日志核对每个 op 的落点；
  - 限高使大 stem 不再超页时会熔回单单元（拍数减少是良性——题干+图同拍更符合动画规则），
    内容完整性以 check_plan 覆盖率 100% 为准。
- **⛔ 工作流决定（用户 2026-10-23 定）：一切 PPT 修改统一走管线重建（上述配置化机制），不做交付文件的 XML 精修**。
  依据：跨页结构操作的精修在 OMML 重页面会引发渲染幻影（EA-51）；配置已含用户全部点名修改，重建=确定性复现、无覆盖风险；
  结构类修改精修的调试轮次反超 token 收益。执行纪律：重建前备份交付文件；若用户可能在 PowerPoint 手工改过内容，先说明并 diff 合并；
  纯文本类微调确需精修时仅限 EA-51 例外条款且必须 LO 渲染目检防幻影。

## 6b. 分页策略定稿（2026-12-05 六年级 12 轮会话沉淀；新工程默认执行）

1. **字号统一第一**：全片正文 1.0 档 16pt，装不下拆页、绝不降档（EA-66/67）。
   字号统一靠**档位选择逻辑**实现（全链 1.0 口径），绝不靠扩容 CONTENT_H 强塞（EA-66）。
2. **容量与安全线**：规划容量 CONTENT_H=5.75in；合并放宽线 est≤7.45（用户授权"阈值加 1.04in"）；
   物理底边 7.49in（validate/check_render 同口径）——超 7.45 的合并必须 force+渲染实测，>7.49 裁切即回退。
3. **能合尽合**：repack_uniform 组内统一档贪心（1.0 档先行，成功即定档）+ emit 层 _uniform 保档；
   "题干页+答案/表格续页"形态容量允许时自动合并。用户点名的对用 MANUAL_PAGES（上述工具带）。
4. **est 口径纪律**：est 与 build 推进必须同口径（段尾/表格行缓冲/块间/tab 计宽逐项对齐），
   est 系数以渲染 bbox 实测裁决；est 对表格页虚高可达 0.9in——用户点名合并勿拿 est 拒绝，
   force+实测说话。
5. **页级标记透传三查**：新增页级字段（merged_box/compact/tight/_uniform）必须在
   final_slides 白名单重建、post_balance、manual_overrides 三处逐点 grep 验证（EA-63）；
   索引敏感操作（锚点定位）前先做会改变索引的过滤（EA-64）。
6. **含图组禁合框**：block_only 判定与输出标记同源同口径（has_img 排除），
   build 合框加 img 防御回退（EA-65）。
7. **物理正确优先**：机制复杂度失控（多语义互相矛盾）时果断回退简单方案（EA-62）；
   est 通过≠渲染不越底，validate pic/形状越界项 + check_render bbox + 逐页目检三重把关。
8. **模块级副作用**：plan_slides import 即重跑分页写 json（EA-76）——读 json 前确认配置未动；
   通用化只在 skill 副本做。
9. **选择题专项（EA-77，"之前做的很差、拆分太散"的根治）**：一道选择题（题干+选项+答案+
   选项拆解表+解题策略）的目标形态是**一页 PPT**。est 对这类页系统性虚高 0.7~0.9in
   （表格全分式行级系数+段尾累计+行高口径叠加），自动分页会全部判超容量拆成两页——
   决策树：自动 repack → est≤7.45 直接 merge_next+compact → est>7.45 且用户点名则
   force+渲染实测（≤7.49 保留）→ 超物理底才拆回。六年级终版 2.3~2.10 八道全部单页，
   实测合并页内容底 7.47in 全过。
   **段间距排版模板（EA-78，用户手改实测）**：题干框底→选项框顶距 -0.09~+0.02in（贴合）、
   选项底→答案 0.02~0.06in、答案→[拆解表 2.5~3in]→解题策略置页底（y≈6.0~7.5）。
   合并页若段间出现大空白，根因是 est 段高虚高（EA-59 行高口径）——查行高而非加 gap；
   用户手改页的"框体贴合"（cy=0/小值 auto-fit + 绝对 y）是 PowerPoint 原生形态，
   手术/合并手改页时**保留其框几何原样**，勿按管线 est 重排。
10. **真机口径裁决（七年级 2026-12-05 定稿）**：est 只是初筛——合并可行性与重叠修复的
    裁决一律用**微软雅黑度量模拟**（`sim_overflow.py`，EA-89~94）或渲染实测：
    est 拒绝但模拟可行 → 合并（EA-77）；模拟也放不下 → 物理不可行如实告知（EA-105）；
    LO 截图仅用于布局/颜色目检，重叠判定以模拟为准（LO 字宽 ≠ PPT 字宽）。

## 6. 验收清单（逐项打勾，缺一不交付）

- [ ] check_plan：`dup blocks: []`、覆盖率 100%
- [ ] validate：`errors: 0, warns: 0`（8 项：过渡/时序/页脚/覆盖/公式数/图片比例/字体/色板/越界）
- [ ] 公式 Choice 全部带 xmlns:a14；全包无 `ns0:`
- [ ] 颜色审计：蓝色清单逐条符合语义白名单
- [ ] check_render：`全部干净（无重叠/无越底）`
- [ ] 90dpi 逐页截图逐一目检：颜色语义 / 图题同页 / 双图并排 / 组间空行 / 无遮挡 / 无大面积空白 / 页脚署名
- [ ] shasum 交付副本与 out/ 一致
