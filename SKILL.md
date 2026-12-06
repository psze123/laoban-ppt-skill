---
name: laoban-ppt-skill
description: >-
  End-to-end clinical and academic PPT creation, de-AI refactoring, visual
  polishing, automated QA, and spoken Word script workflow. Trigger whenever the
  user invokes laoban-ppt-skill or asks to make, design, build, polish, restyle,
  or audit an academic/medical PPT from literature PDFs, notes, or an existing
  .pptx file. Defaults to Antigravity (orchestration/audit/polish) + Codex
  (research/generation) collaboration and adapts slide count and master layout
  to presentation duration.
---

# laoban-ppt-skill — 临床与学术 PPT 制作、去 AI 化润色与终审闭环

本 Skill 固化了一套可直接上学术会议与科室汇报的**零 AI 卡片化、强临床叙事、全循证可溯源** PPT 生产流水线，并**默认启用 Antigravity + Codex 协同分工**。用户只需直接调用 `laoban-ppt-skill` 并说明主题/素材（例如“用 `laoban-ppt-skill` 做个 PPT”），无需每次重复说明协同规则或写死页数。

---

## 一、 角色分工（默认启用 Antigravity × Codex 协同协议）

1. **当你作为主控 Agent（Antigravity）时**：
   - **默认联合 Codex**：只要当前环境 `orchestrator_capabilities` 中存在可用的 `codex`（且用户未显式要求“不用 Codex / 单模型完成”），**自动启用**下方协同分工；若当前运行环境无 `codex` 可调用，则告知用户并无缝切换为单 Agent 模式按同一套流水线闭环完成。
   - **前置规划与多源素材补充**：盘点本地素材、按汇报时长/内容体量制定动态页数、故事线与逐页蓝图；**参考资料与配图不局限于本地文件夹或 Codex 查到的原文**——当关键经典文献、解剖示意图、分型图或临床影像有缺口时，Antigravity 自身也应主动联网检索开放获取（OA）文献与高清原图，一并纳入素材清单交付制作或在终审阶段直接补入。
   - **委派 Codex 执行检索与制作**：首次委派前调用 `orchestrator_capabilities` 确认 `codex` 可用模型（若用户指定模型与思考深度则严格按指定传参，不可私自降级/换模型），通过 `delegate_task` 把完整规范、精确素材映射（含本地素材与 Antigravity 补充素材）及自检要求交给 Codex 执行**文献深入检索核实 + OA 原图提取 + Python 生成 `.pptx` + PowerPoint 导出预览**。
   - **独立审计与终审修改**：Codex 完成后，主控必须**亲自运行独立审计脚本**（[check_de_ai.py](./scripts/check_de_ai.py)）并**肉眼逐页查看导出 PNG**。发现轻微排版/标点/配色/加粗/引文/措辞问题，或发现某页缺关键图件/补充证据时，**主控直接补查素材、修改脚本并重新编译验证**（不重开 delegate）；仅大规模重构或大篇幅增页时再新建 `delegate_task`。
2. **当你作为执行 Agent（Codex）被委派时**：
   - 专注做好**文献核查、精确卷期页码与循证数据提取、OA 期刊高清原图提取、可编辑 `.pptx` 生成与本机 PowerPoint COM 导出自检**；严禁二次派生子代理。

---

## 二、 默认偏好铁律（除非用户显式覆盖）

| 维度 | 默认配置 | 参考细则 |
| :--- | :--- | :--- |
| **协同模式** | **默认 Antigravity（统筹/终审/精修）× Codex（检索/编码生成）** | 环境无 Codex 或用户显式关闭时单 Agent 闭环 |
| **页数与母版档位** | **按汇报时长动态定页与选母版**（经验节奏 `1–1.5 分钟/正文页`）：<br>• **短汇报（<15 min，约 6–15 页）**：纯白极致减法（`THEME_WHITE`，无提纲、无扉页、无眉题）；<br>• **中长专题讲座（≥15 min，约 16–38 页）**：**传统医学大会母版**（`THEME_CONFERENCE_CLASSIC`：1 页极简细线`汇报提纲` + 左深蓝右白章节扉页 + 右上角单列当前章节 `13–14 pt` + 深海蓝实色白字表头三线表 + 深海蓝/暗绛红双色页眉线） | [visual-de-ai-spec.md](./references/visual-de-ai-spec.md) |
| **有自定义模板** | 提取母版底图，对复杂/深色底做中央阅读区柔化降噪并锁入 `<p:bg>`；默认 **方案 A（纯白冷银 `#FFFFFF`/`#DCE4EE` + 柔玫瑰警示 `#F2A7AD` + 透明三线表）** | [visual-de-ai-spec.md](./references/visual-de-ai-spec.md) |
| **页眉与页码** | **全档位默认不生成右下角页码**（避免与底部文献页脚冲突）；短汇报（<15 min）同时不生成左上角小眉题（Kicker）；专题讲座（≥15 min）仅在右上角单列当前章节名（`13–14 pt`） | [visual-de-ai-spec.md](./references/visual-de-ai-spec.md) |
| **封面与末页** | 封面居中大号主标题（专题讲座可附极简副标题或章节导览，严禁占位符与花哨卡片）；末页标题 `核心要点`，3 条结论垂直居中（无底部文献墙、无客套致谢） | [visual-de-ai-spec.md](./references/visual-de-ai-spec.md) |
| **正文重点加粗** | **默认必选**：每条 ≥15 字正文要点须用 `**核心词/临界值/关键结论**` 标出 **1–2 处句内锚点**（白底自动加深为主色，单句加粗 ≤35%，严禁“四字标签+冒号”AI 排比）；并发症/警示阈值可用 `!!警示!!` 暗绛红加粗 | [clinical-copywriting.md](./references/clinical-copywriting.md) |
| **图件与配图覆盖率** | **期刊原图优先 + 配图占比硬指标**：医学/临床专题正文页**含真实原图/影像占比默认 ≥ 40%–55%**（解剖、影像、分型、手术入路/镜下操作、典型病例、森林图页**必须配图**）；严禁用 `matplotlib` 手写解剖简笔画；2–4 组数据对比柱状图转原生实色表头表格；严禁在无图时悄悄退化成“全文字+全表格” | [visual-de-ai-spec.md](./references/visual-de-ai-spec.md) |
| **参考文献页脚** | **GB/T 7714-2015** 或按需切换国际会议短引；支持**微软雅黑加粗**（`yahei_bold=True`，大屏投影更清晰）与宽度自适应缩字（`6.2–8.5 pt`），严格单行不折行，且页内引用作者与页脚 100% 一致 | [citation-styles.md](./references/citation-styles.md) |
| **术语与缩写** | **正文、表格、流程图与图表尽量使用中文全称**，减少晦涩英文缩写（保留 MRI、CT、X 线、P 值、国际公认量表/分型名） | [clinical-copywriting.md](./references/clinical-copywriting.md) |
| **讲者备注与演讲稿** | 每页备注纯自然口语化讲稿（含过渡语与配时，严禁工程元数据）；定稿可按 `220–230 字/分钟` 生成配套人味 Word 演讲稿 | [clinical-copywriting.md](./references/clinical-copywriting.md) |

---

## 三、 标准 7 步执行流水线

### Step 1｜素材体检、OA 临床图源检索与模板解析
- **多 PDF 文献制稿**：运行 [inventory_pdfs.py](./scripts/inventory_pdfs.py) 扫描目标文件夹，自动完成：
  1. MD5 去重与相似标题排查（揪出下错/重复副本）；
  2. 识别疑似无关文件并提醒用户剔除；
  3. 提取精准作者、期刊、年、卷(期)、页码/DOI 与高清插图（`>= 200 px`）页码及 `xref` 映射。
- **开放获取（OA）医学临床图源补齐 SOP（双模型与单模型均强制执行）**：
  - 动工写 PPT 前必须先列出**逐页视觉资产清单**（标明哪些页用本地 PDF 原图、哪些页需要补充 OA 论文图），确保临床专题正文页**含图占比 ≥ 40%–55%**；除非用户明确说明“某页留白放自己病例图”，否则**既不留大面积空白框，也不退化成全文字/全表格课件**；
  - 缺解剖图、体表入路划线、尸体安全区、负重位 X 线、MRI、关节镜照片或森林图时，**直接运行内置脚本 [fetch_oa_figures.py](./scripts/fetch_oa_figures.py)** 一键经 **NCBI E-utilities → OpenAlex → Europe PMC 三级自动容灾检索** OA 文献，直接从 NCBI 官方 AWS 开放数据桶（`pmc-oa-opendata`）下载校验 `%PDF-` 全文并批量导出期刊原版高清插图与 `figures_contact_sheet.jpg` 缩略图供挑选（例如：`python scripts/fetch_oa_figures.py "chronic ankle instability arthroscopic repair" --out-dir _ppt_build/oa_sources --limit 4`）；
  - 优先采用 *Arthroscopy Techniques*、*Orthop J Sports Med*、*J Orthop Surg Res*、*KSSTA* OA、*Br Med Bull* 等期刊高质量原图，归档至文献原文文件夹并自动绑定页脚引文；
  - **断网/沙箱兜底铁律**：若终端环境无公网导致 `fetch_oa_figures.py` 返回 `[NETWORK-BLOCKED]` 且本地无足够配图，**必须明确向用户说明本环境无法联网抓图并列出具体缺图清单**，严禁静默交付纯文字幻灯片。
- **用户提供 `.pptx` 背景模板**：运行 [inspect_template.py](./scripts/inspect_template.py) 提取母版底图与尺寸；若为星空/纹理等深色复杂背景，自动生成边缘保星辉、中央阅读区柔化降噪的 `bg_velvet.png`。

### Step 2｜故事线、母版档位与配色对齐
- 根据用户给出的**汇报时长**动态规划页数与母版档位：
  - `< 15 min`：走紧凑单流叙事（`THEME_WHITE`，无提纲、无章节扉页）；
  - `≥ 15 min`：按「痛点与流行病学 → 解剖与评估分型 → 核心术式与实操细节 → 翻修/伴随病变决策 → 循证结果与并发症 → 临床决策路径与核心要点」搭建清晰 4–6 章故事线，启用 `THEME_CONFERENCE_CLASSIC`（极简细线 `汇报提纲` + 左深蓝右白章节扉页 + 右上角单列当前章节）。
- 若用户想预先对比视觉风格：
  - 深色自定义模板套用 [palette_compare.html](./templates/palette_compare.html)；
  - 无模板纯白大会风套用 [conference_white_compare.html](./templates/conference_white_compare.html)，通过 `html_preview` + `html_render` 一键拍板。

### Step 3｜编码制作（严格遵守去 AI 化、重点加粗与工程红线）
生成脚本必须复用 [pptx_helpers.py](./scripts/pptx_helpers.py) 提供的底层组件，并严格遵守以下红线：
1. **数值与原图红线**：100% 锁定原始循证数据（样本量、均值±SD、P 值、统计功效等），绝不篡改；所有原文献医学影像与插图严格等比缩放、禁止二次裁切内部解剖标志。
2. **第一代 + 第二代 AI 味零容忍**：
   - 禁第一代：圆角信息卡片、弥散投影、彩色胶囊标签、Emoji、四字加粗冒号排比、画蛇添足型自解释图注；
   - 禁第二代：六格 Bento 路线图、提纲跨页标注 `(P3–P6)` / `第3-6页`、`①②③` 圆圈徽章、左侧巨型 KPI 数字牌（`| 32.2%`）、底部带左竖条底纹的 Markdown 提示条（`| 临床提示：`）、每页顶部 5–6 格网页步骤条。
3. **正文重点加粗规范**：
   - 凡 ≥15 字正文要点，必须用 `**核心词/临界值/关键结论**` 标出 1–2 处句内锚点（配合 `add_textbox` 默认主色加深），并发症/红线警示可用 `!!...!!` 暗绛红加粗。
4. **严禁代码手绘解剖简笔画**：
   - 禁止用 `matplotlib` 拼多边形画解剖结构、手术入路或骨道示意图；2–4 组小数据柱状图一律改用 `add_three_line_table(..., solid_header=True)` 原生实色表头表格；`matplotlib` 仅保留给无原图的高维统计图（300 dpi、`transparent=True`、中文全称）。
5. **底层排版铁律**：
   - 所有非空 `run` 必须双写 `a:latin` + `a:ea="Microsoft YaHei"`；
   - 所有段落启用东亚标点避头尾禁则（`eaLnBrk="1"`, `latinLnBrk="0"`）；
   - 背景锁入 `<p:bg><p:bgPr>`；表格、时间轴、流程图全部原生可编辑；
   - 使用 `safe_save_pptx()` 保存并接收其**实际落盘路径**传给后续审计步骤（防文件被占用时错审旧版）。

### Step 4｜安全导出与自动化审计
- 运行 [render_and_audit.py](./scripts/render_and_audit.py)（传入 `safe_save_pptx` 返回的实际路径）：
  - 严禁 `taskkill` 强杀用户正在使用的 PowerPoint 窗口；
  - 导出全部页面为 `1920×1080` PNG + 6 合 1 预览网格 `preview_grid_*.jpg`；
  - 实测 PowerPoint `BoundHeight` 确保全套文本框与表格单元格 `TEXT_HEIGHT_FLAGS == []`，页脚单行不折行、不超边。
- 运行 [check_de_ai.py](./scripts/check_de_ai.py)（建议 `--strict-cjk-brk`）：
  - 断言敏感 AI 词、工程日志词、提纲页码范围 `(P3–P6)` 与圆圈数字 `①②③` **0 命中**；
  - 校验全部非空 `run` 双字体 XML 100% 合规、背景类型合规、图片无非等比拉伸；
  - 核查顶栏字号下限（`>= 12 pt`）、图文引文一致性（页内 `Author 等，图 X` 是否全部落入底部页脚）、长正文零加粗 `[EMPHASIS]` 提示，以及视觉配图覆盖率 `[LOW-VISUAL]` 告警（正文 ≥ 8 页时含图占比 `< 35%` 或连续 ≥ 4 页无图无表即预警补图）。

### Step 5｜Antigravity 逐页肉眼视觉终审与直接精修
- 必须用 `read_file` 亲自查看全部 `preview_grid_*.jpg` 以及表格、多图、流程图、封面、提纲与章节扉页等重点单页 PNG；
- 重点专查脚本无法捕获的问题：**行首标点/孤字折行、图注基线高低不齐、表格底行压线、正文是否缺乏视觉重点锚点、页脚加粗后是否贴近右边距、图内残留生僻缩写、多余空白或拥挤**；
- 发现轻微瑕疵由主控直接微调代码并重新渲染验证，直到全套零瑕疵后交付用户审阅。

### Step 6｜已有 PPT 润色模式（Polish / De-AI）
当用户提供已有 `.pptx`（或附带修改规范 `.md`）要求润色时：
1. 先将原文件备份至 `_ppt_build\`；
2. 优先修改原构建脚本重新编译，无脚本时用 `python-pptx` + `lxml` 原地无损更新；
3. 按 [visual-de-ai-spec.md](./references/visual-de-ai-spec.md) 与 [clinical-copywriting.md](./references/clinical-copywriting.md) 逐项去一/二代 AI 味、替换土味手绘图、补正文重点加粗、修双字体 XML、启用标点禁则、去缩写、洗掉 AI 腔与工程备注；
4. 走完 Step 4 与 Step 5 全部验收闭环后交付。

### Step 7｜人味 Word 演讲稿生成与定稿清理（收尾交付）
当用户确认终版定稿或需要配套讲稿时：
1. **口语化 Word 演讲稿（`.docx`）**：
   - 严格按终版逐页页码与配时编写，默认按真实学术讲座语速 **`220–230 字/分钟`**（基准 `225 字/分钟`）控制总字数（如 30 分钟 ≈ `6,500–6,900` 字），自动统计字数防止讲稿严重超时；
   - 保留临床一线医师的自然口吻、页间承上启下过渡句与术中避坑提醒，杜绝“下面我们来看到第 X 页”等僵硬套话与 AI 词；文末附 3–5 条评委/同道高频 Q&A 实操应答。
2. **定稿交付目录清理**：
   - 按用户指令清理 `_ppt_build/`、预览图、临时脚本与草稿 `.md`，最终交付目录保持干净整洁（通常仅留：终版 `.pptx`、配套演讲稿 `.docx` 与归档的 `文献原文PDF/` 文件夹）。
