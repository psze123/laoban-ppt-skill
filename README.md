# laoban-ppt-skill

临床与学术 PPT 制作、去 AI 化润色、自动化审计与口语化演讲稿生成 Skill（默认支持 Antigravity × Codex 协同）。

## 核心特性

- **双档母版自适应**：`<15 min` 短汇报走纯白极致减法（`THEME_WHITE`）；`≥15 min` 专题讲座默认启用传统医学大会双色母版（`THEME_CONFERENCE_CLASSIC`：深海蓝 `#162D4C` + 暗绛红 `#8B2635`、极简细线提纲、左蓝右白章节过渡扉页、实色白字表头三线表）。
- **一/二代 AI 味零容忍**：屏蔽圆角卡片/阴影/Emoji/咨询黑话，以及 Bento 路线图、提纲 `(P3–P6)`、`①②③` 徽章、KPI 数字牌、Markdown 左竖条提示条和网页步骤条。
- **期刊原图优先 + 一键 OA 抓图 + 正文句内重点加粗**：内置 `scripts/fetch_oa_figures.py`（**NCBI E-utilities → OpenAlex → Europe PMC 三级容灾检索** + NCBI 官方 AWS 开放数据桶直拉校验 `%PDF-` 全文与期刊原版高清插图、JATS 原图注和缩略图网格）；正文页含图占比硬指标 `≥40%–55%`；严禁代码手绘医学解剖简笔画；正文支持 `**重点**` 主色加深与 `!!警示!!` 暗绛红加粗；页脚支持微软雅黑加粗（`yahei_bold=True`）自动单行缩字。
- **独立双端质检**：`check_de_ai.py`（双字体 XML、东亚标点禁则、图文引文一致性、顶栏字号下限、长正文零加粗提示、视觉配图覆盖率 `[LOW-VISUAL]` 告警）+ `render_and_audit.py`（PowerPoint COM 安全导出与文本溢出检测）。

## 运行依赖

```bash
# Windows（含 PowerPoint COM 自动验收）
pip install python-pptx lxml pillow pymupdf pywin32

# macOS / Linux（配合 LibreOffice 导出预览）
pip install python-pptx lxml pillow pymupdf
```

## 多机同步方式

### 日常拉取最新版
```bash
cd ~/.agents/skills/laoban-ppt-skill
git pull
```

### 新电脑首次安装
**Windows (PowerShell)：**
```powershell
git clone https://github.com/psze123/laoban-ppt-skill.git "$env:USERPROFILE\.agents\skills\laoban-ppt-skill"
New-Item -ItemType Junction -Path "$env:USERPROFILE\.codex\skills\laoban-ppt-skill" -Target "$env:USERPROFILE\.agents\skills\laoban-ppt-skill"
New-Item -ItemType Junction -Path "$env:USERPROFILE\.claude\skills\laoban-ppt-skill" -Target "$env:USERPROFILE\.agents\skills\laoban-ppt-skill"
```

**macOS (zsh/bash)：**
```bash
mkdir -p ~/.agents/skills ~/.codex/skills ~/.claude/skills
git clone https://github.com/psze123/laoban-ppt-skill.git ~/.agents/skills/laoban-ppt-skill
ln -s ~/.agents/skills/laoban-ppt-skill ~/.codex/skills/laoban-ppt-skill
ln -s ~/.agents/skills/laoban-ppt-skill ~/.claude/skills/laoban-ppt-skill
```
