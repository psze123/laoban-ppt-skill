# 参考文献格式规范（citation-styles）

在 `laoban-ppt-skill` 中，**默认采用 GB/T 7714-2015 规范格式**；若用户明确指定国际会议（如 AAOS、ISAKOS、AANA）或紧凑专题风格，可切换为单行短引格式。

---

## 一、 默认格式：GB/T 7714-2015（单行页脚 / 期刊标准）

### 1. 英文期刊文献标准格式
```text
SURNAME1 I M, SURNAME2 J K, SURNAME3 L, et al. Article title[J]. Journal Title, Year, Vol(Issue): StartPage-EndPage.
```
- **幻灯片页脚精简版（单行放不下完整题名时允许省略题名，保留完整著录要素）**：
  ```text
  GUPTA A, MORREY B F, et al[J]. Arthroscopy, 2024, 40(5): 1412-1420.
  ```
  或包含完整三位作者（GB/T 7714-2015 规定：3 人以内全列，超过 3 人列前 3 位后加 `, et al`）：
  ```text
  OH J H, KIM S H, LEE J H, et al[J]. Am J Sports Med, 2024, 52(3): 712-721.
  ```
- **若页面空间充裕或独立文献列表，包含完整文献题名**：
  ```text
  YOKOYA S, HARADA Y, SHIRAISHI Y, et al. Arthroscopic supraspinatus muscle advancement for massive rotator cuff tears[J]. Arthrosc Tech, 2020, 9(11): e1741-e1747.
  ```

### 2. 中文期刊文献标准格式
```text
第一作者, 第二作者, 第三作者, 等. 文献题名[J]. 刊名, 年, 卷(期): 起页-止页.
```
页脚精简单行版（仅空间受限时省题名）：
```text
陈世益, 华英汇, 等[J]. 中华骨科杂志, 2023, 43(8): 512-519.
```

### 3. GB/T 7714-2015 关键细节与投影可读性优化
1. **外文作者姓氏全大写**，名取首字母大写、不加缩写点、字母间空格分隔（如 `YOKOYA S`、`OH J H`，**不是** `Yokoya, S.` 或 `J. H. Oh`）。
2. **文献类型标识**：期刊一律标注 `[J]`；专著标注 `[M]`；学位论文标注 `[D]`；会议论文集标注 `[C]`。
3. **电子页码与无卷期处理**：如 `Arthrosc Tech`、`Orthop J Sports Med` 等纯电子期刊，直接采用真实电子页码或文章编号（如 `e1741-e1747` 或 `23259671231214567`），切勿编造纸质页码。
4. **标点均为半角英文标点加一个空格**，整套 PPT 保持一致。
5. **页脚字体、字号与自适应单行**：
   - 置于幻灯片左下角（`x = 0.70 in, y = 7.06 in, w = 11.93 in, h = 0.28 in`）；
   - **大报告厅投影推荐微软雅黑加粗**：调用 `add_citation_footer(..., yahei_bold=True)`（`a:latin="Microsoft YaHei"` + `a:ea="Microsoft YaHei"` + `bold=True`），细小页脚在远程屏幕和低对比投影仪下依然清晰不发虚；
   - **宽度自适应单行**：加粗字宽略大于常规体，`add_citation_footer` 默认开启 `auto_fit=True`，按字符等效宽度自动在 `6.2–8.5 pt` 之间平滑微调，确保**严格单行完整显示、不折成两行、不溢出右边距**；
   - 同页引用 2–4 篇文献时，用 `; ` 分隔。

---

## 二、 可选格式：国际学术会议短引

当用户要求紧凑短引或同页多图（≥3 篇来源）放不下 GB/T 全长时启用：
- **格式**：`FirstAuthor et al., Journal Abbrev Year` 或 `FirstAuthor et al., Journal Year; Vol: Pages`
- **示例**：`Yoo et al., Arthrosc Tech 2016; Marciano et al., J Exp Orthop 2023; Li et al., Am J Sports Med 2024`
- **字号**：`8.0–9.5 pt`（开启 `yahei_bold=True` 时建议 `7.5–8.5 pt`），严格单行不折行。

---

## 三、 文献真实性与图文一致性铁律（零幻觉、零漏引）

1. **优先从本地 PDF 全文/首页提取**：通过 `inventory_pdfs.py` 或 `PyMuPDF` 直接读取 PDF 首页页眉/页脚/版权栏里的准确年、卷、期、起止页码与 DOI。
2. **本地缺失信息必须联网核查**：若仅凭作者+年份引用（如经典原始术式 `Broström 1966`、`Gould 1980`、`Debeyre 1965`），由 Codex 或主控通过权威检索核对真实期刊、卷、期、页码。
3. **绝不编造卷期页码**：若某篇极早期文献确实查不到期号（Issue），宁可省略 `(期)` 仅写 `年, 卷: 页码.`，也绝不臆造假期号或假页码。
4. **页内图文引文 100% 一致**：凡某页正文、表格或图注中出现了 `"Author 等，图 X"` / `"Author et al."` 来源标注，该文献**必须**出现在该页底部文献页脚中；终审时须以 `check_de_ai.py` 自动交叉核对，杜绝漏引或张冠李戴。
