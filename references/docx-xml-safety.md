# Word (.docx) 学术文档无损编辑指南

国内高校开题报告与学位论文的 `.docx` 模板常包含大量复杂底层 XML 对象，直接用 `python-docx` 的常规高层 API 改写极易损坏文档资产。

---

## 一、绝对禁止的操作

1. **禁止直接赋值 `paragraph.text = "..."` 或 `cell.text = "..."`**：
   - 会清空该段落内全部 `<w:r>` 节点并重建单一默认 Run；
   - **直接销毁**嵌入式 AxMath OLE 对象（`<w:object>`）、Word 原生公式（`<m:oMath>`）、行内图片（`<w:drawing>`）、书签及交叉引用；
   - **直接抹除**局部加粗、斜体、以及参考文献的上角标格式（`<w:vertAlign w:val="superscript"/>`）。
2. **禁止粗暴合并整段 Run**：即使段落内没有公式，不同 Run 也可能承载中文字体（宋体/黑体）、西文字体（Times New Roman）或上角标样式。

---

## 二、安全修改原则（纯文本连续段跨 Run 精确映射）

`scripts/docx_polish_helper.py` 采用以下无损策略：

1. **纯文本 Run 判定（`is_pure_text_run`）**：
   - 仅允许子节点属于 `{w:rPr, w:t, w:lastRenderedPageBreak}` 的 `<w:r>` 参与文本拼接替换；
   - 遇到 `<w:object>`（AxMath）、`<m:oMath>`、`<w:drawing>`（图片）、`<w:fldChar>` / `<w:instrText>`（域代码/自动编号）、`<w:tab>`、`<w:br>` 时自动截断为不同片段（Segment）；
   - `<w:proofErr>`、`bookmarkStart`、`bookmarkEnd` 透传跳过，不影响相邻纯文本 Run 拼接；
   - 若某 `<w:r>` 带有上下标（`superscript` / `subscript`），默认作为分段边界以保护角标格式（除非显式指定 `allow_script_runs: true`）。
2. **跨 Run 精确 Span 替换**：
   - 将同一 Segment 内各 Run 的文本拼接成逻辑字符串查找 `old`；
   - 仅修改与匹配区间 `[found, end)` 相交的 Run：将 `new` 写入第一个相交 Run（保留其 `w:rPr` 格式及前后未匹配字符），后续相交 Run 仅保留超出 `end` 的后缀；未相交 Run 保持原封不动。
   - 若替换文本前后含空格，自动设置 `xml:space="preserve"`。
3. **遍历范围全覆盖**：
   - 同时遍历正文段落 `doc.paragraphs` 与所有表格及任意深度的**嵌套表格**（`cell.tables` 递归，如国内开题模板中常见“研究计划嵌套进度表”）。

---

## 三、不变量校验（每次保存必查）

每次修改 `.docx` 前后，必须通过 `audit` / `apply` 核对以下 5 项不变量完全一致：

1. **AxMath 公式计数**：XML 中 `Equation.AxMath` 及 `<w:object>` 数量前后一致；
2. **OMML 公式计数**：`<m:oMath>` 数量前后一致；
3. **图片与绘图计数**：`<w:drawing>` / `<wp:inline>` / `<wp:anchor>` 数量前后一致；
4. **表格结构计数**：顶层与嵌套表格总数一致，签名表/审批表等留空栏目未被误改；
5. **参考文献引注连续性**：文末 `[1]`..`[N]` 连续无缺号，正文中出现的问题词/禁用词残留计数为 `0`。
