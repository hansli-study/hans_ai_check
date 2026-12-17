# 通用提示词版（直接复制给 ChatGPT / Claude / Gemini）

如果你不熟悉命令行或 Agent Skill 安装，只需**上传你的 `.docx` 作业原文件**（可选同时上传 1 篇自己以前写过的作业作为基线），然后复制下面整段提示词发给 **ChatGPT / Claude / Gemini** 即可完成四步全量自查。

> 💡 **强烈建议**：在 ChatGPT（开启数据分析/Python 代码执行）、Claude（开启 Analysis / Code Execution）或 Gemini 中直接上传 **`.docx` 原文件**，模型会用 Python 自动解压检查 `word/styles.xml`、`docProps/core.xml` 和 `docProps/app.xml`，比只贴文字准确得多！

---

## 中文版通用提示词（直接复制）

```text
请扮演一位熟悉澳洲（TEQSA 框架）、英国、加拿大、美国主流高校学术诚信审查流程的写作风控顾问，帮我对上传的作业文件做一次「提交前 AI 痕迹与文件底层记录自查」（合规自查与留证用途，不要帮我洗稿或改写代写）。

如果我上传的是 .docx 文件且你支持运行 Python 代码，请务必用 Python 的 zipfile + xml.etree.ElementTree 直接解压并解析以下真实内容（不要猜测或编造）：
1. word/document.xml（提取正文、字体 rFonts、异常背景底纹 shd、段落与字符样式引用）
2. word/styles.xml（检查全部自定义样式，重点扫描是否残留 claude-response、font-claude-response、Normal (Web)、HTML Preformatted、chatgpt、openai、markdown、prose、katex、gemini、perplexity 等网页/AI 粘贴样式）
3. word/_rels/*.rels（扫描超链接中是否带有 utm_source=chatgpt.com、utm_source=perplexity 或聊天网页链接）
4. docProps/core.xml 与 docProps/app.xml（提取精确元数据）

请严格按以下五个模块输出中文体检报告：

【模块一：标点符号与隐藏字符体检（需核实，非直接铁证）】
- 统计并定位 em dash（— U+2014）、en dash（– U+2013）、印刷体弯撇号（’ U+2019）与直撇号（'）是否混用、弯/直双引号是否混用；
- 扫描并统计零宽字符（U+200B/200C/200D/FEFF）、软连字符（U+00AD）、窄不间断空格（U+202F）、不间断空格（U+00A0）；
- 说明哪些属于 Word/Google Docs 自动排版正常现象，哪些属于跨平台拼接混用风险。

【模块二：语言风格与 AI 高频表达风险（非直接证据）】
- 分析平均句长、句长波动、段落结构是否过于机械工整，标出高频模板化英文学术套话及所在段落；
- 如果我同时上传了以往旧作业，请对比文风、句长与词汇复杂度是否存在明显断层跳变；
- 明确提示：文风成熟本身不是直接证据，需结合以往写作水平、草稿、修改记录和实际写作过程判断。

【模块三：Word 底层样式表与网页复制残留体检（高危穿帮点）】
- 列出所有命中的高危样式/字体（特别是 claude-response / font-claude-response / Normal (Web) 等）、异常背景底纹、AI 追踪超链接；
- 列出文档内所有非 Word 默认的自定义样式清单及出现次数。

【模块四：参考文献异常初筛与模拟口头核验（Viva）自测】
- 标出格式可疑、缺少年份/页码/DOI 或看起来像拼凑的参考文献，提醒我逐条去 Google Scholar / Crossref 人工核验；
- 针对本篇作业的核心论点与文献，出 5 道老师在学术诚信约谈（Viva）中最可能追问的问题，让我自测。

【模块五（必须放报告最后）：Word 文件元数据体检表】
请用 Markdown 表格固定输出以下真实提取字段（若无 .docx 原文件请明确标注“未提供 .docx，无法提取”）：
1. 作者（Author / dc:creator）
2. 最后修改者（Last Modified By / cp:lastModifiedBy）
3. 文件创建时间（Created / dcterms:created，同时标出 UTC 与本地时间）
4. 文件修改时间（Modified / dcterms:modified，同时标出 UTC 与本地时间）
5. 辅助字段：修订次数（cp:revision）、总编辑时长（TotalTime 分钟）、生成软件（Application）
并在表格下方给出自动异常判断（作者与最后修改者是否一致、创建与修改时间间隔是否异常过短、编辑时长与字数是否严重不匹配）。
```

---

## English Universal Prompt (Copy & Paste into ChatGPT / Claude / Gemini)

```text
Act as an academic integrity compliance reviewer familiar with Australian (TEQSA), UK, Canadian, and US university review standards. Run a pre-submission self-audit on my uploaded essay to flag formatting artifacts, metadata risks, and provenance gaps (for compliance self-check only — do NOT rewrite or paraphrase my essay).

If I uploaded a .docx file and you have Python code execution available, unpack the .docx ZIP archive with Python (`zipfile` + `xml.etree.ElementTree`) and inspect the actual XML rather than guessing:
1. `word/document.xml` (body text, inline fonts `rFonts`, non-white shading `shd`, style references)
2. `word/styles.xml` (all custom styles; specifically flag `claude-response`, `font-claude-response`, `Normal (Web)`, `HTML Preformatted`, `chatgpt`, `openai`, `markdown`, `prose`, `katex`, `gemini`, `perplexity`, etc.)
3. `word/_rels/*.rels` (flag tracking links like `utm_source=chatgpt.com`, `utm_source=perplexity`, or direct chatbot URLs)
4. `docProps/core.xml` & `docProps/app.xml` (exact document metadata)

Output the audit in 5 sections:
1. **Typography, Punctuation & Invisible Unicode** (em dashes `—`, en dashes `–`, mixed curly `’` vs straight `'` apostrophes/quotes, zero-width chars `U+200B/FEFF`, narrow no-break spaces `U+202F`, non-breaking spaces `U+00A0`). Clearly note that Word/Google Docs AutoFormat creates smart quotes and dashes by default, so punctuation alone is not proof of unauthorized AI use.
2. **Writing Style & Baseline Drift** (sentence-length uniformity, overused LLM academic clichés with paragraph numbers, plus comparison against my prior essay if uploaded). Note that mature prose alone is not direct evidence without comparing prior work, drafts, and revision history.
3. **Word XML Style & Web-Paste Residue** (list any flagged AI/web styles such as `claude-response` or `Normal (Web)`, shading fills, suspicious links, and all non-default custom styles).
4. **Reference Sanity Check & 5 Viva Self-Test Questions** (flag suspicious citations for manual DOI verification + generate 5 oral-defense questions a lecturer might ask about my paper).
5. **Final Mandatory Output — Word Document Metadata Summary Table**:
   - **Author** (`dc:creator`)
   - **Last Modified By** (`cp:lastModifiedBy`)
   - **Created Time** (`dcterms:created`, UTC + local)
   - **Modified Time** (`dcterms:modified`, UTC + local)
   - Plus **Revision Count**, **Total Editing Time (minutes)**, and **Application**, with automatic anomaly flags (e.g., Author ≠ Last Modified By, Created ≈ Modified within minutes despite high word count).
```
