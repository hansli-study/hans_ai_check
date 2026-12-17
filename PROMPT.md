# 极简截图直用提示词（ChatGPT / Claude / Gemini）

> 基于 **上千+ 真实留学生 AI 学术诚信指控案例** 总结提炼。  
> **最简单用法**：直接**截图下面框里的极简提示词**（或复制文字），连同你准备提交的 **`.docx` 作业原文件** 一起发给 **ChatGPT / Claude / Gemini** 即可一键体检！

---

## 一、极简一屏截图版（推荐 · 手机截这一块即可）

```text
请用 Python 解压分析我上传的 .docx 作业，按高校查 AI 逻辑做交前自查（只诊断不改写）：
1. 标点与隐藏字符：统计 em dash(—)、en dash(–)、弯/直撇号是否混用、零宽字符与窄空格(U+202F)，说明哪些属 Word 自动排版；
2. 语言风格：标出句长过于均匀或高频 AI 套话段落（如我附了旧作业，对比文风是否突变）；
3. Word 底层样式残留：扫描 word/styles.xml、document.xml 与超链接，重点排查 claude-response、font-claude-response、Normal (Web)、异常底纹及 utm_source=chatgpt.com；
4. 参考文献：标出疑似缺项/可疑引用，并出 3 道口头核验(Viva)自测题；
5. 报告末尾必须输出 Word 元数据表：作者、最后修改者、文件创建时间、文件修改时间（UTC+本地时间）及总编辑时长、修订次数，并预警作者不一致或创建与修改时间过近等风险。
```

---

## 二、极简英文截图版（English 1-Screen Screenshot Prompt）

```text
Unpack my uploaded .docx essay with Python and run a pre-submission academic AI-trace self-audit (diagnose only, do NOT rewrite):
1. Punctuation & hidden Unicode: count em dashes (—), en dashes (–), mixed curly/straight apostrophes, zero-width chars & U+202F; note Word AutoFormat defaults.
2. Style & baseline: flag overly uniform sentence lengths or LLM clichés (compare with my prior essay if attached).
3. Word XML residue: inspect word/styles.xml, document.xml & hyperlinks for claude-response, font-claude-response, Normal (Web), shading fills, or utm_source=chatgpt.com.
4. References & Viva: flag suspicious citations for DOI verification + give 3 oral-defense (Viva) self-test questions.
5. Mandatory final table — Word Metadata (from docProps/core.xml & app.xml): Author, Last Modified By, Created Time, Modified Time (UTC + local), Revision Count, and Total Editing Time, with anomaly warnings.
```
