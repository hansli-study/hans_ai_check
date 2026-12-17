# `hans_ai_check` — 留学生作业 AI 痕迹与 Word 底层记录自查工具

> 基于 **上千+ 真实留学生 AI 学术诚信指控案例** 总结的开源自查 Skill & 极简提示词。  
> **手机截图就能发给 ChatGPT / Claude / Gemini 自查**，也支持 **Agent Skill 一键安装** 与 **纯 Python 零依赖本地运行**。

---

## 为什么做这个工具？

很多留学生以为学校查 AI，是先跑一遍 Turnitin、分数高了直接判作弊——其实真实审查顺序往往相反：

1. **标点符号与隐藏字符**：如频繁出现 `em dash (—)`、`en dash (–)`、`typesetter's apostrophes (’)` 与直撇号混用、零宽空格 / 窄不间断空格（`U+202F`）等。*（注：Word / Google Docs 自动排版本来就会转成弯撇号与破折号，单凭标点不能直接证明未经授权使用 AI，需具体核实。）*
2. **语言风格“过于成熟”**：词汇拔高、句式长度极度均匀、高频模板化套话。*（注：文风成熟同样不是直接证据，须结合以往写作水平、草稿、修改记录与实际写作过程判断。）*
3. **Word 文件底层记录与异常样式（真正最易穿帮的硬伤）**：
   - `.docx` 压缩包内 `word/styles.xml` 是否残留从网页聊天窗复制带进来的异常样式（如 **`claude-response` / `font-claude-response`**、`Normal (Web)`、`HTML Preformatted` 等）或 AI 追踪链接（`utm_source=chatgpt.com`）；
   - `docProps/core.xml` 中的 **作者、最后修改者、文件创建时间、文件修改时间** 以及总编辑时长是否出现冲突或「单次粘贴成稿」特征。
4. **Turnitin AI 报告交叉比对**：Turnitin 官方明确 AI 报告仅作提示指标（indicator）而非定罪证据，1%–19% 区间直接打星号（`*%`）且不高亮正文；澳洲 TEQSA 等框架下举证责任在学校。

`hans_ai_check` 把上述四步审查逻辑封装成可复用的开源体检工具，**并在每次体检报告末尾强制输出该 Word 文档的四大核心元数据（作者、最后修改者、文件创建时间、文件修改时间）**。

---

## 三种使用方式（任选其一）

### 方式一：截图发给 ChatGPT / Claude / Gemini（零代码，10 秒上手）

直接**截图下面极简提示词**（完整中英版见 [`PROMPT.md`](./PROMPT.md)），连同你准备提交的 **`.docx` 作业原文件** 一起发给 **ChatGPT / Claude / Gemini** 即可：

```text
请用 Python 解压分析我上传的 .docx 作业，按高校查 AI 逻辑做交前自查（只诊断不改写）：
1. 标点与隐藏字符：统计 em dash(—)、en dash(–)、弯/直撇号是否混用、零宽字符与窄空格(U+202F)，说明哪些属 Word 自动排版；
2. 语言风格：标出句长过于均匀或高频 AI 套话段落（如我附了旧作业，对比文风是否突变）；
3. Word 底层样式残留：扫描 word/styles.xml、document.xml 与超链接，重点排查 claude-response、font-claude-response、Normal (Web)、异常底纹及 utm_source=chatgpt.com；
4. 参考文献：标出疑似缺项/可疑引用，并出 3 道口头核验(Viva)自测题；
5. 报告末尾必须输出 Word 元数据表：作者、最后修改者、文件创建时间、文件修改时间（UTC+本地时间）及总编辑时长、修订次数，并预警作者不一致或创建与修改时间过近等风险。
```

### 方式二：安装为 Agent Skill（Claude Code / Cursor / Codex / Antigravity 等）

```bash
npx skills add lisihan123/hans_ai_check
```

安装后直接对你的 AI Agent 说：
> “用 `hans_ai_check` 帮我自查一下这篇作业：`./final_essay.docx`”

### 方式三：本地命令行零依赖运行（纯 Python 3 标准库，无需 `pip install`）

```bash
# 1. 基础四步自查（输出 Markdown 报告，末尾必带 Word 元数据四项）
python3 scripts/audit_docx.py path/to/essay.docx

# 2. 带本人历史作业基线对比
python3 scripts/audit_docx.py path/to/essay.docx --baseline path/to/old_essay.docx

# 3. 导出 JSON / 保存报告到文件
python3 scripts/audit_docx.py path/to/essay.docx -o audit_report.md

# 4. 参考文献 DOI 与可疑 AI 追踪链接核查（加 --online 自动查 Crossref API）
python3 scripts/verify_references.py path/to/essay.docx --online
```

---

## 检测能力一览

| 模块 | 检查内容 | 底层解析来源 |
|---|---|---|
| **1. 标点与隐藏字符** | `em dash (—)`、`en dash (–)`、印刷体弯撇号 `’` 与直撇号 `'` 混用、弯/直引号混用、`U+200B/200C/200D/FEFF/00AD/202F/00A0` | `word/document.xml` / `.md` / `.txt` |
| **2. 语言风格与基线** | 句长均值/标准差/变异系数、长词占比、LLM 高频学术套话定位、可选历史作业基线对比 | 全文统计 + Agent 语义复核 |
| **3. Word 底层样式残留** | **`claude-response` / `font-claude-response`**、`Normal (Web)`、`chatgpt`/`openai`/`markdown`/`prose`/`katex`、异常底纹 `<w:shd>`、`utm_source=chatgpt.com` 追踪链接、全部自定义样式清单 | `word/styles.xml`、`word/document.xml`、`word/_rels/*.rels` |
| **4. Word 文件元数据（末尾必出）** | **作者（Author）**、**最后修改者（Last Modified By）**、**文件创建时间（Created）**、**文件修改时间（Modified）** + 修订次数、总编辑时长、生成软件 + 自动冲突预警 | `docProps/core.xml`、`docProps/app.xml` |
| **5. 参考文献 DOI 核验** | 自动提取文内 DOI 与 URL，标记 AI 引流参数，可选联网调用 Crossref API 验证真实文献 | `scripts/verify_references.py` |

---

## 输出效果示例（末尾核心元数据表）

```markdown
## 四、Word 文件元数据体检结果（核心必查四项）

| 元数据项目 | 提取结果 | 来源 XML 字段 |
|---|---|---|
| **作者（Author）** | `Student A` | `docProps/core.xml → dc:creator` |
| **最后修改者（Last Modified By）** | `User_PC` | `docProps/core.xml → cp:lastModifiedBy` |
| **文件创建时间（Created）** | `2026-12-17 08:10:00 UTC（本地 2026-12-17 16:10:00 UTC+08:00）` | `docProps/core.xml → dcterms:created` |
| **文件修改时间（Modified）** | `2026-12-17 08:12:00 UTC（本地 2026-12-17 16:12:00 UTC+08:00）` | `docProps/core.xml → dcterms:modified` |
| 修订次数（Revision） | `1` | `docProps/core.xml → cp:revision` |
| 总编辑时长（TotalTime） | `2 分钟` | `docProps/app.xml → TotalTime` |
| 生成软件（Application） | `Microsoft Office Word 16.0000` | `docProps/app.xml → Application` |

**元数据风险提示**：
- `[HIGH]` 「作者」(Student A) 与「最后修改者」(User_PC) 不一致——提交前请核实原因并留好写作过程证明。
- `[HIGH]` 「创建时间」与「修改时间」仅间隔 2.0 分钟，但正文已有约 1200 词——典型整篇粘贴进空白文档特征。
```

---

## 合规与免责声明

- 本项目定位为**学术写作提交前合规自查与过程留证辅助工具**，旨在帮助独立完成作业的留学生排查可能引发误判的排版/底层残留风险、理解高校正常举证边界并养成良好的写作留证习惯。
- 本项目**不提供**任何绕过 Turnitin / AI 检测器的“降重”“洗稿”或代写功能。
- 任何自动化脚本与提示词结果仅供自查参考，不构成法律意见或学校官方认定结果；学术规范与申诉程序请严格以所在高校当届官方政策为准。

## License

MIT License © 2026 Hans Li
