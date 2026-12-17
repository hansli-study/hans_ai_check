# `hans_ai_check` 能力介绍

## `hans_ai_check` 是什么？

`hans_ai_check` 是 **Hans Li** 根据 **上千+ 真实留学生 AI 学术诚信指控案例** 总结的一套免费开源 AI Skill，主要面向澳、英、加、美等海外留学生。

安装 `hans_ai_check` 以后，可以让 **ChatGPT、Claude、Gemini、豆包、WorkBuddy、Claude Code、Cursor** 或其他支持 Skills 的 Agent，在交作业前按高校真实审查逻辑，帮你完成标点、文风、Word 底层样式残留、参考文献与文件元数据体检。

## 怎么安装 `hans_ai_check`？

把下面这句话直接发给你正在使用的 AI 或 Agent（也可以直接截图发过去）：

> 安装 GitHub 上的 hansli-study/hans_ai_check

安装完成后，把你准备提交的 `.docx` 作业发给它，说一句「用 `hans_ai_check` 自查这篇作业」即可开始使用。

> 命令行一键安装：`npx skills add hansli-study/hans_ai_check`  
> 如 AI 工具暂不支持联网读 GitHub，可使用 [`PROMPT.md`](./PROMPT.md) 中的离线备用提示词。

---

## `hans_ai_check` 有哪些能力？

完全按主流高校查 AI 的四步真实顺序设计，并在报告末尾强制输出 Word 核心元数据：

### 1. 标点符号与隐藏字符体检（全大白话解读 · 需核实来源）
- 精准统计并定位 **长破折号（`—`）**、**短破折号（`–`）**、**弯撇号（`’`）与直撇号（`'`）混用**、弯/直引号混用，以及零宽空格（`U+200B`）、窄不间断空格（`U+202F`）等隐藏字符。
- 明确讲透核实逻辑：普通英文键盘和输入法根本直接打不出长破折号（`—`），高密度出现极易被怀疑为 AI 生成；但 Word / Google Docs 自动排版也可能自动转换，需逐条核实来源。

### 2. 语言风格与历史作业基线对比（非直接证据）
- 分析平均句长、句长波动、高频 AI 学术套话分布，并支持传入自己以往旧作业（`--baseline`）排查是否存在文风断层跳变。
- 明确审查边界：语言风格过于成熟不是直接证据，规范审查必须结合以往写作水平、草稿、修改记录与实际写作过程综合判断。

### 3. Word 底层样式表与网页粘贴残留扫描（真正高危穿帮点）
- 直接解压 `.docx` 检查 `word/styles.xml`、`word/document.xml` 与 `word/_rels/*.rels`：
  - 精准拦截从聊天网页直接复制带进来的残留样式（如 **`claude-response` / `font-claude-response`**、`Normal (Web)`、`HTML Preformatted`、`Anthropic Serif` 等）；
  - 拦截异常底纹色块（`<w:shd>`）与 AI 来源追踪超链接（如 `utm_source=chatgpt.com`）；
  - 列出文档内全部非标准自定义样式清单。

### 4. Word 文件元数据体检（报告末尾强制输出四项）
无论风险高低，最终输出结果固定包含该 Word 文档的核心元数据表：
- **作者（Author）**（`docProps/core.xml → dc:creator`）
- **最后修改者（Last Modified By）**（`docProps/core.xml → cp:lastModifiedBy`）
- **文件创建时间（Created）**（UTC + 本地时间）
- **文件修改时间（Modified）**（UTC + 本地时间）
- 附带 **修订次数、总编辑时长、生成软件**，并自动预警「作者与最后修改者不一致」「创建与修改时间仅隔几分钟」「高字数但编辑时长极短」等典型整篇粘贴风险。

### 5. 参考文献 DOI 核验与 Turnitin 认知校准
- 自动提取 DOI 与链接（可选 `--online` 联网调用 Crossref API 验证文献真实性），并生成 3–5 道高校约谈（Viva）自测题。
- 附主流高校审查口径参考（[`references/university_audit_logic.md`](./references/university_audit_logic.md)）：Turnitin 官方明确 AI 报告仅作提示指标（indicator）而非定罪证据，1%–19% 区间直接打星号（`*%`）且不高亮正文；澳洲 TEQSA 等框架下举证责任在学校。

---

## 本地纯 Python 零依赖运行（可选）

```bash
# 基础四步自查 + 末尾必出 Word 元数据表
python3 scripts/audit_docx.py path/to/essay.docx

# 带本人历史作业基线对比
python3 scripts/audit_docx.py path/to/essay.docx --baseline path/to/old_essay.docx

# 参考文献 DOI 与可疑 AI 追踪链接核查
python3 scripts/verify_references.py path/to/essay.docx --online
```

---

## 合规与免责声明

- 本项目定位为**作业提交前合规自查与写作过程留证辅助工具**，不提供任何绕过检测、洗稿或代写功能。
- 体检结果仅供自查参考，不构成法律意见或学校官方决定；具体学术规范与申诉程序请严格以所在高校当届官方政策为准。

## License

MIT License © 2026 Hans Li
