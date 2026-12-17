---
name: hans_ai_check
description: 基于上千+真实留学生 AI 学术诚信指控案例总结的作业提交前自查 Skill（hans_ai_check）。按主流高校真实审查逻辑，四步检查标点与隐藏字符（em dash/en dash/印刷体弯撇号）、语言风格与既往作业基线差异、Word 底层样式表与网页粘贴残留（如 claude-response、Normal (Web)、utm_source 追踪链接）、参考文献真实性，并在报告末尾固定输出 Word 核心元数据（作者、最后修改者、文件创建时间、文件修改时间）。适用于学生交作业前合规自查、排查误判风险与准备写作过程留证。
---

# `hans_ai_check` — 留学生作业 AI 痕迹与底层记录自查 Skill

> **合规边界声明**：本 Skill 仅用于**提交前合规自查、识别容易引发误判的格式/底层残留、并帮助学生建立完整的写作过程留证**。严禁用于绕过学术诚信检测、洗稿或代写。

## 触发场景

当用户希望：
- 交作业前检查自己的 `.docx` / `.md` / `.txt` 论文是否存在容易被高校怀疑使用 AI 的痕迹；
- 检查 Word 文档底层是否残留网页/AI 聊天窗复制样式（如 `claude-response`、`font-claude-response`、`Normal (Web)`）或隐藏字符；
- 提取并核验 Word 文件元数据（作者、最后修改者、创建时间、修改时间、编辑时长）；
- 收到高校学术诚信调查邮件后，逐条核实学校提出的标点、文风、Turnitin 报告等依据，梳理写作过程自证材料。

## 标准四步执行流程

### Step 1：运行确定性体检脚本（优先，零幻觉）

当用户提供本地 `.docx`、`.md` 或 `.txt` 文件路径时，先运行本 Skill 自带的纯标准库 Python 脚本（无需安装第三方依赖）：

```bash
python3 scripts/audit_docx.py "<essay_path>"
```

若用户同时提供了自己**以往提交过的旧作业**作为个人写作基线，传入 `--baseline`：

```bash
python3 scripts/audit_docx.py "<essay_path>" --baseline "<previous_essay_path>"
```

如需同步提取并核验参考文献 DOI / 链接（联网核验 Crossref 加 `--online`）：

```bash
python3 scripts/verify_references.py "<essay_path>" --online
```

> 若用户仅粘贴了纯文本（未提供 `.docx`），先对纯文本执行标点、隐藏字符、文风与引用核查，并在报告末尾明确提示：**必须上传最终 `.docx` 原文件才能完成 `styles.xml` 与 Word 元数据四项核验**。

### Step 2：按高校真实审查逻辑解读报告（四维定性）

结合 `references/university_audit_logic.md`，向用户输出清晰、冷静、克制的分层诊断：

1. **标点符号与隐藏字符（全程说人话 · 需核实来源）**
   - 用学生一秒听懂的大白话报告**长破折号（`—`）**、**短破折号（`–`）**、**弯撇号（`’`）与直撇号（`'`）混用**、弯/直引号混用及隐藏空白字符（`U+200B`、`U+202F`、`U+00A0` 等）的精确计数与段落位置（避免直接堆砌 `em dash` / `typesetter's apostrophes` 等生僻英文术语）。
   - **必须明确解释与核实边界**：告诉学生「普通英文键盘和常规输入法直接打不出长破折号（`—`），很多时候确实是 AI 爱生成的特征；但 Word 和 Google Docs 的自动排版也会把连敲短横杠转成长破折号、把直撇号转成弯撇号，所以需要逐条核实来源，不能单凭标点直接定罪」。
2. **语言风格与结构均匀度（非直接证据）**
   - 结合脚本输出的句长分布、高频套话命中及（如有）历史作业基线对比，再由 Agent 补充语义层面的「文风突变/过度模板化段落」定位。
   - **必须明确边界**：语言风格“过于成熟”同样不是直接证据，规范审查必须结合以往写作水平、草稿、修改记录及实际写作过程综合判断。
3. **Word 底层样式表与 XML 残留（真正高危穿帮点）**
   - 重点报告 `word/styles.xml`、`word/document.xml` 与 `word/_rels/*.rels` 中的异常：
     - 是否残留 `claude-response` / `font-claude-response` / `Normal (Web)` / `HTML Preformatted` / `chatgpt` / `markdown` 等网页复制样式；
     - 是否存在非正常聊天气泡底纹（`<w:shd>`）或 AI 来源追踪超链接（`utm_source=chatgpt.com` 等）；
     - 展示非标准自定义样式清单。
   - 若检出网页粘贴样式，给出合规清理指引（保留纯文本粘贴 + 重设标准 Word 样式，并务必保留真实写作过程记录）。
4. **参考文献与 Turnitin 认知校准**
   - 提醒核验未在 Crossref 查到或作者/年份错配的参考文献（幻觉文献是高校调查中最硬的实锤之一）。
   - 校准 Turnitin 口径：Turnitin 官方明确 AI 报告只是提示指标（indicator）而非定罪证据，1%–19% 区间官方隐去数字只显示 `*` 且不高亮正文；在澳洲 TEQSA 等主流高校框架下，举证责任在学校（balance of probabilities）。

### Step 3：强制输出末尾《Word 文件元数据体检表》

**硬性要求**：无论风险高低，最终输出的末尾必须包含清晰完整的 **Word 元数据摘要表**（缺失项如实标注 `(未记录 / Empty)`，绝不编造）：

| 元数据项 | 提取值 | 风险判断 |
|---|---|---|
| **作者（Author）** | `dc:creator` | 核验是否为本人账号/是否为空 |
| **最后修改者（Last Modified By）** | `cp:lastModifiedBy` | 核验是否与作者一致 |
| **文件创建时间（Created）** | `dcterms:created` | UTC + 本地时间 |
| **文件修改时间（Modified）** | `dcterms:modified` | 核验与创建时间间隔是否异常过短 |
| 辅助：修订次数 / 总编辑时长 / 生成软件 | `cp:revision` / `TotalTime` / `Application` | 核验是否与篇幅匹配 |

### Step 4：附带《提交前写作留证清单》与 3–5 道模拟口头核验（Viva）自测题

基于学生这篇作业的真实核心论点与引用，生成 3–5 道高校约谈（Viva）最常问的问题（如“你在第 X 段引用 [某文献] 想支撑什么论点？它的核心局限是什么？”），帮助学生确认自己能流畅口头复盘整篇作业的思路。
