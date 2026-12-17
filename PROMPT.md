# 怎么安装与使用 `hans_ai_check`

## 1. 一句话安装（发给你的 AI 或 Agent，直接截图发过去也可以）

把下面这句话发给 **ChatGPT、Claude、Gemini、豆包、WorkBuddy** 或你正在使用的 Agent：

> 安装 GitHub 上的 hansli-study/hans_ai_check

安装完成后，直接上传你的 `.docx` 作业并说：

> 用 hans_ai_check 自查这篇作业

---

## 2. 离线备用版（仅当你的 AI 工具无法联网访问 GitHub 时粘贴）

```text
请用 Python 解压分析我上传的 .docx 作业，按高校查 AI 逻辑做交前自查（只诊断不改写）：
1. 标点与隐藏字符（请用大白话报告，不要堆砌英文术语）：统计长破折号(—)、短破折号(–)、弯/直撇号是否混用、零宽字符与窄空格(U+202F)，解释「普通英文键盘直接打不出长破折号，需核实是 Word 自动转换还是 AI 生成」；
2. 语言风格：标出句长过于均匀或高频 AI 套话段落（如我附了旧作业，对比文风是否突变）；
3. Word 底层样式残留：扫描 word/styles.xml、document.xml 与超链接，重点排查 claude-response、font-claude-response、Normal (Web)、异常底纹及 utm_source=chatgpt.com；
4. 参考文献：标出疑似缺项/可疑引用，并出 3 道口头核验(Viva)自测题；
5. 报告末尾必须输出 Word 元数据表：作者、最后修改者、文件创建时间、文件修改时间（UTC+本地时间）及总编辑时长、修订次数，并预警作者不一致或创建与修改时间过近等风险。
```
