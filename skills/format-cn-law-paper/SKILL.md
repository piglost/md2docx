---
name: format-cn-law-paper
description: 将中文法学论文转换为《中国法学》或《中国社会科学》版式的 Word DOCX，并用 OfficeCLI 做结构、文本、问题和可打开性核验。用户提到中国法学格式、中国社会科学格式、法学论文排版、投稿格式、Markdown 转 Word、真实脚注、页眉页码或要求直接把论文改成上述期刊格式时使用。
---

# 中文法学论文期刊格式转换

## 目标

把现有 `md2docx` 的确定性期刊版式与 OfficeCLI 的结构化检查能力串成一条流程：

- `md2docx` 负责字体、字号、行距、页边距、页眉页码、标题层级和真实 Word 脚注。
- OfficeCLI 负责转换后的验证、问题检查、文本核对、结构查询和必要的定点修改。
- 最终交付仍须经过逐页渲染检查；正式投稿文件还要用 Microsoft Word 或 WPS 做兼容性检查。

不要复制或重写两套底层格式逻辑，也不要用通用“美化”规则覆盖期刊专用样式。

## 先判断输入

### Markdown

这是首选且可直接转换的输入。保留原文件，输出到新的 `.docx`。

### 已有 DOCX

先复制原文并检查脚注、批注、修订、域、目录和嵌入对象：

- 文档结构简单时，可提取到工作副本 Markdown，再按本技能重新生成，并逐项比对标题、正文、脚注、表格和图片。
- 存在真实脚注、修订、批注、复杂域或对象时，不得静默做有损的 DOCX→Markdown→DOCX 往返。应使用 OfficeCLI/OOXML 做定点格式调整，或先向用户说明不能保证无损重排。

### 旧 `.doc`

只读保留原件；先另存为 `.docx` 后再处理。不要覆盖旧文件。

## 选择期刊

- 用户明确说《中国法学》：使用 `faxue`。
- 用户明确说《中国社会科学》：使用 `sheke`。
- 只有来源中存在明确版式标记且用户没有指定时，才允许 `auto`。
- `--toc` 仅用于《中国法学》；《中国社会科学》不自动插入目录。

详细输入约定和两种版式边界见 [references/format-contract.md](references/format-contract.md)。

## Markdown 一键流程

从本技能目录运行：

```bash
python3 scripts/format_and_qa.py INPUT.md OUTPUT.docx --journal faxue
python3 scripts/format_and_qa.py INPUT.md OUTPUT.docx --journal sheke
```

如《中国法学》稿件确需目录：

```bash
python3 scripts/format_and_qa.py INPUT.md OUTPUT.docx --journal faxue --toc
```

脚本会：

1. 优先调用仓库根目录的 `md2docx.py`；独立安装时回退到 `~/.claude/tools/md2docx/md2docx.py`；
2. 只规范底层 OOXML 子元素顺序并移除指向不存在样式的悬空继承，解决严格校验器与原格式脚本的兼容差异，不改变版式内容；
3. 禁止 OfficeCLI 在该流程中自动更新或自动进入驻留模式；
4. 运行 OfficeCLI 的 `validate`、`view issues`、`view stats` 和 `view text`；
5. 在 DOCX 同目录写出 `*.officecli-qa.json` 核验报告；
6. 结构验证失败时返回非零状态；一般问题会记录但不会被脚本擅自修改。

不得仅凭脚本退出状态就声称交付完成。

## OfficeCLI 定点检查与修改

先读后改。常用检查：

```bash
officecli validate OUTPUT.docx --json
officecli view OUTPUT.docx issues --json
officecli view OUTPUT.docx stats --json
officecli view OUTPUT.docx text --max-lines 120
officecli get OUTPUT.docx /footnotes --depth 2 --json
```

命令或路径不确定时先运行：

```bash
officecli help docx
officecli help docx <element>
```

只有发现具体问题时才进行定点修改。不要让 OfficeCLI 的通用 `academic-paper` 建议替换《中国法学》或《中国社会科学》的既定字体、字号、行距、脚注和页眉规则。

使用驻留模式修改后，在其他程序读取文件前必须执行 `save` 或 `close`，确认修改已经落盘。

## 交付门槛

必须同时满足：

1. 原始论文未被覆盖。
2. `officecli validate` 没有结构错误。
3. `view text` 中标题、作者、摘要、关键词、各级标题、正文和参考文献无缺失或明显错序。
4. 脚注已成为真实 Word 脚注，编号和正文引用对应。
5. 渲染全部页面并逐页检查标题、分页、页眉、页码、脚注、表格、图片、孤行和溢出。
6. 正式投稿或法律文书在 Microsoft Word/WPS 中打开无修复提示；如有修订，接受/拒绝均能保持结构完整。

若只完成转换或自动检查，应报告“部分完成”，不要报告“已完成”。
