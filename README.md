# report-iterate · 论文与报告的迭代审阅

用 Codex 审阅单篇论文、研究报告或一组关联稿件。你可以先拿到按原文定位的问题清单，也可以授权 Codex 在副本上修改，再复审改动是否解决了原问题、有没有引入新矛盾。

## 能做什么

| 任务 | 处理方式 |
| --- | --- |
| 全文审阅 | 对照研究问题、方法、证据和结论，引用原句说明论证在哪一步缺少依据 |
| 落实评审意见 | 核对意见与原文，记录修改位置、依据、受影响的段落和复审结果 |
| 多篇联审 | 比较正文、摘要和附录的术语、数据与适用条件，保留各篇独有的内容 |
| 自动迭代 | 汇总独立审读意见，根据原始证据处理分歧，统一修改后重新审读 |
| 中断续跑 | 对照上次记录和最新手改稿，跳过已完成的修改，标出无法可靠定位的部分 |

## 安装到 Codex

选择以下任一方式即可。

**在 Codex 对话中安装**

```text
请从 https://github.com/UDONWei/report-iterate 安装仓库根目录的 report-iterate 技能，供当前用户的所有 Codex 项目使用。
```

**使用 Git 手动安装**

在 PowerShell、Bash 或 Zsh 中运行以下命令。

```sh
git clone https://github.com/UDONWei/report-iterate.git "$HOME/.codex/skills/report-iterate"
```

如果自定义了 `CODEX_HOME`，请将目标目录改为 `$CODEX_HOME/skills/report-iterate`。安装后新建 Codex 会话，输入 `$report-iterate` 选择技能。若列表尚未更新，请重启 Codex。

## 使用示例

附上稿件，并说明本次允许改到什么程度。以下例子使用虚构的图书馆开放时间调查。

### 只审阅，保留原稿

> $report-iterate 审阅这份调查报告。重点检查“延时开放提高了到馆人数”是否有充分依据。按影响大小列出原句、问题、需要补查的材料和建议改法。只给意见，不修改文件。

### 自动改稿并复审

> $report-iterate 在副本上修改全文，区分问卷中的到馆意愿和实际入馆记录。同步检查摘要、图表和结论，改完后独立复审。可以自行调整段落顺序，涉及原始数据或核心结论的改动先列方案，其他部分继续完成。

### 联审多份材料

> $report-iterate 对照调查报告、统计附录和一页摘要，检查三份材料中的“人次”和“人数”是否混用。逐处标明统计时段和来源。无法从现有材料换算时，保留原值并说明原因。

### 接续上次修订

> $report-iterate 沿用上次的审阅记录继续修订。我手动改过第二节，请先比较版本并保留手改内容。对冲突处列出两版原句，继续处理其余问题。最后列出已完成、待核实和未检查的部分。

## 自动迭代何时结束

每轮复审会回到原文，检查问题是否解决、关联部分是否同步，以及改动有没有引入新问题。例如，把正文中的“人数”改为“人次”后，还要核对摘要、图注和结论能否沿用原来的说法。

当约定范围已覆盖、有依据的修改已完成、复审没有发现需要继续处理的新问题时，结束迭代。缺少证据的判断会标为待核。遇到工具限制时，记录未完成的检查和接续位置。

## 环境与依赖

| 使用场景 | 需要准备 |
| --- | --- |
| 审阅文本、整理意见 | Codex 和可读取的稿件。普通文本审阅无需安装 Word |
| 多方独立审读、外部证据核验 | 相应的子代理、联网检索或资料访问能力 |
| 使用随附脚本检查 DOCX、批量修改与恢复 | Python 3.10 或更高版本，安装 `lxml`，可运行 `python -m pip install lxml` |
| 更新 Word 目录和域、核对实际分页 | Windows、桌面版 Microsoft Word 和 PowerShell 7 |

Python 工具负责执行和恢复文档修改。稿件的论证、证据与修改效果由 Codex 按审阅流程判断。仅完成文件结构检查时，实际分页和域更新仍需在 Word 中验证。

## 详细指南与版本

- [审读与改写](references/editorial.md) · [自动审查循环](references/autonomous-review.md) · [调研与路线探索](references/research-and-ideas.md)
- [Word 操作与恢复](references/runtime.md) · [项目配置空白模板](references/project-profile.md)
- **v2.5** 审阅时自动应用 `reader-first-writing`。优先使用已安装的同名技能，也可直接使用[随包写作指南](references/reader-first-writing.md)，无需另行安装。
- **v2.4** 新增[工程方法论文的论证与验证](references/engineering-papers.md)，涵盖对照设计、图表解释和成稿复核。

## 相关技能

- [report-iterate](SKILL.md)（本技能） 系统审阅、改稿和复审
- [reader-first-writing](https://github.com/UDONWei/reader-first-writing) 按目标读者组织文章和改写段落
- [academic-search](https://github.com/UDONWei/academic-search) 检索中英文论文并核对题录
