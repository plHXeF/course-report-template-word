---
name: course-report-word
description: 根据课程要求编写、迁移或验收中文课程论文、实验报告、大作业的可编辑 Word DOCX。适用于 Pandoc Markdown 与 LaTeX 公式、中文学术版式、Word 目录、图表题注和格式诊断。
---

# 中文课程报告 DOCX

1. 先读本次课程说明和用户提供的 Word 样稿。有明确规定时，用课程规定覆盖本 Skill 的默认值。保留原材料，按实际作业要求决定封面、摘要、目录和页眉。把字型、页边距、页码、目录层数等格式差异写入本次任务的 JSON 配置，支持字段见 [格式配置](references/format.md)。课程规定超出配置表达范围时，在脚本中落实对应规则或用 Word 处理相应项目，并在交付时说明如何复核。
2. 在报告工作目录存放 Markdown 源稿和本地图片、参考文献等资源。可复制 [起稿文件](assets/starter.md)，也可按 [样例](assets/demo/report.md) 编排。已有 `.tex` 时先迁移正文并逐项核对公式、插图和引用。语法和迁移方法见 [Markdown 写法](references/authoring.md)。脚本路径相对本 Skill 目录，报告资源路径相对源文件。
3. 使用 Python 3.10+、`lxml` 和 Pandoc 3.8.2+。确认所需字体在交付环境中可用。以下命令从 Skill 目录示例运行，使用绝对路径可在任意目录运行。需要课程配置时，在 `build` 和 `check` 都传 `--profile 路径`，Pandoc 未在 PATH 时传 `--pandoc 路径`。

   ```sh
   python scripts/report.py build assets/demo/report.md -o build/report.docx --json
   python scripts/report.py check build/report.docx --source assets/demo/report.md --json
   ```

4. `SRC_` 问题回 Markdown、配置或资源文件修正，`DOC_` 问题根据定位复核实际 Word 结构与课程要求。遇到可重复的生成问题，优先改生成规则并重新构建。`--json` 提供问题代码、级别、位置和原因。`ERROR` 阻止通过，`WARN` 提示复核。
5. 用 Word 或可用的文档渲染器检查最终版本的每一页。Windows 有桌面 Word 时用 [预览脚本](references/format.md#word-渲染与交付) 更新整个目录，生成 PDF、DOCX 副本和可选分页 JSON。用 `check --layout` 复核更新后的 DOCX，核对封面分节、实际目录页码和图表题注是否同页。再从预览确认公式、表格宽度和字体显示。说明交付件中仍需人工复核的项目。预览图和中间产物可放在 `build/` 或临时目录。
