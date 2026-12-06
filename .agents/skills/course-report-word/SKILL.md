---
name: course-report-word
description: 根据课程要求编写、迁移或验收中文课程论文、实验报告、大作业的可编辑 Word DOCX。适用于 Pandoc Markdown 与 LaTeX 公式、中文学术版式、Word 目录、图表题注和格式诊断。
---

# 中文课程报告 DOCX

1. 先读课程说明和用户提供的 Word 样稿。有明确规定时，用课程规定覆盖默认值。字型、页边距、页码、目录层数等全篇规则用本次任务的 JSON 配置，支持字段见 [格式配置](references/format.md)。
2. 在报告工作目录存放 Markdown 源稿和本地图片、参考文献等资源。可复制 [起稿文件](assets/starter.md)，也可按 [样例](assets/demo/report.md) 编排。已有 `.tex` 时先迁移正文并逐项核对公式、插图和引用。语法和迁移方法见 [Markdown 写法](references/authoring.md)。脚本路径相对本 Skill 目录，报告资源路径相对源文件。
3. 使用 Python 3.10+、`lxml` 和 Pandoc 3.8.2+。确认所需字体在交付环境中可用。以下命令从 Skill 目录示例运行，使用绝对路径可在任意目录运行。需要课程配置时，在 `build` 和 `check` 都传 `--profile 路径`，Pandoc 未在 PATH 时传 `--pandoc 路径`。

   ```sh
   python scripts/report.py build assets/demo/report.md --draft -o build/draft.docx --json
   python scripts/report.py check build/draft.docx --source assets/demo/report.md --json
   ```

4. 保留初稿。局部缩进、字体覆盖、图表尺寸和分页问题，依据诊断用 Python 微调 DOCX 副本，记录 [JSON 微调清单](references/format.md#直接微调-word) 并复检。`patch` 处理常见操作，超出清单能力的局部改动可用 Python 精确处理对应 OOXML。正文内容或全篇格式规则变动时，从 Markdown 和配置重建初稿。`--json` 提供代码、级别、位置和原因。`ERROR` 阻止通过，`WARN` 提示复核。
5. 用 [Word 预览脚本](references/format.md#word-渲染与交付) 更新目录并导出交付版、PDF 和分页 JSON。对交付版运行 `check --final --baseline 初稿 --layout 分页报告`，同时传入 `--source` 和使用的课程配置。按诊断继续微调 Word 副本，并重新测量改过的版本。预览每一页并处理仍需人工复核的项目。桌面 Word 不可用时可完成静态检查，交付时注明分页验收待完成。
