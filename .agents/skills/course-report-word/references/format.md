# 课程格式和验收

## 默认格式的依据

默认格式根据中国地质大学（北京）的《博士学位论文书写指南》和《博士学位论文模板》（均为 2021 年修订）提炼。Word 原件的版心上、左 25 mm，下、右 20 mm，页眉页脚距边缘 15 mm。保留 A4 纸、宋体小四和 Times New Roman、正文两端对齐及两字符缩进、1.5 倍行距、黑体标题、图下表上题注、右侧公式编号、页脚居中页码。一级、二级、三级、四级标题为 22、16、14、12 pt。图表题注和参考文献 10.5 pt。

课程版默认连续排章，封面、摘要、目录和正文页眉按需添加。封面用独立分节和双列课程信息。正文页眉配细线。题注使用分章编号，也支持连续编号。封面隐藏页码。摘要和目录在前置部分从 1 连续编号，正文另从 1 开始。示例的目录是物理第 3 页，页脚为 2，因为它接在编号 1 的摘要后。默认沿用学位论文指南的阿拉伯数字，可按课程要求把前置部分改为罗马数字。表格默认使用三线表。正文引用默认使用原指南指定的 GB/T 7714-2015 顺序编码上标样式。内置 [CSL 文件](../assets/gb-t-7714-2015.csl) 来自 [CSL Styles](https://github.com/citation-style-language/styles/blob/master/china-national-standard-gb-t-7714-2015-numeric.csl)，署名和许可证保留在文件内。

## 覆盖课程要求

[默认配置](../assets/profile.json) 列出了全部可覆盖项。配置只写差异，未填写的属性沿用默认值。尺寸单位为毫米，字号单位为 pt，行距用倍数，首行缩进用字符数。以下配置仅为演示。

```json
{
  "page": {"left_mm": 30, "right_mm": 25},
  "text": {"size_pt": 12, "line_multiple": 1.25},
  "report": {"toc": true, "toc_depth": 2, "front_number_format": "upperRoman", "object_numbering": "continuous"}
}
```

`table_style` 可选 `three-line` 或 `grid`。`number_headings` 控制标题编号，`chapter_page_break` 让首章之后的一级标题另起页；`page_numbers` 控制页脚页码。`object_numbering` 可选 `chapter` 或 `continuous`。类别独立计数，正文第一章之前的对象用连续编号。课程只要求可编辑内容时，直接输出 `.docx`。`reference` 子命令能按配置再生成 Pandoc 样式包，默认版已放在 `assets/reference.docx`。单独使用 `pandoc --reference-doc` 会继承样式和纸张等属性；分节、题注编号、正文标记和内容验收由本 Skill 的 `build` 实现。

## 直接微调 Word

用 `build --draft` 写出可供修改的初稿。生成成功但 DOCX 有格式错误时，命令仍返回非零退出码并保存初稿，JSON 中的 `output` 是本次生成的路径。源稿错误或 Pandoc 写入失败会终止构建。常规 `build` 仍以格式检查通过为输出条件。

保留初稿并在另一个路径生成副本。每轮先运行 `check --json`，使用诊断中的 `正文段落 N` 或 `表格 N` 定位。下面的编号和文字仅演示 JSON 写法，按当前文档的诊断替换。`contains` 可确认段落或表题文字，避免对过期编号应用修订。

```json
[
  {"paragraph": 18, "contains": "实验比较", "clear": ["spacing", "indent", "font", "size"]},
  {"paragraph": 26, "contains": "收敛阶估计", "page_break_before": true},
  {"paragraph": 30, "image_width_mm": 108},
  {"table": 1, "contains": "不同步长", "restore": true}
]
```

```sh
python scripts/report.py patch build/draft.docx --edits build/edits.json -o build/revised.docx --json
```

段落支持 `style`（现有 Word 段落样式名或 ID）、`keep_next`、`keep_lines`、`page_break_before` 和 `image_width_mm`。`clear` 支持 `spacing`、`indent`、`alignment`、`font`、`size`、`color`。图片等比例缩放，表格 `restore` 按课程配置恢复网格宽度和表线。`patch` 核对内容并保留仍有格式诊断的副本供下一轮修订。连续调整时，使用刚复检过的副本和它的诊断编号。

## Word 渲染与交付

在 Skill 目录下用 PowerShell 调用。`-UpdatedDocx` 保存更新目录后的副本，`-LayoutJson` 用于同时测量该副本在 Word 中的实际分页。为了匹配分页报告与文件版本，使用 `-LayoutJson` 时需同时提供 `-UpdatedDocx`。

```powershell
& ./scripts/preview-word.ps1 -Document build/revised.docx -Pdf build/preview.pdf -UpdatedDocx build/final.docx -LayoutJson build/layout.json
python scripts/report.py check build/final.docx --final --baseline build/draft.docx --source assets/demo/report.md --layout build/layout.json --report build/precheck.md --json
```

预检采用分级诊断。`ERROR` 阻止通过，`WARN` 提示复核。`--report` 输出 Markdown，`--json` 保留机器可读结果。`--baseline` 对照正文和注释的文字、原生公式、图片、表格结构和链接。`--final` 要求保留的初稿与最终 DOCX 的新鲜分页报告。分页检查核对 Word 分节和目录页码、题注与图表是否同页，并测量表格宽度和编号公式的位置。预检设计参考了 [cugb-doctoral-thesis-format](https://github.com/keros68/cugb-doctoral-thesis-format)。

有进一步排版调整时，用更新后的副本重新导出分页 JSON。初稿已经满足格式时，可直接用初稿生成交付副本。最后查看每页，检查字体回退、复杂公式、长表以及图注的可读性。没有桌面 Word 时可以完成结构和内容对照，并注明 Word 分页验收待完成。
