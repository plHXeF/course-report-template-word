# 课程格式和验收

## 默认格式的依据

默认格式根据中国地质大学（北京）的《博士学位论文书写指南》和《博士学位论文模板》（均为 2021 年修订）提炼。Word 原件的版心上、左 25 mm，下、右 20 mm，页眉页脚距边缘 15 mm。保留 A4 纸、宋体小四和 Times New Roman、正文两端对齐及两字符缩进、1.5 倍行距、黑体标题、图下表上题注、右侧公式编号、页脚居中页码。一级、二级、三级、四级标题为 22、16、14、12 pt。图表题注和参考文献 10.5 pt。

课程版默认连续排章，不使用学校或学位标识，封面、摘要、目录和正文页眉按需添加。题注使用分章编号，也支持连续编号。封面独立分节且隐藏页码。有摘要或目录时将其作为前置部分独立编号，正文另从阿拉伯数字 1 开始。默认页码方式沿用学位论文指南的阿拉伯数字；可按课程要求将前置部分改为罗马数字。表格默认使用三线表。正文引用默认使用原指南指定的 GB/T 7714-2015 顺序编码上标样式。内置 [CSL 文件](../assets/gb-t-7714-2015.csl) 来自 [CSL Styles](https://github.com/citation-style-language/styles/blob/master/china-national-standard-gb-t-7714-2015-numeric.csl)，署名和许可证保留在文件内。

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

## Word 渲染与交付

在 Skill 目录下用 PowerShell 调用。`-UpdatedDocx` 可选，指定时将更新目录后的副本保存到不同的路径，输入文件保持可复用。

```powershell
& ./scripts/preview-word.ps1 -Document build/report.docx -Pdf build/preview.pdf -UpdatedDocx build/final.docx
python scripts/report.py check build/final.docx --source assets/demo/report.md --json
```

非 Windows 环境可预览 DOCX 并在可用的 Word 环境中更新目录、检查最终分页。结构检查会验证尺寸、使用中的样式和直接格式、表边线与宽度、题注、页码和目录域、内部链接及可选的源稿结构。它不执行 Word 排版；检查 PDF 或 Word 的分页视图，确认标题及图表题注没有悬空，目录页码对应实际页面，字体、数学符号和长表无溢出。字体、课程引用规范、报告内容和分页仍须按本次作业核对。
