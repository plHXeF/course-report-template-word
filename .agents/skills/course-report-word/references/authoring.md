# Markdown 写法

## 文件和元数据

在 UTF-8 Markdown 文件开头填写 `title`，可填写 `subtitle`、`course`、`author`、`date`。独立封面还可显示 `report-type`、`student-id`、`department`、`major` 和 `instructor`。`cover` 和 `toc` 接受 YAML 布尔值，覆盖报告配置中的默认值。`running-header` 有值时生成正文通用页眉。`toc-title` 可改目录标题。`bibliography` 接受一个本地 `.bib` 文件或一组本地文件，`csl` 可指定课程要求的本地样式。相对路径基于 Markdown 所在目录。交付前将起稿文件里的占位内容替换为报告要用的信息。

标题使用 `#` 至 `####`，由生成器编号。`.unnumbered` 可供参考文献和附录等标题使用。用 `# 计算结果 {.new-page}` 可让指定标题从新一页开始。可读的显式 ID 支持跨章节链接，如 `# 实验方法 {#methods}` 和 `[实验方法](#methods)`。

## 摘要和正文元素

摘要块位于正文之前，默认标题为“摘 要”。启用目录时，更新 Word 的整个目录即可纳入摘要条目。可在文末加入不编号的参考文献和附录标题。

```markdown
::: {.abstract title="摘 要"}
这里写摘要。

**关键词：** 误差分析，有限差分
:::
```

使用本地 PNG 或 JPEG。独立一段的图片会生成原生图题，括号内文字用于图题和图片替代文字；可用 `{width=108mm}` 控制适合版心的大小。有编号的表在表格上方输出原生表题。图、表与公式可用空链接自动填写当前编号，也可手写链接文字。

```markdown
结果见 [](#fig-errors)、[](#tbl-errors) 与 [](#eq-error)。

![误差与步长的关系](images/errors.png){#fig-errors width=108mm}

::: {#tbl-errors}
| 步长 | 误差 |
|----:|----:|
| 0.1 | 0.04 |

: 各步长对应的误差
:::

::: {custom-style="Report Note"}
数据来源　实验记录
:::

::: {#eq-error .equation}
$$
e_h=\lvert D_h f(x)-f'(x)\rvert.
$$
:::
```

公式正文用 `$...$`，不编号的独立公式用 `$$...$$`。编号公式块内放一个独立公式；长公式在 Word 中复查与右侧编号的间距。算法可用列表或 `text` 代码块写伪代码，程序用带语言标记的围栏代码块。图表和公式的编号及交叉链接由源稿生成，调整顺序后重新运行构建。

使用 Pandoc 引用，如 `[@author2020]`。如需指定文献位置，把空的 `::: {#refs}` 块放在 `# 参考文献 {.unnumbered}` 下方。没有指定位置时 Pandoc 会追加参考文献。按课程要求检查引用样式和文献条目的完整性。

## 从 LaTeX 迁移

可用下面的命令起草迁移稿，在原报告副本中运行。

```sh
pandoc -f latex -t markdown --wrap=none main.tex -o report.md
```

按语义复核丢失的宏、复杂表格、图片、引用和公式，尤其是 `\includegraphics`、`\label`、`\ref`、算法环境和自定义命令。将残留的 TeX 排版块替换为标题、题注、编号公式块或代码块。PNG 图使用清晰的输出分辨率，调整图宽后用 Word 检查可读性。
