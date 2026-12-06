# 中文课程报告 Word Skill

## 适配 Agent 工作流

用 Markdown 写正文、用 LaTeX 写公式，再生成可编辑的 Word 初稿。Agent 根据检查结果，用 Python 直接微调 Word 副本，然后更新目录、渲染并复检。适用于课程论文、实验报告、大作业和课程设计。

### 一句话让 Agent 用模板生成报告

```text
用 https://github.com/plHXeF/course-report-template-word 的 course-report-word Skill，把我提供的材料写成《课程名称》的〈报告题目〉，以课程附件为格式依据，生成可编辑的 Word，修正格式检查发现的问题，并检查目录和分页后交付 DOCX 与 Markdown 源稿。
```

在 Codex 中打开本仓库可直接调用 `$course-report-word`。在其他项目中，将完整的 `.agents/skills/course-report-word` 目录放到该项目的 `.agents/skills/`。其他 Agent 可以读取同一份 [SKILL.md](.agents/skills/course-report-word/SKILL.md) 执行构建和检查。

### Skill 工作流程

```mermaid
flowchart TD
    accTitle: Word 课程报告的生成和验收流程
    accDescr: Agent 参考课程要求和模板生成 Word 初稿。格式有问题时，用 Python 微调 Word 副本，重新渲染和检查。

    inputs(["课程要求 · 材料 · 参考模板"]):::start
    draft["Agent 起草 Markdown<br/>公式采用 LaTeX"]:::process
    build["Pandoc 套用参考样式<br/>保留 Word 初稿"]:::process
    verify{"格式、内容保真与<br/>Word 分页通过？"}:::decision
    revise["Agent 用 Python 微调 Word 副本"]:::revision
    deliver(["交付 DOCX 与 Markdown"]):::done

    inputs --> draft --> build --> verify
    verify -->|有问题| revise
    revise -->|重新渲染并检查| verify
    verify -->|通过| deliver

    classDef start fill:#93D1B7,stroke:#2C9B9F,color:#142F32
    classDef process fill:#EAF7F6,stroke:#42B5A2,color:#142F32
    classDef decision fill:#E5B56C,stroke:#886831,color:#2F2617
    classDef revision fill:#E78D70,stroke:#A94E37,color:#341F19
    classDef done fill:#586A8A,stroke:#789EBF,color:#FFFFFF
    linkStyle 3,4 stroke:#C26C51,stroke-width:2px
```

## 模板效果

截图来自桌面 Word 渲染的[有限差分实验报告](.agents/skills/course-report-word/assets/demo/report.md)。示例采用双列封面信息、带摘要条目的三级自动目录和带细线的正文页眉。正文采用 A4、宋体小四、1.5 倍行距、首行缩进两字和黑体标题。封面独立且不显示页码，中文摘要标 1、目录标 2，正文重新从 1 起编。

| 封面 | 中文摘要 |
| --- | --- |
| <a href="docs/screenshots/cover.png"><img src="docs/screenshots/cover.png" alt="有限差分实验报告封面，课程和作者信息分两列排列，无页码" width="350"></a> | <a href="docs/screenshots/abstract.png"><img src="docs/screenshots/abstract.png" alt="中文摘要和关键词，页脚从 1 开始" width="350"></a> |
| **自动目录** | **正文与编号公式** |
| <a href="docs/screenshots/toc.png"><img src="docs/screenshots/toc.png" alt="Word 三级目录，包含中文摘要和正文页码，目录页脚标 2" width="350"></a> | <a href="docs/screenshots/body.png"><img src="docs/screenshots/body.png" alt="带页眉细线的宋体正文、居中公式和右侧编号，正文页码从 1 开始" width="350"></a> |
| **三线表与实验曲线** | **结论、参考文献与附录** |
| <a href="docs/screenshots/figure.png"><img src="docs/screenshots/figure.png" alt="表题居上的三线表及图题居下的实验曲线" width="350"></a> | <a href="docs/screenshots/appendix.png"><img src="docs/screenshots/appendix.png" alt="课程实验结论、参考文献和 Python 代码附录" width="350"></a> |

### 排版细节

| 目录层级与页码 | 可编辑公式与右侧编号 |
| --- | --- |
| <a href="docs/screenshots/toc-detail.png"><img src="docs/screenshots/toc-detail.png" alt="目录局部，含中文摘要、三级标题、点引导线和右对齐页码" width="390"></a> | <a href="docs/screenshots/equation-detail.png"><img src="docs/screenshots/equation-detail.png" alt="正文局部，含居中的分式和右对齐的公式编号" width="390"></a> |
| **三线表与表注** | **实验曲线与图题** |
| <a href="docs/screenshots/table-detail.png"><img src="docs/screenshots/table-detail.png" alt="完整三线表，含上方表题、右对齐数值和下方数据来源" width="390"></a> | <a href="docs/screenshots/figure-detail.png"><img src="docs/screenshots/figure-detail.png" alt="双对数实验曲线，含图例、坐标标注和位于下方的图题" width="390"></a> |

## 科研绘图配色

这里附带 LaTeX 版的三套原始科研绘图看板。每套包含分类色板、连续色板、发散色板和图表示例，可用于报告插图。 [原始配色目录](https://github.com/plHXeF/course-report-template/tree/0e1a0637f76045265deaf8b0624aa7fa48fa9d6c/plotcolor)

| 三月七 · 樱花冰晶 | 藿藿 · 绿青蓝 | 流萤 · 荧青余烬 |
| --- | --- | --- |
| <a href="plotcolor/march7_scientific_palette.png"><img src="plotcolor/march7_scientific_palette.png" alt="樱花冰晶科研绘图配色看板" width="260"></a> | <a href="plotcolor/huohuo_scientific_palette.png"><img src="plotcolor/huohuo_scientific_palette.png" alt="绿青蓝科研绘图配色看板" width="260"></a> | <a href="plotcolor/firefly_scientific_palette.png"><img src="plotcolor/firefly_scientific_palette.png" alt="荧青余烬科研绘图配色看板" width="260"></a> |
| [PDF](plotcolor/march7_scientific_palette.pdf) · [SVG](plotcolor/march7_scientific_palette.svg) | [PDF](plotcolor/huohuo_scientific_palette.pdf) · [SVG](plotcolor/huohuo_scientific_palette.svg) | [PDF](plotcolor/firefly_scientific_palette.pdf) · [SVG](plotcolor/firefly_scientific_palette.svg) |

| 配色 | 分类色值 |
| --- | --- |
| 樱花冰晶 | `#EBA5C4` `#D78DAE` `#B7A6DA` `#B5D3F1` `#79AEE4` `#7BC5C8` `#E5C29D` `#697DA7` |
| 绿青蓝 | `#CDE7C4` `#A8DFC7` `#7CD4C5` `#58C9CD` `#64BDD9` `#7CAFE4` `#96A8E8` `#B1B2EC` |
| 荧青余烬 | `#93D1B7` `#42B5A2` `#2C9B9F` `#73C5D5` `#789EBF` `#586A8A` `#E5B56C` `#E78D70` |

在 Matplotlib 中可用色彩循环为每条数据系列分配颜色，下面以荧青余烬为例。

```python
import matplotlib.pyplot as plt

plt.rcParams["axes.prop_cycle"] = plt.cycler(
    color=["#42B5A2", "#2C9B9F", "#73C5D5", "#E5B56C", "#E78D70"]
)
```

## 本地试跑

准备 Python 3.10+、`lxml` 和 Pandoc 3.8.2+。Windows 上的桌面 Word 可用于分页预览和目录更新。

```sh
python -m pip install lxml
cd .agents/skills/course-report-word
python scripts/report.py build assets/demo/report.md --draft -o ../../../build/draft.docx
python scripts/report.py check ../../../build/draft.docx --source assets/demo/report.md --json
```

用 `patch` 将局部调整写到新的 Word 副本。桌面 Word 可更新目录并导出分页报告，`check --final` 再把交付版与原始初稿和实际分页对照。 [直接微调 Word](.agents/skills/course-report-word/references/format.md#直接微调-word) · [Word 渲染和验收](.agents/skills/course-report-word/references/format.md#word-渲染与交付)

- [起稿文件](.agents/skills/course-report-word/assets/starter.md)
- [Markdown 写法](.agents/skills/course-report-word/references/authoring.md)
- [课程格式覆盖和 Word 预览](.agents/skills/course-report-word/references/format.md)

## 问题与建议

遇到生成报错、Word 排版异常，或有想支持的课程格式，欢迎提 Issue。反馈排版问题时，可以附上最小复现 Markdown、课程格式配置、`--json` 检查输出，以及 Pandoc 和 Word 的版本。 [提交 Issue](https://github.com/plHXeF/course-report-template-word/issues/new)
