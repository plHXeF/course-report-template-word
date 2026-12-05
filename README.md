# 中文课程报告 Word Skill

在 Codex 打开本仓库即可使用 [`$course-report-word`](.agents/skills/course-report-word/SKILL.md)。在其他项目使用时，把完整的 `.agents/skills/course-report-word` 目录复制到该项目的 `.agents/skills/`，或者放到 Codex 用户技能目录。

给 Agent 的请求可以写成“用 `$course-report-word` 把这些材料做成《数值分析》课程实验报告，按附件格式生成 Word，更新目录并检查分页”。格式以课程要求为先，默认根据博士学位论文模板提炼，适用于中文课程论文、实验报告和大作业。

## 试跑

准备 Python 3.10+、`lxml` 和 Pandoc 3.8.2+。Windows 上的桌面 Word 可用于分页预览和目录更新。

```sh
python -m pip install lxml
cd .agents/skills/course-report-word
python scripts/report.py build assets/demo/report.md -o ../../../build/demo.docx
python scripts/report.py check ../../../build/demo.docx --source assets/demo/report.md --json
```

- [起稿文件](.agents/skills/course-report-word/assets/starter.md)
- [Markdown 写法](.agents/skills/course-report-word/references/authoring.md)
- [课程格式覆盖和 Word 预览](.agents/skills/course-report-word/references/format.md)
