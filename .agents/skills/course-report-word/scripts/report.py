"""Build a Chinese Word course report and validate the result."""

import argparse
from io import BytesIO
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError

from check import audit
from content import audit_content
from layout import finish, make_reference
from ooxml import Package
from patch_docx import apply_edits
from profile import ASSETS, load_profile
from source import MARKDOWN, node, prepare
from word_layout import audit_word_layout


def has_errors(issues):
    return any(issue.get("severity", "ERROR") == "ERROR" for issue in issues)


def write_report(path, result):
    status = "通过" if result["ok"] else "未通过"
    lines = ["# Word 格式预检", "", f"结构与格式检查结果：{status}。"]
    if result.get("final"):
        lines.append(f"交付验收结果：{status}。")
    if "word_layout" in result:
        layout = result["word_layout"]
        lines.extend(["", f"桌面 Word 测得 {layout['pages']} 页，核对了 {len(layout['toc_entries'])} 条目录、{len(layout['objects'])} 处图表题注和 {len(layout['equations'])} 个编号公式。", "",
                      "| 分节 | 物理起始页 | 显示页码起点 |", "| --- | --- | --- |"])
        for section in layout["sections"]:
            lines.append(f"| {section['section']} | {section['physical']} | {section['displayed']} |")
    else:
        lines.extend(["", "分页、页码和图表位置可用桌面 Word 渲染后复核。"])
    for issue in result["issues"]:
        lines.append(f"\n- **{issue['severity']} `{issue['code']}`** · {issue['location']} — {issue['message']}")
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")


def execute(pandoc, args, *, cwd=None, data=None):
    result = subprocess.run([pandoc, *args], cwd=cwd, input=data, capture_output=True, check=False)
    if result.returncode:
        message = result.stderr.decode("utf-8", errors="replace").strip()
        raise ValueError(message or f"Pandoc 退出码 {result.returncode}")
    return result.stdout


def pandoc_command(explicit):
    executable = str(Path(explicit).resolve()) if explicit else shutil.which("pandoc")
    if not executable:
        raise ValueError("找不到 Pandoc，请安装 3.8.2 或更新版本，或通过 --pandoc 指定可执行文件")
    version = execute(executable, ["--version"]).decode("utf-8", errors="replace").splitlines()[0]
    match = re.search(r"^pandoc(?:\.exe)?\s+(\d+)\.(\d+)(?:\.(\d+))?", version)
    if not match or tuple(int(part or 0) for part in match.groups()) < (3, 8, 2):
        raise ValueError(f"需要 Pandoc 3.8.2 或更新版本，当前为 {version}")
    return executable


def read_source(pandoc, input_, profile):
    path = Path(input_).resolve(strict=True)
    if path.suffix.lower() not in {".md", ".markdown"}:
        raise ValueError("源文件应为 .md 或 .markdown，请先将 LaTeX 正文迁移为 Markdown")
    data = execute(pandoc, [path.name, "--from", MARKDOWN, "--to=json", "--fail-if-warnings"], cwd=path.parent)
    return prepare(json.loads(data), path, profile)


def output_path(name):
    output = Path(name).absolute()
    if output.suffix.lower() != ".docx" or output.is_symlink():
        raise ValueError("输出路径须为 .docx 文件")
    return output


def reference(pandoc, profile):
    raw = execute(pandoc, ["--print-default-data-file=reference.docx"])
    package = Package(BytesIO(raw))
    make_reference(package, profile)
    return package


def write_docx(package, output):
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".report-", dir=output.parent) as directory:
        ready = Path(directory) / "ready.docx"
        package.write(ready)
        ready.replace(output)


def build(pandoc, source, profile, output, custom_profile, *, draft=False):
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".report-", dir=output.parent) as directory:
        directory = Path(directory)
        ref = ASSETS / "reference.docx"
        if custom_profile or not ref.exists():
            ref = directory / "reference.docx"
            reference(pandoc, profile).write(ref)
        stage = directory / "pandoc.docx"
        arguments = ["--from=json", "--to=docx", "--standalone", "--fail-if-warnings", "--syntax-highlighting=none",
                     "--reference-doc", str(ref), "--output", str(stage)]
        if profile["report"]["number_headings"]:
            arguments.append("--number-sections")
        if source.toc:
            arguments.extend(["--toc", "--toc-depth", str(profile["report"]["toc_depth"])])
        meta = source.ast["meta"]
        csl = meta.get("csl", {}).get("c")
        if not csl:
            meta.pop("csl", None)
        if any(key in meta for key in ("bibliography", "references", "nocite")):
            arguments.append("--citeproc")
            if not csl:
                meta["csl"] = node("MetaString", str(ASSETS / "gb-t-7714-2015.csl"))
        execute(pandoc, arguments, cwd=source.path.parent, data=json.dumps(source.ast, ensure_ascii=False).encode("utf-8"))
        package = Package(stage)
        finish(package, profile, source)
        problems = audit(package, profile, source)
        if has_errors(problems) and not draft:
            return problems, False
        ready = directory / "ready.docx"
        package.write(ready)
        ready.replace(output)
    return problems, True


def distinct_path(output, inputs):
    for name in inputs:
        if not name:
            continue
        target = Path(name)
        if output.resolve() == target.resolve() or (output.exists() and target.exists() and output.samefile(target)):
            raise ValueError("输出路径必须与输入文件不同")


def final_requirements(args):
    issues = []
    for present, code, message in (
        (args.baseline, "FINAL_BASELINE", "交付验收需要 --baseline 指定原始 Word 初稿"),
        (args.layout, "FINAL_LAYOUT", "交付验收需要 --layout 指定最终 DOCX 的桌面 Word 分页报告"),
    ):
        if not present:
            issues.append({"code": code, "location": "交付验收", "message": message, "severity": "ERROR"})
    return issues


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    shared = argparse.ArgumentParser(add_help=False)
    shared.add_argument("--profile", help="课程格式 JSON 覆盖项")
    shared.add_argument("--pandoc", help="Pandoc 可执行文件路径")
    shared.add_argument("--json", action="store_true", help="输出可机器读取的诊断")
    commands = parser.add_subparsers(dest="command", required=True)
    builder = commands.add_parser("build", parents=[shared], help="检查、生成并验证 DOCX")
    builder.add_argument("source")
    builder.add_argument("-o", "--output", required=True)
    builder.add_argument("--draft", action="store_true", help="保存可微调的初稿，即使 DOCX 格式检查未通过")
    patcher = commands.add_parser("patch", parents=[shared], help="将明确的 Python 格式微调应用到 DOCX 副本")
    patcher.add_argument("document")
    patcher.add_argument("--edits", required=True, help="JSON 微调清单")
    patcher.add_argument("-o", "--output", required=True)
    checker = commands.add_parser("check", parents=[shared], help="检查 DOCX，可选地与源稿对照")
    checker.add_argument("document")
    checker.add_argument("--source")
    checker.add_argument("--layout", help="preview-word.ps1 为该 DOCX 导出的 Word 分页 JSON")
    checker.add_argument("--baseline", help="与原始 DOCX 的文字、公式、图表和链接对照")
    checker.add_argument("--final", action="store_true", help="验收交付版，要求初稿对照和最终 Word 分页报告")
    checker.add_argument("--report", help="保存方便人工复核的 Markdown 预检报告")
    linter = commands.add_parser("lint", parents=[shared], help="生成之前检查 Markdown")
    linter.add_argument("source")
    ref = commands.add_parser("reference", parents=[shared], help="生成 Pandoc reference.docx")
    ref.add_argument("-o", "--output", required=True)
    args = parser.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    problems = []
    output = None
    written = False
    layout = None
    try:
        if args.command == "check" and args.report:
            path = Path(args.report)
            if path.suffix.lower() != ".md":
                raise ValueError("预检报告须使用 .md 路径")
            distinct_path(path, (args.document, args.source, args.profile, args.layout, args.baseline))
        profile = load_profile(args.profile)
        if args.command in {"build", "lint", "reference"} or args.command == "check" and args.source:
            pandoc = pandoc_command(args.pandoc)
        if args.command in {"build", "lint", "check"} and args.source:
            source = read_source(pandoc, args.source, profile)
            problems = source.problems
        else:
            source = None
        if not problems and args.command == "build":
            output = output_path(args.output)
            problems, written = build(pandoc, source, profile, output, args.profile is not None, draft=args.draft)
        elif args.command == "patch":
            output = output_path(args.output)
            distinct_path(output, (args.document, args.edits, args.profile))
            candidate = apply_edits(Package(args.document), args.edits, profile)
            problems = audit(candidate, profile)
            write_docx(candidate, output)
            written = True
        elif not problems and args.command == "check":
            package = Package(args.document)
            problems = audit(package, profile, source, final=args.final)
            if args.baseline:
                distinct_path(Path(args.document), (args.baseline,))
                problems.extend(audit_content(Package(args.baseline), package))
            if args.layout:
                findings, layout = audit_word_layout(args.layout, args.document, package, final=args.final)
                problems.extend(findings)
            if args.final:
                problems.extend(final_requirements(args))
        elif args.command == "reference":
            output = output_path(args.output)
            write_docx(reference(pandoc, profile), output)
            written = True
    except (OSError, ValueError, RuntimeError, KeyError, TypeError, BadZipFile, XMLSyntaxError) as error:
        problems.append({"code": "WORKFLOW", "location": args.command, "message": str(error)})
    for problem in problems:
        problem.setdefault("severity", "ERROR")
    result = {"ok": not has_errors(problems), "phase": args.command, "issues": problems}
    if args.command == "check" and args.final:
        result["final"] = True
    if layout is not None:
        result["word_layout"] = layout
    if args.command == "check" and args.report and not any(problem["code"] == "WORKFLOW" for problem in problems):
        try:
            write_report(args.report, result)
        except OSError as error:
            problems.append({"code": "WORKFLOW", "location": args.report, "message": str(error), "severity": "ERROR"})
            result["ok"] = False
    if written:
        result["output"] = str(output)
        if args.command == "patch" or args.command == "build" and args.draft:
            result["draft"] = True
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        for problem in problems:
            print(f"[{problem['severity']} {problem['code']}] {problem['location']} — {problem['message']}")
        if result["ok"]:
            print(f"{args.command} 通过" + (f" — {output}" if output else ""))
        elif written:
            print(f"已保留待修订的 DOCX — {output}")
    return int(not result["ok"])


if __name__ == "__main__":
    raise SystemExit(main())
