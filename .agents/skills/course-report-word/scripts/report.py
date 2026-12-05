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
from layout import finish, make_reference
from ooxml import Package
from profile import ASSETS, load_profile
from source import MARKDOWN, node, prepare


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


def build(pandoc, source, profile, output, custom_profile):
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
        if problems:
            return problems
        ready = directory / "ready.docx"
        package.write(ready)
        ready.replace(output)
    return []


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
    checker = commands.add_parser("check", parents=[shared], help="检查 DOCX，可选地与源稿对照")
    checker.add_argument("document")
    checker.add_argument("--source")
    linter = commands.add_parser("lint", parents=[shared], help="生成之前检查 Markdown")
    linter.add_argument("source")
    ref = commands.add_parser("reference", parents=[shared], help="生成 Pandoc reference.docx")
    ref.add_argument("-o", "--output", required=True)
    args = parser.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    problems = []
    output = None
    try:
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
            problems = build(pandoc, source, profile, output, args.profile is not None)
        elif not problems and args.command == "check":
            problems = audit(Package(args.document), profile, source)
        elif args.command == "reference":
            output = output_path(args.output)
            output.parent.mkdir(parents=True, exist_ok=True)
            with TemporaryDirectory(prefix=".report-", dir=output.parent) as directory:
                ready = Path(directory) / "reference.docx"
                reference(pandoc, profile).write(ready)
                ready.replace(output)
    except (OSError, ValueError, RuntimeError, KeyError, BadZipFile, XMLSyntaxError) as error:
        problems = [{"code": "WORKFLOW", "location": args.command, "message": str(error)}]
    result = {"ok": not problems, "phase": args.command, "issues": problems}
    if output is not None and result["ok"]:
        result["output"] = str(output)
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    elif problems:
        for problem in problems:
            print(f"[{problem['code']}] {problem['location']} — {problem['message']}")
    else:
        print(f"{args.command} 通过" + (f" — {output}" if output else ""))
    return int(bool(problems))


if __name__ == "__main__":
    raise SystemExit(main())
