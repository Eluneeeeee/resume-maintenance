"""Generate a reviewed one-page resume or verify a matching DOCX/PDF pair."""
import argparse
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from zipfile import BadZipFile, ZipFile

from docx import Document
from docx.oxml.ns import qn
from docx.opc.exceptions import PackageNotFoundError

from layout import render


INTERNAL = re.compile(
    r"内部访谈|不投递|待补充|待核实项|待本人|占位符|【待|\{\{|\[TODO\]|"
    r"\b(?:do not submit|internal only|placeholder|TBD)\b", re.I
)


def require(value, message):
    if not value:
        raise ValueError(message)


def compact(text):
    return re.sub(r"[\s\u200b\u00ad\ufeff]+", "", unicodedata.normalize("NFKC", text))


def validate(data):
    """Validate a public brief. Never copy arbitrary extra fields into a document."""
    def field(value, key, optional=False):
        require(isinstance(value, str) and (optional or value.strip()), f"缺少文字字段 {key}")
        require(not any(ord(c) < 32 for c in value), f"{key} 只能使用单行文字")
        require(not INTERNAL.search(value), f"{key} 包含内部备注或占位符")

    def rows(values, key, width):
        require(isinstance(values, list) and values, f"{key} 应为非空数组")
        for i, row in enumerate(values):
            require(isinstance(row, list) and len(row) == width, f"{key}[{i}] 应有 {width} 项")
            yield row

    require(isinstance(data, dict), "简历需要 JSON 对象")
    require(data.get("language") in ("zh", "en"), "language 只能为 zh 或 en")
    for key in ("name", "headline", "contact", "summary"):
        field(data.get(key), key)
    if "sections" in data:
        require(isinstance(data["sections"], list) and len(data["sections"]) == 4,
                "sections 需要四个栏目名")
        for label in data["sections"]:
            field(label, "sections")
    for key, width in (("education", 3), ("skills", 2)):
        for row in rows(data.get(key), key, width):
            for value in row:
                field(value, key)
    entries = list(rows(data.get("projects"), "projects", 4))
    if data.get("internship") is not None:
        entries.extend(rows([data["internship"]], "internship", 4))
    for title, duty, date, details in entries:
        field(title, "项目或机构")
        field(duty, "职责")
        field(date, "时间", optional=True)
        for label, text in rows(details, "要点", 2):
            field(label, "要点标题")
            field(text, "要点正文")


def run(exe, *args):
    """Use argument lists and a stable locale. Never interpolate user data into a shell."""
    try:
        return subprocess.run(
            [exe, *args], check=True, timeout=90, capture_output=True,
            env={**os.environ, "LC_ALL": "C"}
        ).stdout.decode("utf-8", errors="replace")
    except FileNotFoundError:
        raise ValueError(f"找不到 {exe}，请检查 README 的系统依赖") from None
    except subprocess.CalledProcessError as error:
        raise ValueError(f"{exe} 执行失败，退出码 {error.returncode}") from None
    except subprocess.TimeoutExpired:
        raise ValueError(f"{exe} 执行超时") from None


def check_pair(path, role, expected=()):
    require(path.suffix.lower() == ".docx", "请提供 .docx 路径")
    pdf = path.with_suffix(".pdf")
    require(path.is_file() and pdf.is_file(), "请将同名 .docx 和 .pdf 保存在同一目录")
    with ZipFile(path) as z:
        require(not any(s.startswith(("word/comments", "word/embeddings/")) for s in z.namelist()),
                "请移除 Word 批注及嵌入文件")
    word = Document(path)
    require(not word.element.body.xpath(".//w:del|.//w:ins|.//w:vanish"),
            "请处理 Word 修订和隐藏文字")
    paragraphs = word.paragraphs
    require(len(paragraphs) >= 2 and compact(role) and
            compact(role).casefold() in compact(paragraphs[1].text).casefold(),
            "求职意向行未匹配目标岗位")
    # Paragraphs alone omit table cells. Iterate XML nodes in document order.
    text = "".join(el.text or "" for el in word.element.body.iter(qn("w:t")))
    require(not INTERNAL.search(text), "岗位版包含内部备注或占位符")
    body = compact(text)
    require(all(compact(s).casefold() in body.casefold() for s in expected),
            "缺少指定的核对项")
    info = run("pdfinfo", pdf)
    require(re.search(r"^Pages:\s+1\s*$", info, re.M), "PDF 超出一页，请精简内容后重试")
    size = re.search(r"^Page size:\s+([\d.]+) x ([\d.]+) pts", info, re.M)
    require(size and abs(float(size[1])-595.28) < 2 and abs(float(size[2])-841.89) < 2,
            "PDF 需要使用 A4 纵向纸张")
    content = run("pdftotext", "-raw", "-enc", "UTF-8", pdf, "-")
    require("�" not in content and body == compact(content),
            "Word 和 PDF 的正文或顺序不一致，请检查文件配对与字体")
    fonts = run("pdffonts", pdf).splitlines()[2:]
    require(fonts and all(len(row.split()) >= 5 and row.split()[-5] == "yes" for row in fonts),
            "PDF 存在未嵌入字体，请更换字体并重新导出")


def build(source, path, role, expected=(), proof=False):
    require(path.suffix == ".docx", "输出文件名须以 .docx 结尾")
    data = json.loads(source.read_text(encoding="utf-8-sig"))
    validate(data)
    path.parent.mkdir(parents=True, exist_ok=True)
    suffixes = [".docx", ".pdf"] + (["-color.png", "-mono.png"] if proof else [])
    outputs = [path.with_name(path.stem + ext) for ext in suffixes]
    require(not any(os.path.lexists(p) for p in outputs),
            "目标文件已存在，请更换输出目录或文件名")
    # Export and verify in an isolated folder. A failed check leaves no final files.
    with tempfile.TemporaryDirectory(dir=path.parent) as directory:
        root = Path(directory).resolve()
        draft = root / "resume.docx"
        render(data, draft)
        run("soffice", "-env:UserInstallation=" + (root/"profile").as_uri(),
            "--headless", "--convert-to", "pdf", "--outdir", root, draft)
        check_pair(draft, role, expected)
        if proof:
            for tag, flags in (("color", []), ("mono", ["-gray"])):
                run("pdftoppm", "-png", "-singlefile", "-r", "120", *flags,
                    draft.with_suffix(".pdf"), root / ("resume-" + tag))
        written = []
        try:
            for suffix, target in zip(suffixes, outputs):
                with (root / ("resume" + suffix)).open("rb") as src, target.open("xb") as dst:
                    written.append(target)
                    shutil.copyfileobj(src, dst)
        except Exception:
            for target in written:
                target.unlink(missing_ok=True)
            raise


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="action", required=True)
    new = commands.add_parser("build", help="Generate DOCX and PDF from a reviewed JSON brief")
    new.add_argument("brief", type=Path)
    new.add_argument("-o", "--output", type=Path, required=True, help="New .docx path")
    new.add_argument("--proof", action="store_true", help="Add colour and grayscale PNGs")
    verify = commands.add_parser("check", help="Check an existing DOCX and matching PDF")
    verify.add_argument("docx", type=Path)
    for cmd in (new, verify):
        cmd.add_argument("--role", required=True, help="Target job title from the job listing")
        cmd.add_argument("--expect", action="append", default=[], help="Required text, repeatable")
    args = parser.parse_args()
    if args.action == "build":
        build(args.brief, args.output, args.role, args.expect, args.proof)
    else:
        check_pair(args.docx, args.role, args.expect)
    print("OK  1 × A4  |  role matched  |  DOCX/PDF text matched  |  fonts embedded")


if __name__ == "__main__":
    try:
        main()
    except (ValueError, OSError, BadZipFile, PackageNotFoundError, KeyError) as error:
        sys.exit(f"ERROR  {error}")
