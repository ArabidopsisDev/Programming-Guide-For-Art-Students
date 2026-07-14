from __future__ import annotations

import hashlib
import html
import json
import math
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timezone
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.document import Document as DocumentType
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from PIL import Image


SOURCE = Path(sys.argv[1])
OUT = Path(sys.argv[2])
JXR_DECODER = Path(sys.argv[3]) if len(sys.argv) > 3 and sys.argv[3] else None

FORMULAS = {
    "54530ed22898": {
        "label": "H = 1/2 gt²",
        "html": '<math display="block"><mi>H</mi><mo>=</mo><mfrac><mn>1</mn><mn>2</mn></mfrac><mi>g</mi><msup><mi>t</mi><mn>2</mn></msup></math>',
    },
    "bf9ce9a46eae": {
        "label": "g = 9.8 m/s²",
        "html": '<math display="block"><mi>g</mi><mo>=</mo><mn>9.8</mn><mspace width=".25em"/><mfrac><mi mathvariant="normal">m</mi><msup><mi mathvariant="normal">s</mi><mn>2</mn></msup></mfrac></math>',
    },
    "eb6d4cd61bb6": {
        "label": "¬(a ∧ b) ⇔ (¬a) ∨ (¬b)",
        "html": '<math display="block"><mo>¬</mo><mo>(</mo><mi>a</mi><mo>∧</mo><mi>b</mi><mo>)</mo><mo>⇔</mo><mo>(</mo><mo>¬</mo><mi>a</mi><mo>)</mo><mo>∨</mo><mo>(</mo><mo>¬</mo><mi>b</mi><mo>)</mo></math>',
    },
    "280c1a9c7f98": {
        "label": "f(x)=A cos(ωx+φ), g(x)=kx², h(x)=max{f(x),g(x)}",
        "html": '<math display="block"><mi>f</mi><mo>(</mo><mi>x</mi><mo>)</mo><mo>=</mo><mi>A</mi><mi mathvariant="normal">cos</mi><mo>(</mo><mi>ω</mi><mi>x</mi><mo>+</mo><mi>φ</mi><mo>)</mo><mo>,</mo><mspace width=".7em"/><mi>g</mi><mo>(</mo><mi>x</mi><mo>)</mo><mo>=</mo><mi>k</mi><msup><mi>x</mi><mn>2</mn></msup><mo>,</mo><mspace width=".7em"/><mi>h</mi><mo>(</mo><mi>x</mi><mo>)</mo><mo>=</mo><mi mathvariant="normal">max</mi><mo>{</mo><mi>f</mi><mo>(</mo><mi>x</mi><mo>)</mo><mo>,</mo><mi>g</mi><mo>(</mo><mi>x</mi><mo>)</mo><mo>}</mo></math>',
    },
}


@dataclass
class Section:
    slug: str
    filename: str
    label_zh: str
    label_en: str
    title_zh: str
    title_en: str
    summary_zh: str
    summary_en: str
    start: int
    end: int
    difficulty_zh: str
    difficulty_en: str
    exercise_time_zh: str
    exercise_time_en: str
    status: str = "published"
    skip_indices: set[int] = field(default_factory=set)
    blocks: list[dict] = field(default_factory=list)
    text_chars: int = 0
    code_blocks: int = 0
    data_tables: int = 0
    image_count: int = 0
    read_minutes: int = 0


SECTIONS = [
    Section(
        "preface", "preface.html", "前言", "Preface", "写在学习之前", "Before You Begin",
        "两句关于这本书的承诺：会讲得更细，也会更难。",
        "Two promises about this guide: it will go into more detail, and it will ask more of you.",
        12, 17, "热身", "Warm-up", "无习题", "No exercises", skip_indices={12},
    ),
    Section(
        "part-1", "part-1.html", "第一部分", "Part I", "纯粹", "Purity",
        "抛开花哨外壳，从控制台与程序本身开始，建立一条平滑、可坚持的学习曲线。",
        "Leave the decorative shell aside. Begin with the console and build a steady, sustainable learning curve.",
        22, 28, "热身", "Warm-up", "无习题", "No exercises", skip_indices={22, 23, 24},
    ),
    Section(
        "chapter-1", "chapter-1.html", "第一章", "Chapter 1", "编程其实就是输入和输出",
        "Programming Is Input and Output",
        "为“编程”祛魅：安装开发环境，认识 C# 项目结构、代码块、命名空间、类、函数与 .NET。",
        "Demystify programming by setting up the tools and meeting the basic structure of a C# program: blocks, namespaces, classes, functions, and .NET.",
        30, 72, "初识", "Getting started", "约 10 分钟", "About 10 min", skip_indices={30, 32, 33},
    ),
    Section(
        "chapter-2", "chapter-2.html", "第二章", "Chapter 2", "用变量和运算描绘世间万物",
        "Describe the World with Variables and Operations",
        "从数据类型与变量出发，进入输入、转换、运算符、布尔逻辑和小型控制台程序。",
        "Move from data types and variables to input, conversion, operators, Boolean logic, and small console programs.",
        74, 166, "入门", "Beginner", "约 45–60 分钟", "About 45–60 min", skip_indices={74, 76, 77},
    ),
    Section(
        "chapter-3", "chapter-3.html", "第三章", "Chapter 3", "流程控制是程序设计的心脏",
        "Flow Control Is the Heart of Programming",
        "通过 if、switch、while 与 for 控制程序路径，并用一组渐进练习完成从语句到小系统的跨越。",
        "Control a program's path with if, switch, while, and for, then bridge from individual statements to a small system through progressive exercises.",
        168, 258, "入门", "Beginner", "约 90–120 分钟", "About 90–120 min", skip_indices={168, 170, 171},
    ),
    Section(
        "project-1", "project-1.html", "项目实战一", "Project I", "项目实战一", "Practical Project I",
        "源稿中的项目章节尚待合并。本页保留原始占位信息，方便后续补稿。",
        "This project chapter is still awaiting its source content. The original placeholder is preserved for a future update.",
        261, 269, "综合练习", "Guided project", "待内容合并", "Awaiting content", status="draft", skip_indices={261, 263},
    ),
    Section(
        "chapter-4", "chapter-4.html", "第四章", "Chapter 4", "线性表和搜索算法：从一到无穷大",
        "Linear Lists and Search Algorithms: From One to Infinity",
        "从数组、列表、字符串处理走向链表与搜索思维。源稿在链表插入过程处暂止。",
        "Move from arrays, lists, and string processing toward linked lists and search-oriented thinking. The source currently stops during linked-list insertion.",
        270, 9999, "基础", "Foundational", "源稿尚未含章末习题", "No end-of-chapter exercises yet", status="draft", skip_indices={270, 272, 273},
    ),
]


def iter_block_items(parent: DocumentType | _Cell) -> Iterable[Paragraph | Table]:
    parent_elm = parent.element.body if isinstance(parent, DocumentType) else parent._tc
    for child in parent_elm.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)


def section_for_index(index: int) -> Section | None:
    for section in SECTIONS:
        if section.start <= index <= section.end:
            return section
    return None


def paragraph_text(paragraph: Paragraph) -> str:
    parts: list[str] = []
    excluded_ancestors = {
        qn("w:drawing"), qn("w:pict"), qn("w:txbxContent"),
    }
    for node in paragraph._p.iter():
        if node.tag in {qn("w:t"), qn("m:t")} and node.text:
            if any(ancestor.tag in excluded_ancestors for ancestor in node.iterancestors()):
                continue
            parts.append(node.text)
        elif node.tag == qn("w:tab"):
            parts.append("\t")
        elif node.tag in {qn("w:br"), qn("w:cr")}:
            parts.append("\n")
    return "".join(parts).strip()


def linked_text(text: str) -> str:
    escaped = html.escape(text)
    pattern = re.compile(r"(https?://[^\s<，。；、）]+)")
    return pattern.sub(r'<a href="\1" rel="noreferrer">\1</a>', escaped).replace("\n", "<br>")


CSHARP_KEYWORDS = {
    "abstract", "as", "base", "break", "case", "catch", "checked", "class", "const", "continue",
    "default", "delegate", "do", "else", "enum", "event", "explicit", "extern", "false", "finally",
    "fixed", "for", "foreach", "goto", "if", "implicit", "in", "interface", "internal", "is", "lock",
    "namespace", "new", "null", "operator", "out", "override", "params", "private", "protected", "public",
    "readonly", "ref", "return", "sealed", "sizeof", "stackalloc", "static", "struct", "switch", "this",
    "throw", "true", "try", "typeof", "unchecked", "unsafe", "using", "virtual", "volatile", "while",
}
CSHARP_TYPES = {"bool", "byte", "char", "decimal", "double", "dynamic", "float", "int", "long", "object", "sbyte", "short", "string", "uint", "ulong", "ushort", "var", "void"}
CSHARP_TOKEN_RE = re.compile(
    r'(?P<comment>//[^\n]*|/\*[\s\S]*?\*/)|'
    r'(?P<string>\$?@"(?:""|[^"])*"|\$?"(?:\\.|[^"\\])*"|\'(?:\\.|[^\'\\])*\')|'
    r'(?P<number>\b(?:0x[\da-fA-F]+|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)[fFdDmMuUlL]*\b)|'
    r'(?P<identifier>\b[A-Za-z_][A-Za-z0-9_]*\b)'
)


def highlight_csharp(code: str) -> str:
    parts: list[str] = []
    cursor = 0
    for match in CSHARP_TOKEN_RE.finditer(code):
        parts.append(html.escape(code[cursor:match.start()]))
        value = match.group(0)
        kind = match.lastgroup or "identifier"
        css = ""
        if kind == "identifier":
            if value in CSHARP_KEYWORDS:
                css = "tok-keyword"
            elif value in CSHARP_TYPES:
                css = "tok-type"
            elif re.match(r"\s*\(", code[match.end():]):
                css = "tok-function"
        else:
            css = f"tok-{kind}"
        parts.append(f'<span class="{css}">{html.escape(value)}</span>' if css else html.escape(value))
        cursor = match.end()
    parts.append(html.escape(code[cursor:]))
    return "".join(parts)


def formula_markup(formula_id: str, display: str = "inline") -> str:
    formula = FORMULAS[formula_id]
    math_html = formula["html"].replace('display="block"', f'display="{display}"')
    css = "math-display" if display == "block" else "math-inline"
    return (
        f'<span class="{css}" role="img" aria-label="{html.escape(formula["label"])}">'
        f'{math_html}<span class="math-fallback" aria-hidden="true">{html.escape(formula["label"])}</span></span>'
    )


def paragraph_html(text: str, formulas: list[str]) -> str:
    if formulas == ["54530ed22898", "bf9ce9a46eae"]:
        before, _, rest = text.partition("关系式为")
        rest = rest.replace("，取。", "", 1)
        return (
            f'{linked_text(before)}关系式为 {formula_markup(formulas[0])}，'
            f'取 {formula_markup(formulas[1])}。{linked_text(rest)}'
        )
    if formulas == ["eb6d4cd61bb6"]:
        cleaned = text.replace("德·摩根定律指出：。", "德·摩根定律指出：", 1)
        marker = "德·摩根定律指出："
        if marker in cleaned:
            before, after = cleaned.split(marker, 1)
            return f'{linked_text(before + marker)} {formula_markup(formulas[0])}。{linked_text(after)}'
    if formulas == ["280c1a9c7f98"]:
        marker = "如下所示"
        if marker in text:
            before, after = text.split(marker, 1)
            return f'{linked_text(before + marker)}{formula_markup(formulas[0], "block")}{linked_text(after)}'
    rendered = linked_text(text)
    return rendered + "".join(formula_markup(formula_id) for formula_id in formulas)


def is_code_table(table: Table) -> bool:
    if not table.rows or len(table.columns) != 2:
        return False
    left = table.cell(0, 0).text.strip()
    right = table.cell(0, 1).text.strip()
    numbers = re.sub(r"\s+", "", left)
    numeric_column = bool(numbers) and bool(re.fullmatch(r"[0-9]+", numbers))
    code_signals = ("{", "}", ";", "Console.", "var ", "static ", "namespace ", "foreach ", "if (", "while (")
    return numeric_column and any(signal in right for signal in code_signals)


def table_to_block(table: Table) -> dict:
    rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
    if is_code_table(table):
        code = rows[0][1].replace("\r", "").strip("\n")
        return {"kind": "code", "code": code}
    return {"kind": "table", "rows": rows}


def image_extension(content_type: str, fallback: str) -> str:
    mapping = {
        "image/png": ".png",
        "image/jpeg": ".jpg",
        "image/gif": ".gif",
        "image/svg+xml": ".svg",
        "image/x-wmf": ".wmf",
        "image/wmf": ".wmf",
        "image/vnd.ms-photo": ".wdp",
    }
    return mapping.get(content_type, fallback or ".bin")


def save_image(blob: bytes, ext: str, images_dir: Path) -> str:
    digest = hashlib.sha1(blob).hexdigest()[:12]
    if digest in FORMULAS:
        return f"formula:{digest}"
    if ext.lower() in {".wmf", ".emf"}:
        raise RuntimeError(
            f"Found an unmapped vector object ({digest}{ext}). "
            "Treat it as a formula or review it manually before publishing."
        )
    ext = ext.lower()
    final_ext = ".png" if ext in {".wmf", ".emf", ".wdp", ".jxr"} else ext
    filename = f"figure-{digest}{final_ext}"
    output = images_dir / filename
    if output.exists():
        return f"assets/images/{filename}"
    if ext in {".wdp", ".jxr"}:
        with tempfile.TemporaryDirectory() as tmp:
            raw = Path(tmp) / f"source{ext}"
            bmp = Path(tmp) / "decoded.bmp"
            raw.write_bytes(blob)
            decoded = None
            if JXR_DECODER and JXR_DECODER.exists():
                decoded = subprocess.run(
                    [str(JXR_DECODER), "-i", str(raw), "-o", str(bmp), "-c", "0"],
                    check=False,
                    capture_output=True,
                )
            if decoded is not None and decoded.returncode == 0 and bmp.exists():
                Image.open(bmp).convert("RGB").save(output)
            elif sys.platform == "win32":
                subprocess.run(
                    [
                        "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(Path(__file__).with_name("convert_wdp.ps1")),
                        "-InputPath", str(raw), "-OutputPath", str(output),
                    ],
                    check=True,
                    capture_output=True,
                )
            else:
                raise RuntimeError(
                    f"JPEG XR image {digest} needs a one-time Windows conversion. "
                    "Run tools/build_ebook.py on Windows and commit the generated PNG."
                )
    else:
        output.write_bytes(blob)
    return f"assets/images/{filename}"


def image_paths(paragraph: Paragraph, images_dir: Path) -> list[str]:
    paths: list[str] = []
    ids: list[str] = []
    for node in paragraph._p.iter():
        rid = node.get(qn("r:embed")) or node.get(qn("r:id"))
        if rid and rid not in ids and rid in paragraph.part.related_parts:
            part = paragraph.part.related_parts[rid]
            if hasattr(part, "blob") and str(getattr(part, "content_type", "")).startswith("image/"):
                ids.append(rid)
                ext = image_extension(getattr(part, "content_type", ""), Path(str(getattr(part, "partname", ""))).suffix)
                path = save_image(part.blob, ext, images_dir)
                if path not in paths:
                    paths.append(path)
    return paths


def parse_document() -> None:
    doc = Document(SOURCE)
    assets = OUT / "assets"
    images = assets / "images"
    images.mkdir(parents=True, exist_ok=True)
    paragraph_index = -1
    active_section: Section | None = None
    next_text: dict[int, str] = {}
    nonempty = [(i, p.text.strip()) for i, p in enumerate(doc.paragraphs) if p.text.strip()]
    for pos, (index, _) in enumerate(nonempty):
        next_text[index] = nonempty[pos + 1][1] if pos + 1 < len(nonempty) else ""

    for item in iter_block_items(doc):
        if isinstance(item, Paragraph):
            paragraph_index += 1
            section = section_for_index(paragraph_index)
            if section is not None:
                active_section = section
            if active_section is None or section is None or paragraph_index in active_section.skip_indices:
                continue
            text = paragraph_text(item)
            paths = image_paths(item, images)
            formulas: list[str] = []
            if paths:
                next_caption = next_text.get(paragraph_index, "")
                caption = text if re.match(r"^(图|清单)\s*\d", text) else next_caption
                if not re.match(r"^(图|清单)\s*\d", caption):
                    caption = "原书插图"
                for path in paths:
                    if path.startswith("formula:"):
                        formulas.append(path.split(":", 1)[1])
                    else:
                        active_section.blocks.append({"kind": "image", "path": path, "caption": caption})
                        active_section.image_count += 1
                if not text and not formulas:
                    continue
            if not text and not formulas:
                continue
            num_id = None
            if item._p.pPr is not None and item._p.pPr.numPr is not None and item._p.pPr.numPr.numId is not None:
                num_id = str(item._p.pPr.numPr.numId.val)
            active_section.blocks.append({
                "kind": "paragraph",
                "text": text,
                "style": item.style.name if item.style else "",
                "numbered": item._p.pPr is not None and item._p.pPr.numPr is not None,
                "num_id": num_id,
                "formulas": formulas,
            })
            if not re.match(r"^(图|清单)\s*\d", text):
                active_section.text_chars += len(re.sub(r"\s+", "", text))
        elif isinstance(item, Table) and active_section is not None:
            block = table_to_block(item)
            active_section.blocks.append(block)
            if block["kind"] == "code":
                active_section.code_blocks += 1
            else:
                active_section.data_tables += 1

    for section in SECTIONS:
        raw = section.text_chars / 430 + section.code_blocks * 1.35 + section.data_tables * 0.8 + section.image_count * 0.25
        section.read_minutes = max(1, int(math.ceil(raw / 2.5) * 2.5))


def render_table(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    if len(rows) == 1 and rows[0] and all(re.match(r"^【\d+】", cell.strip()) for cell in rows[0]):
        return '<div class="answer-strip" aria-label="填空参考答案">' + "".join(
            f'<span class="answer-chip">{linked_text(cell)}</span>' for cell in rows[0]
        ) + "</div>"
    head = rows[0]
    body = rows[1:]
    parts = ['<div class="table-wrap"><table>']
    if len(rows) > 1:
        parts.append("<thead><tr>" + "".join(f"<th scope=\"col\">{linked_text(cell)}</th>" for cell in head) + "</tr></thead>")
    parts.append("<tbody>")
    data_rows = body if body else rows
    for row in data_rows:
        parts.append("<tr>" + "".join(f"<td>{linked_text(cell)}</td>" for cell in row) + "</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


def render_blocks(section: Section) -> str:
    parts: list[str] = []
    list_open = False
    exercises_open = False
    quote_open = False
    numbering: dict[str, int] = {}
    for block in section.blocks:
        if block["kind"] != "paragraph" and list_open:
            parts.append("</ol>")
            list_open = False
        if block["kind"] == "paragraph":
            text = block["text"]
            if text == "练习题":
                if list_open:
                    parts.append("</ol>")
                    list_open = False
                if exercises_open:
                    parts.append("</section>")
                parts.append('<section class="exercise-set"><div class="exercise-title"><span>练习题</span><small>Exercises</small></div>')
                exercises_open = True
                continue
            is_caption = bool(re.match(r"^(图|清单)\s*\d", text))
            if text.startswith("大家好我是Sven") and not quote_open:
                if list_open:
                    parts.append("</ol>")
                    list_open = False
                parts.append('<blockquote class="quoted-passage">')
                quote_open = True
            content = paragraph_html(text, block.get("formulas", []))
            if block["numbered"]:
                if not list_open:
                    parts.append('<ol class="book-list">')
                    list_open = True
                num_id = str(block.get("num_id") or "default")
                numbering[num_id] = numbering.get(num_id, 0) + 1
                parts.append(f'<li value="{numbering[num_id]}">{content}</li>')
            else:
                if list_open:
                    parts.append("</ol>")
                    list_open = False
                cls = "caption" if is_caption else ""
                if text.startswith("参考答案"):
                    cls = "answer"
                elif block["style"] == "List Paragraph":
                    cls = "list-continuation"
                elif text.startswith("那堪鹣鲽"):
                    cls = "epigraph"
                elif text.startswith("所以咱们.Net程序员"):
                    cls = "spoken-quote"
                elif text.startswith("——"):
                    cls = "quote-attribution"
                parts.append(f'<p class="{cls}">{content}</p>')
                if quote_open and text.startswith("——Sven"):
                    parts.append("</blockquote>")
                    quote_open = False
        elif block["kind"] == "image":
            caption = html.escape(block["caption"] or "原书插图")
            parts.append(
                f'<figure class="book-figure"><img src="{block["path"]}" alt="{caption}" loading="lazy">'
                f'<figcaption>{caption}</figcaption></figure>'
            )
        elif block["kind"] == "code":
            parts.append(
                '<div class="code-block"><div class="code-toolbar"><span>C#</span>'
                '<button class="copy-code" type="button" data-i18n="copy">复制</button></div>'
                f'<pre><code>{highlight_csharp(block["code"])}</code></pre></div>'
            )
        elif block["kind"] == "table":
            parts.append(render_table(block["rows"]))
    if list_open:
        parts.append("</ol>")
    if exercises_open:
        parts.append("</section>")
    if quote_open:
        parts.append("</blockquote>")
    return "\n".join(parts)


def nav_links(current: str) -> str:
    links = [
        ("index.html", "目录", "Contents", "index"),
        *[(s.filename, s.label_zh, s.label_en, s.slug) for s in SECTIONS],
    ]
    parts = []
    for filename, zh, en, slug in links:
        active = " active" if slug == current else ""
        draft = '<span class="nav-draft">编写中</span>' if next((s for s in SECTIONS if s.slug == slug and s.status == "draft"), None) else ""
        parts.append(
            f'<a class="toc-link{active}" href="{filename}" data-page="{slug}">'
            f'<span class="toc-zh">{zh}</span><span class="toc-en">{en}</span>{draft}</a>'
        )
    return "".join(parts)


def page_shell(*, title: str, current: str, main: str, description: str, prev_link: str | None = None, next_link: str | None = None) -> str:
    pager = ""
    if prev_link or next_link:
        prev_html = f'<a class="pager-link prev" href="{prev_link}"><span data-i18n="previous">上一篇</span></a>' if prev_link else "<span></span>"
        next_html = f'<a class="pager-link next" href="{next_link}"><span data-i18n="next">下一篇</span></a>' if next_link else "<span></span>"
        pager = f'<nav class="page-pager" aria-label="章节翻页">{prev_html}{next_html}</nav>'
    return f'''<!doctype html>
<html lang="zh-CN" data-lang="zh" data-theme="paper">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="description" content="{html.escape(description)}">
  <meta name="theme-color" content="#f3efe6">
  <title>{html.escape(title)}｜写给文科生的编程指南</title>
  <link rel="stylesheet" href="assets/styles.css">
  <script defer src="assets/app.js"></script>
</head>
<body data-page="{current}">
  <a class="skip-link" href="#main" data-i18n="skip">跳到正文</a>
  <div class="reading-progress" aria-hidden="true"><span></span></div>
  <header class="mobile-bar">
    <a class="mobile-title" href="index.html">写给文科生的编程指南</a>
    <button class="menu-button" type="button" aria-label="打开目录" aria-expanded="false">目录</button>
  </header>
  <aside class="sidebar" aria-label="全书目录">
    <div class="sidebar-head">
      <a href="index.html" class="book-mark"><span>写给文科生的</span><strong>编程指南</strong></a>
      <p>Programming for Humanities Students</p>
    </div>
    <nav class="toc">{nav_links(current)}</nav>
    <div class="sidebar-controls">
      <div class="language-switch" role="group" aria-label="语言">
        <button type="button" data-lang-choice="zh" class="selected">中文</button>
        <button type="button" data-lang-choice="en">EN</button>
      </div>
      <button class="theme-button" type="button"><span data-i18n="theme">夜间阅读</span></button>
    </div>
  </aside>
  <div class="sidebar-scrim" hidden></div>
  <main id="main" class="page-main">{main}{pager}
    <footer class="site-footer"><span>Arabidopsis Zopiclone / 著</span><a href="LICENSE">AGPL-3.0</a></footer>
  </main>
</body>
</html>'''


def render_section_page(section: Section, position: int) -> str:
    status = ""
    if section.status == "draft":
        status = '<span class="status-badge"><span class="lang-zh">编写中</span><span class="lang-en">Work in progress</span></span>'
    header = f'''
<article class="chapter">
  <header class="chapter-header">
    <p class="chapter-kicker">{section.label_zh} <span>/ {section.label_en}</span></p>
    <h1>{section.title_zh}</h1>
    <p class="chapter-title-en">{section.title_en}</p>
    <div class="chapter-summary"><span class="lang-zh">{section.summary_zh}</span><span class="lang-en">{section.summary_en}</span></div>
    <dl class="chapter-meta">
      <div><dt data-i18n="difficulty">难度</dt><dd><span class="lang-zh">{section.difficulty_zh}</span><span class="lang-en">{section.difficulty_en}</span></dd></div>
      <div><dt data-i18n="readingTime">阅读时间</dt><dd><span class="lang-zh">约 {section.read_minutes} 分钟</span><span class="lang-en">About {section.read_minutes} min</span></dd></div>
      <div><dt data-i18n="exerciseTime">习题时间</dt><dd><span class="lang-zh">{section.exercise_time_zh}</span><span class="lang-en">{section.exercise_time_en}</span></dd></div>
      <div><dt data-i18n="illustrations">插图</dt><dd>{section.image_count}</dd></div>
    </dl>
    {status}
    <p class="original-note">English navigation and chapter overview are enabled. The complete body text is preserved in its original Chinese.</p>
  </header>
  <div class="chapter-body">{render_blocks(section)}</div>
  <button class="completion-button" type="button" data-complete="{section.slug}"><span data-i18n="markComplete">标记本章已读</span></button>
</article>'''
    sequence = ["index.html"] + [s.filename for s in SECTIONS]
    current_pos = position + 1
    prev_link = sequence[current_pos - 1] if current_pos > 0 else None
    next_link = sequence[current_pos + 1] if current_pos + 1 < len(sequence) else None
    return page_shell(
        title=section.title_zh,
        current=section.slug,
        main=header,
        description=section.summary_zh,
        prev_link=prev_link,
        next_link=next_link,
    )


def render_index() -> str:
    total_minutes = sum(section.read_minutes for section in SECTIONS if section.status == "published")
    cards = []
    for section in SECTIONS:
        draft = '<span class="card-status"><span class="lang-zh">编写中</span><span class="lang-en">Draft</span></span>' if section.status == "draft" else ""
        cards.append(f'''
<a class="chapter-card" href="{section.filename}" data-search="{html.escape(section.label_zh + ' ' + section.label_en + ' ' + section.title_zh + ' ' + section.title_en)}">
  <div class="card-top"><span>{section.label_zh}</span>{draft}</div>
  <h2>{section.title_zh}</h2><p class="card-en">{section.title_en}</p>
  <p class="card-summary"><span class="lang-zh">{section.summary_zh}</span><span class="lang-en">{section.summary_en}</span></p>
  <div class="card-meta"><span><b data-i18n="difficulty">难度</b> {section.difficulty_zh}</span><span><b data-i18n="readingTime">阅读时间</b> {section.read_minutes} min</span><span><b data-i18n="exerciseTime">习题时间</b> {section.exercise_time_zh}</span></div>
</a>''')
    main = f'''
<section class="cover">
  <div class="cover-rule"></div>
  <p class="cover-edition">A PRACTICAL GUIDE · C# EDITION</p>
  <h1>写给文科生的<br>编程指南</h1>
  <p class="cover-en">A Programming Guide for Humanities Students</p>
  <p class="cover-deck"><span class="lang-zh">从输入与输出开始，认真地把程序设计学明白。</span><span class="lang-en">Begin with input and output, then learn to understand how programs really work.</span></p>
  <div class="cover-author"><span>Arabidopsis Zopiclone</span><small>著 / Author</small></div>
  <a class="start-reading" href="preface.html"><span data-i18n="start">开始阅读</span><span aria-hidden="true">→</span></a>
</section>
<section class="contents-section">
  <div class="contents-head"><div><p>CONTENTS</p><h2 data-i18n="contents">章节目录</h2></div>
    <div class="book-stats"><span>4 <small data-i18n="chapters">章</small></span><span>{total_minutes} <small data-i18n="minutes">分钟正文</small></span><span>54 <small data-i18n="media">项媒体</small></span></div>
  </div>
  <label class="chapter-search"><span class="sr-only">搜索章节</span><input type="search" id="chapter-search" placeholder="搜索章节 / Search chapters"></label>
  <div class="chapter-grid">{''.join(cards)}</div>
  <p class="source-note"><span class="lang-zh">时间为零基础读者的参考值，按中文正文约 430 字/分钟，并计入代码清单、表格与插图的停留时间。项目实战一与第四章在源稿中尚未完成。</span><span class="lang-en">Times are estimates for a first-time reader and include pauses for code, tables, and figures. Project I and Chapter 4 are incomplete in the source manuscript.</span></p>
</section>'''
    return page_shell(
        title="目录",
        current="index",
        main=main,
        description="《写给文科生的编程指南》HTML 电子书：C#、变量、流程控制与线性表。",
    )


CSS = r''':root {
  --paper: #f3efe6; --sheet: #fffdf8; --ink: #25231f; --muted: #6f6a61;
  --line: #d8d0c4; --accent: #8e3028; --accent-soft: #efe0db; --code: #20201e;
  --sidebar: 270px; --serif: "Noto Serif SC", "Source Han Serif SC", "Songti SC", STSong, serif;
  --sans: "Noto Sans SC", "Microsoft YaHei", system-ui, sans-serif;
  --mono: Consolas, "Cascadia Mono", "Cascadia Code", "SFMono-Regular", Menlo, Monaco, "Liberation Mono", "DejaVu Sans Mono", "Noto Sans Mono", "Microsoft YaHei UI", "PingFang SC", "Noto Sans CJK SC", monospace;
}
* { box-sizing: border-box; }
html { scroll-behavior: smooth; }
body { margin: 0; background: var(--paper); color: var(--ink); font-family: var(--serif); }
a { color: inherit; }
button, input { font: inherit; }
.skip-link { position: fixed; left: 1rem; top: -5rem; z-index: 99; background: var(--ink); color: white; padding: .7rem 1rem; }
.skip-link:focus { top: 1rem; }
.reading-progress { position: fixed; inset: 0 0 auto var(--sidebar); height: 3px; z-index: 40; }
.reading-progress span { display: block; width: 0; height: 100%; background: var(--accent); }
.sidebar { position: fixed; inset: 0 auto 0 0; width: var(--sidebar); background: #e9e3d9; border-right: 1px solid var(--line); padding: 34px 24px 22px; display: flex; flex-direction: column; z-index: 30; }
.sidebar-head { padding-bottom: 24px; border-bottom: 1px solid var(--line); }
.book-mark { display: block; text-decoration: none; line-height: 1.15; }
.book-mark span { display: block; font-size: 13px; letter-spacing: .08em; }
.book-mark strong { display: block; margin-top: 6px; font-size: 25px; font-weight: 650; }
.sidebar-head p { margin: 10px 0 0; color: var(--muted); font: 10px/1.5 var(--sans); letter-spacing: .08em; text-transform: uppercase; }
.toc { overflow: auto; margin: 24px -8px 18px; padding: 0 8px; }
.toc-link { position: relative; display: grid; grid-template-columns: 1fr auto; gap: 2px 8px; padding: 9px 10px; margin: 2px 0; text-decoration: none; border-left: 2px solid transparent; }
.toc-link:hover, .toc-link.active { background: rgba(255,255,255,.48); border-left-color: var(--accent); }
.toc-zh { font-size: 14px; }
.toc-en { grid-column: 1; color: var(--muted); font: 10px/1.3 var(--sans); }
.nav-draft { grid-column: 2; grid-row: 1 / span 2; align-self: center; color: var(--accent); font: 10px var(--sans); }
.toc-link.complete::after { content: "✓"; position: absolute; right: 8px; top: 8px; color: var(--accent); }
.sidebar-controls { margin-top: auto; display: flex; gap: 8px; }
.language-switch { display: inline-flex; border: 1px solid var(--line); background: rgba(255,255,255,.35); }
.language-switch button, .theme-button { border: 0; background: transparent; padding: 7px 9px; color: var(--muted); font: 12px var(--sans); cursor: pointer; }
.language-switch button.selected { background: var(--ink); color: var(--sheet); }
.theme-button { border: 1px solid var(--line); }
.page-main { margin-left: var(--sidebar); min-height: 100vh; }
.mobile-bar { display: none; }
.cover { min-height: 100vh; padding: clamp(70px, 10vw, 130px) clamp(40px, 10vw, 150px); background: var(--sheet); position: relative; display: flex; flex-direction: column; justify-content: center; border-bottom: 1px solid var(--line); }
.cover > * { min-width: 0; }
.cover-rule { position: absolute; left: clamp(40px, 10vw, 150px); top: 11%; width: 46px; height: 5px; background: var(--accent); }
.cover-edition { margin: 0 0 42px; color: var(--muted); font: 11px var(--sans); letter-spacing: .18em; }
.cover h1 { margin: 0; max-width: 700px; font-size: clamp(48px, 7vw, 92px); font-weight: 600; line-height: 1.15; letter-spacing: .03em; }
.cover-en { max-width: 100%; margin: 22px 0 0; color: var(--accent); font: italic clamp(17px, 2vw, 24px)/1.5 Georgia, serif; overflow-wrap: anywhere; }
.cover-deck { max-width: 590px; margin: 44px 0 0; color: var(--muted); font-size: 17px; line-height: 2; }
.cover-author { margin-top: 52px; display: flex; align-items: baseline; gap: 10px; font-family: var(--sans); }
.cover-author span { font-weight: 650; }
.cover-author small { color: var(--muted); }
.start-reading { margin-top: 55px; width: fit-content; display: flex; gap: 26px; padding: 12px 0; border-bottom: 1px solid var(--ink); text-decoration: none; font-family: var(--sans); }
.contents-section { max-width: 1180px; margin: auto; padding: 90px clamp(28px, 6vw, 80px); }
.contents-head { display: flex; align-items: end; justify-content: space-between; gap: 40px; border-bottom: 1px solid var(--ink); padding-bottom: 22px; }
.contents-head p { margin: 0 0 8px; color: var(--accent); font: 11px var(--sans); letter-spacing: .18em; }
.contents-head h2 { margin: 0; font-size: 36px; }
.book-stats { display: flex; gap: 28px; font: 24px var(--sans); }
.book-stats span { display: flex; gap: 6px; align-items: baseline; }
.book-stats small { color: var(--muted); font-size: 11px; }
.chapter-search { display: block; margin: 30px 0 22px; }
.chapter-search input { width: 100%; background: transparent; color: var(--ink); border: 0; border-bottom: 1px solid var(--line); padding: 10px 2px; outline: none; font-family: var(--sans); }
.chapter-search input:focus { border-color: var(--accent); }
.chapter-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); border-top: 1px solid var(--line); border-left: 1px solid var(--line); }
.chapter-card { min-height: 285px; padding: 30px; text-decoration: none; background: rgba(255,255,255,.24); border-right: 1px solid var(--line); border-bottom: 1px solid var(--line); transition: background .18s ease; }
.chapter-card:hover { background: var(--sheet); }
.chapter-card[hidden] { display: none; }
.card-top { display: flex; justify-content: space-between; color: var(--accent); font: 12px var(--sans); }
.card-status { border: 1px solid currentColor; padding: 2px 6px; }
.chapter-card h2 { margin: 30px 0 5px; font-size: 23px; line-height: 1.4; }
.card-en { margin: 0; color: var(--muted); font: italic 14px/1.45 Georgia, serif; }
.card-summary { margin: 24px 0; color: var(--muted); line-height: 1.75; }
.card-meta { display: flex; flex-wrap: wrap; gap: 12px 18px; color: var(--muted); font: 11px var(--sans); }
.card-meta b { color: var(--ink); font-weight: 500; margin-right: 3px; }
.source-note { color: var(--muted); margin: 28px 0 0; font-size: 13px; line-height: 1.8; }
.chapter { max-width: 870px; margin: 0 auto; padding: 90px 48px 30px; }
.chapter-header { position: relative; padding: 0 0 52px; border-bottom: 1px solid var(--ink); }
.chapter-kicker { margin: 0 0 26px; color: var(--accent); font: 12px var(--sans); letter-spacing: .12em; text-transform: uppercase; }
.chapter-kicker span { color: var(--muted); }
.chapter-header h1 { margin: 0; font-size: clamp(36px, 5.5vw, 62px); line-height: 1.24; font-weight: 600; letter-spacing: .01em; }
.chapter-title-en { margin: 16px 0 0; color: var(--muted); font: italic 18px/1.5 Georgia, serif; }
.chapter-summary { max-width: 690px; margin: 32px 0 0; color: var(--muted); font-size: 16px; line-height: 1.9; }
.chapter-meta { margin: 36px 0 0; display: grid; grid-template-columns: repeat(4, 1fr); border-top: 1px solid var(--line); border-left: 1px solid var(--line); }
.chapter-meta div { min-height: 75px; padding: 13px; border-right: 1px solid var(--line); border-bottom: 1px solid var(--line); }
.chapter-meta dt { color: var(--muted); font: 10px var(--sans); }
.chapter-meta dd { margin: 10px 0 0; font: 13px var(--sans); }
.status-badge { display: inline-block; margin-top: 18px; color: var(--accent); border: 1px solid currentColor; padding: 5px 9px; font: 11px var(--sans); }
.original-note { display: none; margin: 18px 0 0; color: var(--muted); font: 12px/1.6 var(--sans); }
[data-lang="en"] .original-note { display: block; }
.chapter-body { padding-top: 50px; font-size: 17px; line-height: 2; }
.chapter-body > p { margin: 0 0 1.15em; text-align: justify; text-justify: inter-ideograph; }
.chapter-body a { color: var(--accent); text-underline-offset: 3px; }
.chapter-body .caption { color: var(--muted); font-size: 13px; text-align: center; margin: -.4rem 0 1.7rem; }
.chapter-body .answer { background: var(--accent-soft); border-left: 3px solid var(--accent); padding: 17px 20px; text-align: left; font-size: 15px; }
.epigraph, .spoken-quote, .quoted-passage { font-family: "KaiTi", "STKaiti", "楷体", serif; }
.epigraph { margin: 1.8em 0; padding-left: 1.1em; border-left: 2px solid var(--accent); color: var(--muted); }
.spoken-quote { padding: .2em .75em; background: rgba(255,255,255,.28); }
.quoted-passage { margin: 1.8em 0; padding: 1.1em 1.35em .25em; border-left: 3px solid var(--accent); background: rgba(255,255,255,.3); }
.quoted-passage p { margin-top: 0; }
.quote-attribution { text-align: right !important; color: var(--muted); }
.book-list { margin: 0 0 1.4em; padding-left: 1.6em; }
.book-list li { padding-left: .35em; margin: .55em 0; }
.list-continuation { margin: -.45em 0 1em 1.95em !important; color: var(--muted); }
.book-figure { margin: 32px auto; text-align: center; }
.book-figure img { display: block; max-width: 100%; max-height: 760px; width: auto; height: auto; margin: auto; object-fit: contain; background: white; }
.book-figure figcaption { margin-top: 10px; color: var(--muted); font-size: 12px; line-height: 1.5; }
.math-inline { display: inline-flex; align-items: baseline; max-width: 100%; margin: 0 .22em; vertical-align: -.25em; white-space: nowrap; }
.math-inline math { font-family: "Times New Roman", Times, serif; font-size: 1.13em; }
.math-display { display: block; margin: 1.2em 0; overflow-x: auto; text-align: center; }
.math-display math { margin: auto; font-family: "Times New Roman", Times, serif; font-size: 1.42em; }
.math-fallback { display: none; font-family: "Times New Roman", Times, serif; font-style: italic; }
.code-block { margin: 28px 0; background: var(--code); color: #e9e7e2; border-radius: 2px; overflow: hidden; }
.code-toolbar { display: flex; justify-content: space-between; padding: 8px 13px; color: #b7b4ae; border-bottom: 1px solid #373733; font: 11px var(--sans); }
.copy-code { color: inherit; border: 0; background: none; cursor: pointer; }
.code-block pre { margin: 0; padding: 18px 20px; overflow: auto; font: 13px/1.65 var(--mono); tab-size: 4; }
.code-block pre, .code-block code, .code-block code span, code, kbd, samp, .answer-chip { font-family: var(--mono) !important; }
.tok-keyword { color: #d99a72; font-weight: 650; }
.tok-type { color: #7fb5c8; }
.tok-string { color: #b8c987; }
.tok-number { color: #cba6d8; }
.tok-comment { color: #8d8b85; font-style: italic; }
.tok-function { color: #dfc878; }
.table-wrap { overflow-x: auto; margin: 28px 0; }
table { width: 100%; border-collapse: collapse; background: rgba(255,255,255,.35); font-size: 14px; line-height: 1.55; }
th, td { padding: 10px 12px; border: 1px solid var(--line); text-align: left; vertical-align: middle; }
th { background: #e7e0d5; font-family: var(--sans); font-weight: 600; }
.answer-strip { display: flex; flex-wrap: wrap; gap: 9px 12px; margin: 22px 0; }
.answer-chip { min-width: 8em; padding: 8px 12px; border: 1px solid var(--line); border-radius: 2px; background: rgba(255,255,255,.32); font: 13px/1.5 var(--mono); }
.exercise-set { margin: 64px -26px 20px; padding: 34px 26px; border-top: 3px solid var(--accent); background: rgba(255,255,255,.34); }
.exercise-title { display: flex; align-items: baseline; gap: 12px; margin: 0 0 28px; }
.exercise-title span { font-size: 27px; font-weight: 650; }
.exercise-title small { color: var(--muted); font: italic 14px Georgia, serif; }
.completion-button { display: block; margin: 64px auto 0; padding: 11px 20px; border: 1px solid var(--ink); background: transparent; color: var(--ink); cursor: pointer; }
.completion-button.done { background: var(--ink); color: var(--sheet); }
.page-pager { max-width: 870px; margin: 40px auto; padding: 30px 48px 70px; border-top: 1px solid var(--line); display: grid; grid-template-columns: 1fr 1fr; }
.pager-link { text-decoration: none; font-family: var(--sans); }
.pager-link.next { text-align: right; }
.site-footer { max-width: 870px; margin: auto; padding: 26px 48px 42px; border-top: 1px solid var(--line); color: var(--muted); display: flex; justify-content: space-between; font: 11px var(--sans); }
.sr-only { position: absolute; width: 1px; height: 1px; overflow: hidden; clip: rect(0,0,0,0); }
.lang-en { display: none; }
[data-lang="en"] .lang-zh { display: none; }
[data-lang="en"] .lang-en { display: inline; }
[data-theme="ink"] { --paper: #1d1d1b; --sheet: #242421; --ink: #e7e2d7; --muted: #aaa49a; --line: #48453f; --accent: #d48175; --accent-soft: #3a2b28; --code: #121211; }
[data-theme="ink"] .sidebar { background: #191917; }
[data-theme="ink"] th { background: #302f2b; }
[data-theme="ink"] .book-figure img { background: #f8f7f3; }
@media (max-width: 900px) {
  :root { --sidebar: 0px; }
  .reading-progress { left: 0; top: 54px; }
  .mobile-bar { display: flex; position: fixed; inset: 0 0 auto; height: 54px; padding: 0 16px; align-items: center; justify-content: space-between; z-index: 45; background: var(--paper); border-bottom: 1px solid var(--line); }
  .mobile-title { text-decoration: none; font-size: 14px; }
  .menu-button { border: 0; background: transparent; color: var(--ink); font-size: 13px; }
  .sidebar { transform: translateX(-100%); width: min(330px, 88vw); transition: transform .2s ease; padding-top: 28px; }
  body.menu-open .sidebar { transform: translateX(0); }
  .sidebar-scrim { position: fixed; inset: 0; z-index: 25; background: rgba(0,0,0,.34); }
  body.menu-open .sidebar-scrim { display: block; }
  .page-main { margin: 54px 0 0; }
  .cover { min-height: calc(100vh - 54px); }
  .chapter-grid { grid-template-columns: 1fr; }
  .chapter-meta { grid-template-columns: repeat(2, 1fr); }
}
@media (max-width: 560px) {
  .cover { padding: 75px 26px 54px; justify-content: flex-start; }
  .cover-rule { left: 26px; top: 46px; }
  .cover h1 { font-size: 46px; }
  .cover-en { font-size: 16px; }
  .cover-deck { margin-top: 30px; }
  .cover-author { margin-top: 36px; }
  .start-reading { margin-top: 38px; }
  .contents-section { padding: 62px 18px; }
  .contents-head { align-items: flex-start; flex-direction: column; }
  .book-stats { font-size: 18px; gap: 14px; }
  .chapter-card { padding: 24px 20px; min-height: auto; }
  .chapter { padding: 60px 20px 20px; }
  .chapter-header h1 { font-size: 38px; }
  .chapter-meta { grid-template-columns: 1fr 1fr; }
  .chapter-body { font-size: 16px; line-height: 1.92; }
  .exercise-set { margin-left: -10px; margin-right: -10px; padding: 28px 16px; }
  .answer-chip { min-width: calc(50% - 6px); flex: 1 1 auto; }
  .page-pager, .site-footer { padding-left: 20px; padding-right: 20px; }
}
@media print {
  .skip-link, .sidebar, .mobile-bar, .reading-progress, .completion-button, .page-pager, .site-footer, .copy-code { display: none !important; }
  .page-main { margin: 0; }
  .chapter { max-width: none; padding: 0; }
  body { background: white; color: black; }
  .chapter-body { font-size: 11pt; }
  .code-block { break-inside: avoid; }
  .book-figure, .table-wrap { break-inside: avoid; }
  .math-inline math, .math-display math { display: none; }
  .math-fallback { display: inline; }
  .math-display .math-fallback { display: block; text-align: center; }
}
'''


JS = r'''(() => {
  const root = document.documentElement;
  const dict = {
    zh: { skip: '跳到正文', theme: '夜间阅读', start: '开始阅读', contents: '章节目录', chapters: '章', minutes: '分钟正文', media: '项媒体', difficulty: '难度', readingTime: '阅读时间', exerciseTime: '习题时间', illustrations: '插图', copy: '复制', copied: '已复制', previous: '上一篇', next: '下一篇', markComplete: '标记本章已读', completed: '本章已读' },
    en: { skip: 'Skip to content', theme: 'Night reading', start: 'Start reading', contents: 'Contents', chapters: 'chapters', minutes: 'min reading', media: 'media items', difficulty: 'Level', readingTime: 'Reading', exerciseTime: 'Exercises', illustrations: 'Figures', copy: 'Copy', copied: 'Copied', previous: 'Previous', next: 'Next', markComplete: 'Mark as read', completed: 'Completed' }
  };
  const applyLanguage = (lang) => {
    root.dataset.lang = lang; root.lang = lang === 'zh' ? 'zh-CN' : 'en'; localStorage.setItem('ebook-lang', lang);
    document.querySelectorAll('[data-lang-choice]').forEach(b => b.classList.toggle('selected', b.dataset.langChoice === lang));
    document.querySelectorAll('[data-i18n]').forEach(el => { const key = el.dataset.i18n; if (dict[lang][key]) el.textContent = dict[lang][key]; });
  };
  document.querySelectorAll('[data-lang-choice]').forEach(b => b.addEventListener('click', () => applyLanguage(b.dataset.langChoice)));
  applyLanguage(localStorage.getItem('ebook-lang') || 'zh');

  const applyTheme = (theme) => { root.dataset.theme = theme; localStorage.setItem('ebook-theme', theme); };
  applyTheme(localStorage.getItem('ebook-theme') || 'paper');
  document.querySelector('.theme-button')?.addEventListener('click', () => applyTheme(root.dataset.theme === 'paper' ? 'ink' : 'paper'));

  const bar = document.querySelector('.reading-progress span');
  const updateProgress = () => { const max = document.documentElement.scrollHeight - innerHeight; if (bar) bar.style.width = `${max > 0 ? scrollY / max * 100 : 0}%`; };
  addEventListener('scroll', updateProgress, { passive: true }); updateProgress();

  const menu = document.querySelector('.menu-button'); const scrim = document.querySelector('.sidebar-scrim');
  const closeMenu = () => { document.body.classList.remove('menu-open'); menu?.setAttribute('aria-expanded', 'false'); if (scrim) scrim.hidden = true; };
  menu?.addEventListener('click', () => { const open = !document.body.classList.contains('menu-open'); document.body.classList.toggle('menu-open', open); menu.setAttribute('aria-expanded', String(open)); if (scrim) scrim.hidden = !open; });
  scrim?.addEventListener('click', closeMenu);

  document.querySelectorAll('.copy-code').forEach(button => button.addEventListener('click', async () => {
    const code = button.closest('.code-block')?.querySelector('code')?.textContent || '';
    await navigator.clipboard.writeText(code); const lang = root.dataset.lang; button.textContent = dict[lang].copied;
    setTimeout(() => { button.textContent = dict[root.dataset.lang].copy; }, 1200);
  }));

  const getDone = () => new Set(JSON.parse(localStorage.getItem('ebook-complete') || '[]'));
  const paintDone = () => { const done = getDone(); document.querySelectorAll('[data-page]').forEach(a => a.classList.toggle('complete', done.has(a.dataset.page))); const button = document.querySelector('[data-complete]'); if (button) { const yes = done.has(button.dataset.complete); button.classList.toggle('done', yes); button.querySelector('span').textContent = dict[root.dataset.lang][yes ? 'completed' : 'markComplete']; } };
  document.querySelector('[data-complete]')?.addEventListener('click', e => { const button = e.currentTarget; const done = getDone(); done.has(button.dataset.complete) ? done.delete(button.dataset.complete) : done.add(button.dataset.complete); localStorage.setItem('ebook-complete', JSON.stringify([...done])); paintDone(); });
  paintDone();

  const search = document.querySelector('#chapter-search');
  search?.addEventListener('input', () => { const q = search.value.trim().toLowerCase(); document.querySelectorAll('.chapter-card').forEach(card => { card.hidden = q && !card.dataset.search.toLowerCase().includes(q); }); });

  addEventListener('keydown', e => { if (!e.altKey) return; if (e.key === 'ArrowLeft') document.querySelector('.pager-link.prev')?.click(); if (e.key === 'ArrowRight') document.querySelector('.pager-link.next')?.click(); });
})();
'''


README = '''# 文科生如何学好编程

一本面向文科背景与零基础读者的 C# 编程入门书。全书从输入与输出讲起，用贴近日常经验的例子解释变量、运算、流程控制、线性表与搜索思维，并通过循序渐进的练习把概念落实到程序中。

本仓库是本书的在线阅读版本，可直接部署到 GitHub Pages。

## 特性

- 以 C# 与 .NET 为学习载体，从零开始建立程序设计的基本概念
- 章节按知识路径展开，兼顾概念讲解、代码清单、图示、例题与章末练习
- 每章标注学习难度、预计阅读时间和预计习题完成时间
- 多页面纸书风阅读界面，适配桌面端、移动端、夜间模式与打印
- 中英双语导航、章节标题与章节摘要，正文保留中文写作原貌
- 插图、表格与公式保留在正文语义位置；公式使用 Times New Roman 风格的 MathML
- C# 代码使用跨平台等宽字体与离线语法着色
- 目录搜索、阅读进度、代码复制与本地已读标记
- 零构建依赖：纯 HTML、CSS 和 JavaScript

## 内容状态

本书目前发布 4 章。`项目实战一` 正在合并，第四章写至链表插入过程，后续内容将随写作进度持续更新。

阅读时间按零基础读者估算：中文正文约 430 字/分钟，并为代码清单、表格和插图追加阅读时间。习题时间根据题目数量与综合程度给出区间，仅供参考。

## 本地预览

直接打开 `index.html` 即可。也可以在项目目录启动任意静态服务器，例如：

```bash
python -m http.server 8000
```

然后访问 `http://localhost:8000/`。

## 部署到 GitHub Pages

仓库已包含 `.github/workflows/pages.yml`。创建 GitHub 远程仓库后：

```bash
git add .
git commit -m "Publish HTML ebook"
git remote add origin https://github.com/YOUR_NAME/YOUR_REPO.git
git push -u origin main
```

在 GitHub 仓库的 **Settings → Pages → Build and deployment → Source** 中选择 **GitHub Actions**。推送到 `main` 后，工作流会部署仓库根目录。

## 每周同步与工作进度

`tools/build_ebook.py` 是可重复执行的 Word → HTML 生成器，`tools/validate_site.py` 会检查本地链接、图片文件与 MathML 公式。`tools/source-state.json` 保存源稿 SHA-256、生成器 SHA-256、最近一次成功更新时间和已登记公式，可用于确认同步进度。

`.github/workflows/weekly-sync.yml` 每周一（北京时间 09:00）自动重建一次，也会在 Word 稿件或工具脚本变化时运行。有确定性变化时，工作流会提交更新并触发 Pages 部署；新增未登记的 WMF/EMF 公式会让校验失败，等待人工核对后再发布。

## 文件结构

```text
.
├─ index.html                  # 封面与章节目录
├─ preface.html               # 前言
├─ part-1.html                # 第一部分导读
├─ chapter-1.html ...         # 各章正文
├─ project-1.html             # 项目实战占位页
├─ assets/
│  ├─ styles.css
│  ├─ app.js
│  └─ images/
├─ .github/workflows/pages.yml
├─ .github/workflows/weekly-sync.yml
├─ tools/                       # 可重复生成、校验与同步状态
├─ requirements.txt
├─ LICENSE
└─ 文科生如何学好编程.docx      # 原始稿件
```

## 许可证

本仓库采用 [GNU Affero General Public License v3.0](LICENSE)。
'''


WORKFLOW = '''name: Deploy static ebook to GitHub Pages

on:
  push:
    branches: [main]
  workflow_dispatch:

permissions:
  contents: read
  pages: write
  id-token: write

concurrency:
  group: pages
  cancel-in-progress: false

jobs:
  deploy:
    environment:
      name: github-pages
      url: ${{ steps.deployment.outputs.page_url }}
    runs-on: ubuntu-latest
    steps:
      - name: Checkout
        uses: actions/checkout@v6
      - name: Configure Pages
        uses: actions/configure-pages@v5
      - name: Upload site
        uses: actions/upload-pages-artifact@v3
        with:
          path: .
      - name: Deploy
        id: deployment
        uses: actions/deploy-pages@v4
'''


def write_outputs() -> None:
    (OUT / "assets").mkdir(parents=True, exist_ok=True)
    (OUT / ".github" / "workflows").mkdir(parents=True, exist_ok=True)
    (OUT / "assets" / "styles.css").write_text(CSS, encoding="utf-8")
    (OUT / "assets" / "app.js").write_text(JS, encoding="utf-8")
    (OUT / "index.html").write_text(render_index(), encoding="utf-8")
    for position, section in enumerate(SECTIONS):
        (OUT / section.filename).write_text(render_section_page(section, position), encoding="utf-8")
    (OUT / "README.md").write_text(README, encoding="utf-8")
    (OUT / ".github" / "workflows" / "pages.yml").write_text(WORKFLOW, encoding="utf-8")
    (OUT / ".gitignore").write_text(".DS_Store\nThumbs.db\n.vscode/\n.idea/\n", encoding="utf-8")
    (OUT / ".nojekyll").write_text("", encoding="utf-8")
    stats = {
        section.slug: {
            "file": section.filename,
            "characters": section.text_chars,
            "code_blocks": section.code_blocks,
            "tables": section.data_tables,
            "images": section.image_count,
            "read_minutes": section.read_minutes,
            "exercise_time_zh": section.exercise_time_zh,
            "status": section.status,
        }
        for section in SECTIONS
    }
    (OUT / "book-meta.json").write_text(json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8")
    source_hash = hashlib.sha256(SOURCE.read_bytes()).hexdigest()
    script_hash = hashlib.sha256(Path(__file__).read_bytes()).hexdigest()
    state_path = OUT / "tools" / "source-state.json"
    previous = {}
    if state_path.exists():
        try:
            previous = json.loads(state_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            previous = {}
    changed = previous.get("source_sha256") != source_hash or previous.get("builder_sha256") != script_hash
    updated_at = datetime.now(timezone.utc).isoformat(timespec="seconds") if changed else previous.get("last_successful_update")
    state_path.parent.mkdir(parents=True, exist_ok=True)
    state_path.write_text(json.dumps({
        "source": SOURCE.name,
        "source_sha256": source_hash,
        "builder_sha256": script_hash,
        "last_successful_update": updated_at,
        "formula_mappings": sorted(FORMULAS),
        "generated_pages": ["index.html", *[section.filename for section in SECTIONS]],
    }, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def main() -> None:
    parse_document()
    write_outputs()
    print(json.dumps({s.slug: {"minutes": s.read_minutes, "images": s.image_count, "code": s.code_blocks, "tables": s.data_tables} for s in SECTIONS}, ensure_ascii=False))


if __name__ == "__main__":
    main()
