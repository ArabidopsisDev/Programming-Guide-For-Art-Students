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
TRANSLATION_FILE = OUT / "translations" / "en.json"
TRANSLATION_DATA = json.loads(TRANSLATION_FILE.read_text(encoding="utf-8")) if TRANSLATION_FILE.exists() else {"translations": {}}
EN_TRANSLATIONS = TRANSLATION_DATA.get("translations", {})
MISSING_TRANSLATIONS: set[str] = set()
CODE_BLANK_OPEN = "\ue000"
CODE_BLANK_CLOSE = "\ue001"
CODE_BLANK_RE = re.compile(r"(?:【\s*\d+\s*】|\[\s*\d+\s*\])")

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

IMAGE_PATH_ALIASES = {
    # Word stores these two train diagrams as overlapping PNG/JPEG-XR layers.
    # Keep the clean PNG once instead of publishing both layers in sequence.
    "assets/images/figure-26ffc0f10bc1.png": "assets/images/figure-3758c2679bae.png",
}

# The red extension zone begins only after this warning card appears in the
# manuscript. Chapters without one of these exact source assets remain
# two-zone chapters (foundation + core).
EXTENSION_NOTICE_IMAGE_PATHS = {
    "assets/images/figure-ee867d04e364.png",
}

# Only monochrome algorithm diagrams and structural line art are made
# transparent. Screenshots, memes, photos, warning cards, and other ordinary
# illustrations intentionally keep their original backgrounds.
LINE_ART_IMAGE_PATHS = {
    "assets/images/figure-1ca741122399.png",
    "assets/images/figure-b573db08b8ec.png",
    "assets/images/figure-d7e97264790b.png",
    "assets/images/figure-word-gravity.png",
    "assets/images/figure-word-3-2.png",
    "assets/images/figure-word-3-3.png",
    "assets/images/figure-word-3-4.png",
    "assets/images/figure-word-4-2.png",
    "assets/images/figure-word-4-6-split.png",
    "assets/images/figure-word-4-6-join.png",
    "assets/images/figure-word-4-7-simple.png",
    "assets/images/figure-word-4-7-process.png",
    "assets/images/figure-word-4-8.png",
    "assets/images/figure-word-4-9.png",
    "assets/images/figure-word-4-10.png",
    "assets/images/figure-word-4-12.png",
    "assets/images/figure-word-4-13.png",
    "assets/images/figure-word-4-14.png",
    "assets/images/figure-word-4-15.png",
}

PROSE_CHARS_PER_MINUTE = 260
THINKING_TIME_MULTIPLIER = 1.20
CODE_BLOCK_MINUTES = 2.0
TABLE_MINUTES = 1.25
IMAGE_MINUTES = 0.75
READ_TIME_STEP_MINUTES = 5

CAPTION_FIGURE_PATHS = {
    # These figures contain Word drawing-layer annotations. Map them by their
    # captions rather than paragraph numbers so weekly manuscript insertions
    # cannot silently move a crop onto the wrong paragraph.
    "图1.1 安装Visual Studio与相关工作载荷": ["assets/images/figure-word-1-1.png"],
    "图1.2 创建新项目流程": ["assets/images/figure-word-1-2.png"],
    "图3.2 对于一棵树的木材量获得情况": ["assets/images/figure-word-3-2.png"],
    "图3.3 进行全量循环进行搜索": ["assets/images/figure-word-3-3.png"],
    "图3.4 进行收缩边界进行搜索": ["assets/images/figure-word-3-4.png"],
    "图4.2 顺序表结构": ["assets/images/figure-word-4-2.png"],
    "图4.3  foreach循环与你.ppt": ["assets/images/figure-word-4-3.png"],
    "图4.6字符串的分割": ["assets/images/figure-word-4-6-split.png"],
    "图4.6字符串的拼接": ["assets/images/figure-word-4-6-join.png"],
    "图4.7 车厢插入": ["assets/images/figure-word-4-7-simple.png"],
    "图4.8 将车厢插入的具体过程": ["assets/images/figure-word-4-7-process.png"],
    "图4.9 解关联后的结构": ["assets/images/figure-word-4-8.png"],
    "图4.10 用链表将车厢插入的具体过程": ["assets/images/figure-word-4-9.png"],
    "图4.11 插入过程与数组的相应关系": ["assets/images/figure-word-4-10.png"],
    "图4.12 顺序车厢的车厢号与next数组之间的关系": ["assets/images/figure-word-4-12.png"],
    "图4.13 非顺序车厢的车厢号与next数组之间的关系": ["assets/images/figure-word-4-13.png"],
    "图4.14 非顺序车厢的车厢号与next数组之间的关系": ["assets/images/figure-word-4-14.png"],
    "图4.15 双向插入方法": ["assets/images/figure-word-4-15.png"],
}

PARAGRAPH_PREFIX_FIGURE_PATHS = {
    "在支付宝蚂蚁庄园的运动会中": ["assets/images/figure-word-treasure-grade.png"],
}

POST_PARAGRAPH_PREFIX_FIGURES = {
    "重力系统是游戏中最重要的部分之一": {"paths": ["assets/images/figure-word-gravity.png"], "caption": ""},
    # In Word this reaction image floats beside the paragraph following the
    # de-associated train diagram.
    "就像九转大肠一样": {"paths": ["assets/images/figure-c59ca50e0e76.png"], "caption": ""},
}

# Text already included in a complete PDF crop and therefore suppressed from
# body output to avoid duplication.
SUPPRESSED_PARAGRAPH_TEXTS = {r"D:\Apps\assets\hello.JPG"}


@dataclass
class StudyZone:
    kind: str
    color_zh: str
    color_en: str
    title_zh: str
    title_en: str
    start_prefix: str = ""
    start_after_image_path: str = ""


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
    zones: list[StudyZone] = field(default_factory=list)
    heading_marker: str = ""
    preamble_paragraphs: int = 0
    content_offset: int = 0


SECTIONS = [
    Section(
        "preface", "preface.html", "前言", "Preface", "写在学习之前", "Before You Begin",
        "两句关于这本书的承诺：会讲得更细，也会更难。",
        "Two promises about this guide: it will go into more detail, and it will ask more of you.",
        12, 17, "热身", "Warm-up", "无习题", "No exercises",
        heading_marker="前言 / Preface", content_offset=2,
    ),
    Section(
        "part-1", "part-1.html", "第一部分", "Part I", "纯粹", "Purity",
        "抛开花哨外壳，从控制台与程序本身开始，建立一条平滑、可坚持的学习曲线。",
        "Leave the decorative shell aside. Begin with the console and build a steady, sustainable learning curve.",
        22, 28, "热身", "Warm-up", "无习题", "No exercises",
        heading_marker="第一部分", preamble_paragraphs=1, content_offset=3,
    ),
    Section(
        "chapter-1", "chapter-1.html", "第一章", "Chapter 1", "编程其实就是输入和输出",
        "Programming Is Input and Output",
        "为“编程”祛魅：安装开发环境，认识 C# 项目结构、代码块、命名空间、类、函数与 .NET。",
        "Demystify programming by setting up the tools and meeting the basic structure of a C# program: blocks, namespaces, classes, functions, and .NET.",
        30, 72, "初识", "Getting started", "约 10 分钟", "About 10 min",
        zones=[
            StudyZone("foundation", "绿色", "Green", "基础学习区", "Foundation Zone"),
            StudyZone("core", "蓝色", "Blue", "核心学习区", "Core Zone", "这些看似复杂的代码实际上分为三个层级"),
        ],
        heading_marker="第一章", preamble_paragraphs=2, content_offset=3,
    ),
    Section(
        "chapter-2", "chapter-2.html", "第二章", "Chapter 2", "用变量和运算描绘世间万物",
        "Describe the World with Variables and Operations",
        "从数据类型与变量出发，进入输入、转换、运算符、布尔逻辑和小型控制台程序。",
        "Move from data types and variables to input, conversion, operators, Boolean logic, and small console programs.",
        74, 166, "入门", "Beginner", "约 45–60 分钟", "About 45–60 min",
        zones=[
            StudyZone("foundation", "绿色", "Green", "基础学习区", "Foundation Zone"),
            StudyZone("core", "蓝色", "Blue", "核心学习区", "Core Zone", "变量除了可以直接用固定值创建外"),
        ],
        heading_marker="第二章", preamble_paragraphs=2, content_offset=3,
    ),
    Section(
        "chapter-3", "chapter-3.html", "第三章", "Chapter 3", "流程控制是程序设计的心脏",
        "Flow Control Is the Heart of Programming",
        "通过 if、switch、while 与 for 控制程序路径，再进入单调性、边界收缩与二分搜索。",
        "Control a program's path with if, switch, while, and for, then move into monotonicity, boundary contraction, and binary search.",
        168, 258, "入门", "Beginner", "约 90–120 分钟", "About 90–120 min",
        zones=[
            StudyZone("foundation", "绿色", "Green", "基础学习区", "Foundation Zone"),
            StudyZone("core", "蓝色", "Blue", "核心学习区", "Core Zone", "作为一个售票系统而言"),
        ],
        heading_marker="第三章", preamble_paragraphs=2, content_offset=3,
    ),
    Section(
        "project-1", "project-1.html", "项目实战一", "Project I", "项目实战一", "Practical Project I",
        "源稿中的项目章节尚待合并。本页保留原始占位信息，方便后续补稿。",
        "This project chapter is still awaiting its source content. The original placeholder is preserved for a future update.",
        261, 269, "综合练习", "Guided project", "待内容合并", "Awaiting content", status="draft",
        heading_marker="项目实战一", preamble_paragraphs=2, content_offset=1,
    ),
    Section(
        "chapter-4", "chapter-4.html", "第四章", "Chapter 4", "线性表和搜索算法：从一到无穷大",
        "Linear Lists and Search Algorithms: From One to Infinity",
        "从数组、列表、字符串处理走向单向链表、双向链表与搜索思维。",
        "Move from arrays, lists, and string processing toward singly linked lists, doubly linked lists, and search-oriented thinking.",
        270, 9999, "基础", "Foundational", "源稿尚未含章末习题", "No end-of-chapter exercises yet", status="draft",
        zones=[
            StudyZone("foundation", "绿色", "Green", "基础学习区", "Foundation Zone"),
            StudyZone("core", "蓝色", "Blue", "核心学习区", "Core Zone", "数组最大的缺点就是长度是固定的"),
        ],
        heading_marker="第四章", preamble_paragraphs=2, content_offset=3,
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


def locate_section_ranges(doc: DocumentType) -> None:
    """Locate chapter ranges from stable headings instead of fragile indices."""
    texts = [paragraph_text(paragraph).strip() for paragraph in doc.paragraphs]
    boundaries: list[int] = []
    for section in SECTIONS:
        matches = [index for index, text in enumerate(texts) if text == section.heading_marker]
        if len(matches) != 1:
            raise RuntimeError(
                f"Expected one heading {section.heading_marker!r}, found {len(matches)}. "
                "Update the section marker before rebuilding."
            )
        heading_index = matches[0]
        boundary = max(0, heading_index - section.preamble_paragraphs)
        section.start = heading_index + section.content_offset
        section.skip_indices.clear()
        boundaries.append(boundary)
    for position, section in enumerate(SECTIONS):
        section.end = boundaries[position + 1] - 1 if position + 1 < len(boundaries) else len(texts) - 1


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


def english_text(text: str) -> str:
    if not re.search(r"[\u3400-\u9fff]", text):
        return text
    key = hashlib.sha256(text.encode("utf-8")).hexdigest()[:20]
    item = EN_TRANSLATIONS.get(key, {})
    if item.get("source") == text and item.get("en"):
        return str(item["en"])
    MISSING_TRANSLATIONS.add(text)
    return "Translation pending."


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


def highlight_csharp_plain(code: str) -> str:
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


def highlight_csharp(code: str) -> str:
    """Highlight C# while preserving Word-underlined fill-in blanks."""
    parts: list[str] = []
    cursor = 0
    blank_pattern = re.compile(
        re.escape(CODE_BLANK_OPEN) + r"(.*?)" + re.escape(CODE_BLANK_CLOSE),
        flags=re.DOTALL,
    )
    for match in blank_pattern.finditer(code):
        parts.append(highlight_csharp_plain(code[cursor:match.start()]))
        source = match.group(1)
        marker = CODE_BLANK_RE.search(source)
        blank_number = re.search(r"\d+", marker.group(0)).group(0) if marker else ""
        parts.append(
            f'<span class="code-blank" data-blank="{blank_number}" '
            f'aria-label="填空 {blank_number}">{html.escape(source)}</span>'
        )
        cursor = match.end()
    parts.append(highlight_csharp_plain(code[cursor:]))
    return "".join(parts)


def formula_markup(formula_id: str, display: str = "inline") -> str:
    formula = FORMULAS[formula_id]
    math_html = formula["html"].replace('display="block"', f'display="{display}"')
    css = "math-display" if display == "block" else "math-inline"
    return (
        f'<span class="{css}" role="img" aria-label="{html.escape(formula["label"])}">'
        f'{math_html}<span class="math-fallback" aria-hidden="true">{html.escape(formula["label"])}</span></span>'
    )


def paragraph_html(text: str, formulas: list[str], language: str = "zh") -> str:
    if formulas == ["54530ed22898", "bf9ce9a46eae"]:
        if language == "en":
            cleaned = text.replace("given by , taking .", "given by", 1)
            marker = "given by"
            if marker in cleaned:
                before, after = cleaned.split(marker, 1)
                return (
                    f'{linked_text(before + marker)} {formula_markup(formulas[0])}, '
                    f'taking {formula_markup(formulas[1])}.{linked_text(after)}'
                )
        before, _, rest = text.partition("关系式为")
        rest = rest.replace("，取。", "", 1)
        return (
            f'{linked_text(before)}关系式为 {formula_markup(formulas[0])}，'
            f'取 {formula_markup(formulas[1])}。{linked_text(rest)}'
        )
    if formulas == ["eb6d4cd61bb6"]:
        if language == "en":
            cleaned = text.replace("that: .", "that:", 1)
            marker = "that:"
            if marker in cleaned:
                before, after = cleaned.split(marker, 1)
                return f'{linked_text(before + marker)} {formula_markup(formulas[0])}.{linked_text(after)}'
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


def code_cell_text(cell: _Cell) -> tuple[str, int]:
    """Preserve Word underline formatting around code exercise blanks."""
    lines: list[str] = []
    blank_count = 0
    for paragraph in cell.paragraphs:
        parts: list[str] = []
        group = ""
        group_underlined: bool | None = None

        def flush_group() -> None:
            nonlocal group, blank_count
            if not group:
                return
            if group_underlined and CODE_BLANK_RE.search(group):
                parts.append(f"{CODE_BLANK_OPEN}{group}{CODE_BLANK_CLOSE}")
                blank_count += len(CODE_BLANK_RE.findall(group))
            else:
                parts.append(group)
            group = ""

        runs = paragraph.runs
        if not runs:
            lines.append(paragraph.text)
            continue
        for run in runs:
            underlined = bool(run.underline)
            if group_underlined is None:
                group_underlined = underlined
            elif underlined != group_underlined:
                flush_group()
                group_underlined = underlined
            group += run.text
        flush_group()
        lines.append("".join(parts))
    return "\n".join(lines).strip(), blank_count


def table_to_block(table: Table) -> dict:
    rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
    if is_code_table(table):
        code, blank_count = code_cell_text(table.cell(0, 1))
        return {"kind": "code", "code": code.replace("\r", ""), "blank_count": blank_count}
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
                path = IMAGE_PATH_ALIASES.get(path, path)
                if path not in paths:
                    paths.append(path)
    return paths


def prepare_line_art_assets() -> None:
    """Turn white paper in monochrome diagrams into an adaptive alpha mask."""
    for relative in sorted(LINE_ART_IMAGE_PATHS):
        path = OUT / relative
        if not path.exists() or path.suffix.lower() != ".png":
            raise RuntimeError(f"Missing registered line-art asset: {relative}")
        with Image.open(path) as source:
            image = source.convert("RGBA")
            converted: list[tuple[int, int, int, int]] = []
            pixels = image.get_flattened_data() if hasattr(image, "get_flattened_data") else image.getdata()
            for red, green, blue, alpha in pixels:
                luminance = round(0.299 * red + 0.587 * green + 0.114 * blue)
                ink_alpha = max(0, 255 - luminance)
                if ink_alpha < 10:
                    ink_alpha = 0
                converted.append((0, 0, 0, min(alpha, ink_alpha)))
            image.putdata(converted)
            image.save(path, optimize=True)


def parse_document() -> None:
    doc = Document(SOURCE)
    locate_section_ranges(doc)
    assets = OUT / "assets"
    images = assets / "images"
    images.mkdir(parents=True, exist_ok=True)
    paragraph_index = -1
    active_section: Section | None = None
    next_nonempty: dict[int, tuple[int, str]] = {}
    nonempty = [(i, p.text.strip()) for i, p in enumerate(doc.paragraphs) if p.text.strip()]
    for pos, (index, _) in enumerate(nonempty):
        next_nonempty[index] = nonempty[pos + 1] if pos + 1 < len(nonempty) else (-1, "")

    for item in iter_block_items(doc):
        if isinstance(item, Paragraph):
            paragraph_index += 1
            section = section_for_index(paragraph_index)
            if section is not None:
                active_section = section
            if active_section is None or section is None or paragraph_index in active_section.skip_indices:
                continue
            text = paragraph_text(item)
            if text.strip() in SUPPRESSED_PARAGRAPH_TEXTS:
                continue
            paths = image_paths(item, images)
            next_index, next_text = next_nonempty.get(paragraph_index, (-1, ""))
            # A following caption may identify an anchored bitmap fragment,
            # but a prose-only paragraph must not pull a later drawing-layer
            # figure forward across intervening tables or shapes.
            mapped_paths = CAPTION_FIGURE_PATHS.get(text) or (
                CAPTION_FIGURE_PATHS.get(next_text) if paths else None
            )
            if mapped_paths:
                paths = mapped_paths
            else:
                for prefix, prefix_paths in PARAGRAPH_PREFIX_FIGURE_PATHS.items():
                    if text.startswith(prefix):
                        paths = prefix_paths
                        break
            formulas = [path.split(":", 1)[1] for path in paths if path.startswith("formula:")]
            image_group = [path for path in paths if not path.startswith("formula:")]
            is_caption = bool(re.match(r"^图\s*\d", text))
            is_code_caption = bool(re.match(r"^清单\s*\d", text))
            next_is_caption = bool(re.match(r"^图\s*\d", next_text))
            caption = text if is_caption else (next_text if next_is_caption else "")

            # In Word, each formal code listing is a table followed by a
            # "清单 X.X" caption paragraph. Keep them as one semantic block so
            # responsive layout and print pagination cannot separate or move
            # the caption away from its code.
            if is_code_caption and not formulas and not image_group:
                previous = active_section.blocks[-1] if active_section.blocks else None
                if previous and previous.get("kind") == "code" and not previous.get("caption"):
                    previous["caption"] = text
                    continue

            if not text and not formulas and not image_group:
                continue

            # Prose anchored to a floating image belongs before that image. A
            # caption paragraph is consumed by the figure instead of emitted
            # again as body text.
            if (text and not is_caption) or formulas:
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

            if image_group:
                previous = active_section.blocks[-1] if active_section.blocks else None
                if is_caption and previous and previous.get("kind") == "image" and previous.get("caption") == caption:
                    additions = [path for path in image_group if path not in previous["paths"]]
                    previous["paths"].extend(additions)
                else:
                    additions = list(dict.fromkeys(image_group))
                    active_section.blocks.append({"kind": "image", "paths": additions, "caption": caption})
                active_section.image_count += len(additions)

            for prefix, injected in POST_PARAGRAPH_PREFIX_FIGURES.items():
                if text.startswith(prefix):
                    active_section.blocks.append({"kind": "image", **injected})
                    active_section.image_count += len(injected["paths"])
                    break

            if text and not is_caption:
                active_section.text_chars += len(re.sub(r"\s+", "", text))
        elif isinstance(item, Table) and active_section is not None:
            block = table_to_block(item)
            active_section.blocks.append(block)
            if block["kind"] == "code":
                active_section.code_blocks += 1
            else:
                active_section.data_tables += 1

    for section in SECTIONS:
        section.zones = [zone for zone in section.zones if zone.kind != "extension"]
        notice_path = next(
            (
                path
                for block in section.blocks
                if block.get("kind") == "image"
                for path in block.get("paths", [])
                if path in EXTENSION_NOTICE_IMAGE_PATHS
            ),
            "",
        )
        if notice_path:
            section.zones.append(
                StudyZone(
                    "extension", "红色", "Red", "扩展学习区", "Extension Zone",
                    start_after_image_path=notice_path,
                )
            )

        prose_minutes = section.text_chars / PROSE_CHARS_PER_MINUTE
        raw = (
            prose_minutes * THINKING_TIME_MULTIPLIER
            + section.code_blocks * CODE_BLOCK_MINUTES
            + section.data_tables * TABLE_MINUTES
            + section.image_count * IMAGE_MINUTES
        )
        section.read_minutes = max(
            READ_TIME_STEP_MINUTES,
            int(math.ceil(raw / READ_TIME_STEP_MINUTES) * READ_TIME_STEP_MINUTES),
        )
    prepare_line_art_assets()


def render_table(rows: list[list[str]]) -> str:
    def cell_html(cell: str) -> str:
        translated = english_text(cell)
        if translated == cell:
            return linked_text(cell)
        return (
            f'<span class="lang-zh">{linked_text(cell)}</span>'
            f'<span class="lang-en">{linked_text(translated)}</span>'
        )

    if not rows:
        return ""
    if len(rows) == 1 and rows[0] and all(re.match(r"^【\d+】", cell.strip()) for cell in rows[0]):
        return '<div class="answer-strip" aria-label="填空参考答案">' + "".join(
            f'<span class="answer-chip">{cell_html(cell)}</span>' for cell in rows[0]
        ) + "</div>"
    head = rows[0]
    body = rows[1:]
    parts = ['<div class="table-wrap"><table>']
    if len(rows) > 1:
        parts.append("<thead><tr>" + "".join(f"<th scope=\"col\">{cell_html(cell)}</th>" for cell in head) + "</tr></thead>")
    parts.append("<tbody>")
    data_rows = body if body else rows
    for row in data_rows:
        parts.append("<tr>" + "".join(f"<td>{cell_html(cell)}</td>" for cell in row) + "</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


def zone_start_map(section: Section) -> dict[int, StudyZone]:
    starts: dict[int, StudyZone] = {}
    search_from = 0
    for position, zone in enumerate(section.zones):
        if position == 0 and not zone.start_prefix:
            block_index = 0
        elif zone.start_prefix:
            block_index = next(
                (
                    index
                    for index, block in enumerate(section.blocks[search_from:], search_from)
                    if block.get("kind") == "paragraph"
                    and block.get("text", "").startswith(zone.start_prefix)
                ),
                -1,
            )
            if block_index < 0:
                raise RuntimeError(
                    f"Study-zone anchor not found in {section.slug}: {zone.start_prefix}"
                )
        elif zone.start_after_image_path:
            notice_index = next(
                (
                    index
                    for index, block in enumerate(section.blocks[search_from:], search_from)
                    if block.get("kind") == "image"
                    and zone.start_after_image_path in block.get("paths", [])
                ),
                -1,
            )
            block_index = notice_index + 1 if notice_index >= 0 else -1
            if block_index < 0 or block_index >= len(section.blocks):
                raise RuntimeError(
                    f"Extension-zone notice not found in {section.slug}: "
                    f"{zone.start_after_image_path}"
                )
        else:
            raise RuntimeError(f"Study-zone anchor is empty in {section.slug}: {zone.kind}")
        starts[block_index] = zone
        search_from = block_index + 1
    return starts


def render_zone_start(section: Section, zone: StudyZone) -> str:
    label_id = f"{section.slug}-{zone.kind}-zone"
    return f'''<section class="study-zone study-zone-{zone.kind}" data-study-zone="{zone.kind}" aria-labelledby="{label_id}">
<h2 class="study-zone-label" id="{label_id}">
  <span class="lang-zh"><span class="zone-color-name">{zone.color_zh}</span><span class="zone-divider" aria-hidden="true">｜</span><strong>{zone.title_zh}</strong></span>
  <span class="lang-en"><span class="zone-color-name">{zone.color_en}</span><span class="zone-divider" aria-hidden="true">｜</span><strong>{zone.title_en}</strong></span>
</h2>'''


def render_blocks(section: Section) -> str:
    parts: list[str] = []
    list_open = False
    exercises_open = False
    quote_open = False
    zone_open = False
    zone_starts = zone_start_map(section)
    numbering: dict[str, int] = {}
    for block_index, block in enumerate(section.blocks):
        is_exercise_heading = block.get("kind") == "paragraph" and block.get("text") == "练习题"
        if is_exercise_heading and zone_open:
            if list_open:
                parts.append("</ol>")
                list_open = False
            if quote_open:
                parts.append("</blockquote>")
                quote_open = False
            parts.append("</section>")
            zone_open = False
        if block_index in zone_starts:
            if list_open:
                parts.append("</ol>")
                list_open = False
            if exercises_open:
                parts.append("</section>")
                exercises_open = False
            if quote_open:
                parts.append("</blockquote>")
                quote_open = False
            if zone_open:
                parts.append("</section>")
            parts.append(render_zone_start(section, zone_starts[block_index]))
            zone_open = True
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
                parts.append('<section class="exercise-set"><div class="exercise-title"><span class="lang-zh">练习题</span><span class="lang-en">Exercises</span></div>')
                exercises_open = True
                continue
            is_caption = bool(re.match(r"^(图|清单)\s*\d", text))
            if text.startswith("大家好我是Sven") and not quote_open:
                if list_open:
                    parts.append("</ol>")
                    list_open = False
                parts.append('<blockquote class="quoted-passage">')
                quote_open = True
            translated = english_text(text)
            content_zh = paragraph_html(text, block.get("formulas", []), "zh")
            content_en = paragraph_html(translated, block.get("formulas", []), "en")
            content = f'<span class="lang-zh">{content_zh}</span><span class="lang-en">{content_en}</span>'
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
            raw_caption = block.get("caption", "")
            translated_caption = english_text(raw_caption) if raw_caption else ""
            paths = block.get("paths", [])
            images = []
            for index, path in enumerate(paths, 1):
                alt = raw_caption or (
                    "高难度提示：接下来的内容非常困难"
                    if path in EXTENSION_NOTICE_IMAGE_PATHS
                    else "正文插图"
                )
                if len(paths) > 1:
                    alt = f"{alt}（{index}/{len(paths)}）"
                image_class = ' class="line-art-figure"' if path in LINE_ART_IMAGE_PATHS else ""
                images.append(
                    f'<img{image_class} src="{path}" alt="{html.escape(alt)}" loading="lazy">'
                )
            figcaption = (
                f'<figcaption><span class="lang-zh">{html.escape(raw_caption)}</span>'
                f'<span class="lang-en">{html.escape(translated_caption)}</span></figcaption>'
                if raw_caption else ""
            )
            parts.append(
                f'<figure class="book-figure" data-image-count="{len(paths)}">'
                f'<div class="figure-stack">{"".join(images)}</div>{figcaption}</figure>'
            )
        elif block["kind"] == "code":
            raw_caption = block.get("caption", "")
            translated_caption = english_text(raw_caption) if raw_caption else ""
            code_source = "\n".join(line.rstrip() for line in block["code"].splitlines())
            figcaption = (
                f'<figcaption><span class="lang-zh">{html.escape(raw_caption)}</span>'
                f'<span class="lang-en">{html.escape(translated_caption)}</span></figcaption>'
                if raw_caption else ""
            )
            parts.append(
                f'<figure class="code-listing" data-captioned="{"true" if raw_caption else "false"}">'
                '<div class="code-block"><div class="code-toolbar"><span>C#</span>'
                '<button class="copy-code" type="button" data-i18n="copy">复制</button></div>'
                f'<pre><code>{highlight_csharp(code_source)}</code></pre></div>'
                f'{figcaption}</figure>'
            )
        elif block["kind"] == "table":
            parts.append(render_table(block["rows"]))
    if list_open:
        parts.append("</ol>")
    if exercises_open:
        parts.append("</section>")
    if quote_open:
        parts.append("</blockquote>")
    if zone_open:
        parts.append("</section>")
    return "\n".join(parts)


def nav_links(current: str) -> str:
    links = [
        ("index.html", "目录", "Contents", "index"),
        *[(s.filename, s.label_zh, s.label_en, s.slug) for s in SECTIONS],
    ]
    parts = []
    for filename, zh, en, slug in links:
        active = " active" if slug == current else ""
        draft = '<span class="nav-draft"><span class="lang-zh">编写中</span><span class="lang-en">Draft</span></span>' if next((s for s in SECTIONS if s.slug == slug and s.status == "draft"), None) else ""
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
    <a class="mobile-title" href="index.html"><span class="lang-zh">写给文科生的编程指南</span><span class="lang-en">A Programming Guide for Humanities Students</span></a>
    <button class="menu-button" type="button" aria-label="打开目录" aria-expanded="false"><span class="lang-zh">目录</span><span class="lang-en">Menu</span></button>
  </header>
  <aside class="sidebar" aria-label="全书目录">
    <div class="sidebar-head">
      <a href="index.html" class="book-mark"><span class="lang-zh">写给文科生的</span><strong class="lang-zh">编程指南</strong><span class="lang-en">A Programming Guide for</span><strong class="lang-en">Humanities Students</strong></a>
      <p><span class="lang-zh">Programming for Humanities Students</span><span class="lang-en">写给文科生的编程指南</span></p>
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
    <footer class="site-footer">
      <span>Arabidopsis / <span class="lang-zh">著</span><span class="lang-en">Author</span></span>
      <span class="footer-links">
        <a class="github-link" href="https://github.com/ArabidopsisDev/Programming-Guide-For-Art-Students" target="_blank" rel="noopener noreferrer" aria-label="GitHub repository">
          <svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M12 .7a11.5 11.5 0 0 0-3.64 22.41c.58.11.79-.25.79-.56v-2.23c-3.22.7-3.9-1.37-3.9-1.37-.53-1.34-1.29-1.7-1.29-1.7-1.05-.72.08-.71.08-.71 1.16.08 1.78 1.2 1.78 1.2 1.03 1.77 2.71 1.26 3.37.96.1-.75.4-1.26.73-1.55-2.57-.29-5.27-1.29-5.27-5.68 0-1.26.45-2.28 1.19-3.09-.12-.29-.52-1.47.11-3.05 0 0 .97-.31 3.16 1.18a10.96 10.96 0 0 1 5.76 0c2.19-1.49 3.15-1.18 3.15-1.18.63 1.58.23 2.76.11 3.05.74.81 1.19 1.83 1.19 3.09 0 4.41-2.71 5.38-5.29 5.67.42.36.79 1.06.79 2.14v3.17c0 .31.21.67.8.56A11.5 11.5 0 0 0 12 .7Z"/></svg>
          <span class="lang-zh">GitHub 仓库</span><span class="lang-en">GitHub repository</span>
        </a>
        <a href="LICENSE">AGPL-3.0</a>
      </span>
    </footer>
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
    <p class="chapter-kicker"><span class="lang-zh">{section.label_zh} / {section.label_en}</span><span class="lang-en">{section.label_en} / {section.label_zh}</span></p>
    <h1><span class="lang-zh">{section.title_zh}</span><span class="lang-en">{section.title_en}</span></h1>
    <p class="chapter-title-en"><span class="lang-zh">{section.title_en}</span><span class="lang-en">{section.title_zh}</span></p>
    <div class="chapter-summary"><span class="lang-zh">{section.summary_zh}</span><span class="lang-en">{section.summary_en}</span></div>
    <dl class="chapter-meta">
      <div><dt data-i18n="difficulty">难度</dt><dd><span class="lang-zh">{section.difficulty_zh}</span><span class="lang-en">{section.difficulty_en}</span></dd></div>
      <div><dt data-i18n="readingTime">阅读时间</dt><dd><span class="lang-zh">约 {section.read_minutes} 分钟</span><span class="lang-en">About {section.read_minutes} min</span></dd></div>
      <div><dt data-i18n="exerciseTime">习题时间</dt><dd><span class="lang-zh">{section.exercise_time_zh}</span><span class="lang-en">{section.exercise_time_en}</span></dd></div>
      <div><dt data-i18n="characters">字数</dt><dd><span class="lang-zh">{section.text_chars:,} 字</span><span class="lang-en">{section.text_chars:,} chars</span></dd></div>
    </dl>
    {status}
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
    total_characters = sum(section.text_chars for section in SECTIONS)
    cards = []
    for section in SECTIONS:
        draft = '<span class="card-status"><span class="lang-zh">编写中</span><span class="lang-en">Draft</span></span>' if section.status == "draft" else ""
        cards.append(f'''
<a class="chapter-card" href="{section.filename}" data-search="{html.escape(section.label_zh + ' ' + section.label_en + ' ' + section.title_zh + ' ' + section.title_en)}">
  <div class="card-top"><span class="lang-zh">{section.label_zh}</span><span class="lang-en">{section.label_en}</span>{draft}</div>
  <h2><span class="lang-zh">{section.title_zh}</span><span class="lang-en">{section.title_en}</span></h2><p class="card-en"><span class="lang-zh">{section.title_en}</span><span class="lang-en">{section.title_zh}</span></p>
  <p class="card-summary"><span class="lang-zh">{section.summary_zh}</span><span class="lang-en">{section.summary_en}</span></p>
  <div class="card-meta"><span><b data-i18n="difficulty">难度</b> <span class="lang-zh">{section.difficulty_zh}</span><span class="lang-en">{section.difficulty_en}</span></span><span><b data-i18n="readingTime">阅读时间</b> {section.read_minutes} min</span><span><b data-i18n="exerciseTime">习题时间</b> <span class="lang-zh">{section.exercise_time_zh}</span><span class="lang-en">{section.exercise_time_en}</span></span></div>
</a>''')
    main = f'''
<section class="cover">
  <div class="cover-rule"></div>
  <p class="cover-edition">A PRACTICAL GUIDE · C# EDITION</p>
  <h1><span class="lang-zh">写给文科生的<br>编程指南</span><span class="lang-en">A Programming Guide<br>for Humanities Students</span></h1>
  <p class="cover-en"><span class="lang-zh">A Programming Guide for Humanities Students</span><span class="lang-en">写给文科生的编程指南</span></p>
  <p class="cover-deck"><span class="lang-zh">从输入与输出开始，认真地把程序设计学明白。</span><span class="lang-en">Begin with input and output, then learn to understand how programs really work.</span></p>
  <div class="cover-author"><span>Arabidopsis</span><small><span class="lang-zh">著</span><span class="lang-en">Author</span></small></div>
  <a class="start-reading" href="preface.html"><span data-i18n="start">开始阅读</span><span aria-hidden="true">→</span></a>
</section>
<section class="contents-section">
  <div class="contents-head"><div><p>CONTENTS</p><h2 data-i18n="contents">章节目录</h2></div>
    <div class="book-stats"><span>4 <small data-i18n="chapters">章</small></span><span>{total_minutes} <small data-i18n="minutes">分钟正文</small></span><span>{total_characters:,} <small data-i18n="characterUnit">字</small></span></div>
  </div>
  <section class="study-method" aria-labelledby="study-method-title">
    <div class="study-method-copy">
      <p>LEARNING MAP</p>
      <h3 id="study-method-title"><span class="lang-zh">三区学习法</span><span class="lang-en">Three-Zone Learning</span></h3>
      <div><span class="lang-zh">每章默认包含绿色基础区和蓝色核心区；只有原稿出现写着“接下来的内容非常困难”的提示图片时，后续内容才进入红色扩展区。练习题始终独立成块，不计入任何学习区。</span><span class="lang-en">Every chapter starts with the green Foundation Zone and blue Core Zone. A red Extension Zone appears only after the warning image stating that the following material is very difficult. Exercises always remain separate.</span></div>
    </div>
    <div class="study-method-zones">
      <div class="method-zone method-zone-foundation"><div><span class="lang-zh">绿色｜基础学习区</span><span class="lang-en">Green｜Foundation Zone</span></div><p><span class="lang-zh">最基础的概念和内容</span><span class="lang-en">Essential concepts and first steps</span></p></div>
      <div class="method-zone method-zone-core"><div><span class="lang-zh">蓝色｜核心学习区</span><span class="lang-en">Blue｜Core Zone</span></div><p><span class="lang-zh">本章必须掌握的核心内容</span><span class="lang-en">The chapter's essential working knowledge</span></p></div>
      <div class="method-zone method-zone-extension"><div><span class="lang-zh">红色｜扩展学习区</span><span class="lang-en">Red｜Extension Zone</span></div><p><span class="lang-zh">仅在高难度提示图片之后出现</span><span class="lang-en">Used only after the difficulty warning image</span></p></div>
    </div>
  </section>
  <label class="chapter-search"><span class="sr-only">搜索章节</span><input type="search" id="chapter-search" placeholder="搜索章节 / Search chapters"></label>
  <div class="chapter-grid">{''.join(cards)}</div>
  <p class="source-note"><span class="lang-zh">时间为零基础读者的参考值：中文正文按约 260 字/分钟计算，并额外预留 20% 的理解和思考时间；代码清单、表格与插图另计停留时间。项目实战一与第四章在源稿中尚未完成。</span><span class="lang-en">Times assume a first-time reader at roughly 260 Chinese characters per minute, add 20% for comprehension and reflection, and include separate pauses for code, tables, and figures. Project I and Chapter 4 are incomplete in the source manuscript.</span></p>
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
  --zone-foundation: #2f7d57; --zone-foundation-bg: #dfeee4; --zone-foundation-border: #a8cbb4;
  --zone-core: #286f9f; --zone-core-bg: #dceaf3; --zone-core-border: #a6c5d8;
  --zone-extension: #a33a34; --zone-extension-bg: #f2dfdc; --zone-extension-border: #d8aaa5;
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
.cover h1 { margin: 0; max-width: 700px; font-size: clamp(48px, 7vw, 92px); font-weight: 600; line-height: 1.15; letter-spacing: .03em; overflow-wrap: break-word; }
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
.study-method { display: grid; grid-template-columns: minmax(220px, .8fr) minmax(0, 1.7fr); gap: 48px; margin: 34px 0 42px; padding: 28px 0 30px; border-bottom: 1px solid var(--line); }
.study-method-copy > p { margin: 0 0 8px; color: var(--accent); font: 10px var(--sans); letter-spacing: .16em; }
.study-method-copy h3 { margin: 0 0 12px; font-size: 25px; font-weight: 600; }
.study-method-copy > div { color: var(--muted); font-size: 13px; line-height: 1.75; }
.study-method-zones { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 14px; }
.method-zone { --zone-color: var(--muted); --zone-bg: var(--sheet); --zone-border: var(--line); min-width: 0; padding: 13px 14px 12px; border: 1px solid var(--zone-border); border-top: 3px solid var(--zone-color); background: var(--zone-bg); }
.method-zone-foundation { --zone-color: var(--zone-foundation); --zone-bg: var(--zone-foundation-bg); --zone-border: var(--zone-foundation-border); }
.method-zone-core { --zone-color: var(--zone-core); --zone-bg: var(--zone-core-bg); --zone-border: var(--zone-core-border); }
.method-zone-extension { --zone-color: var(--zone-extension); --zone-bg: var(--zone-extension-bg); --zone-border: var(--zone-extension-border); }
.method-zone > div { color: var(--zone-color); font: 650 12px/1.4 var(--sans); }
.method-zone p { margin: 8px 0 0; color: var(--muted); font-size: 12px; line-height: 1.6; }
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
.chapter { max-width: 870px; min-width: 0; margin: 0 auto; padding: 90px 48px 30px; }
.chapter-header { position: relative; padding: 0 0 52px; border-bottom: 1px solid var(--ink); }
.chapter-kicker { margin: 0 0 26px; color: var(--accent); font: 12px var(--sans); letter-spacing: .12em; text-transform: uppercase; }
.chapter-kicker span { color: var(--muted); }
.chapter-header h1 { margin: 0; max-width: 100%; font-size: clamp(36px, 5.5vw, 62px); line-height: 1.24; font-weight: 600; letter-spacing: .01em; overflow-wrap: break-word; }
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
.chapter-body > p, .study-zone > p { margin: 0 0 1.15em; text-align: justify; text-justify: inter-ideograph; }
[data-lang="en"] .chapter-body > p, [data-lang="en"] .study-zone > p { text-align: left; overflow-wrap: anywhere; }
.study-zone { margin: 0; padding: 0; }
.study-zone-label { --zone-color: var(--muted); --zone-bg: var(--sheet); --zone-border: var(--line); display: flex; width: fit-content; align-items: center; margin: 66px 0 30px; padding: 9px 13px 9px 11px; border: 1px solid var(--zone-border); border-left: 4px solid var(--zone-color); border-radius: 2px; background: var(--zone-bg); box-shadow: 0 5px 16px rgba(54,47,38,.08); font: 12px/1.25 var(--sans); letter-spacing: .025em; break-after: avoid; page-break-after: avoid; }
.study-zone:first-child .study-zone-label { margin-top: 0; }
.study-zone-foundation .study-zone-label { --zone-color: var(--zone-foundation); --zone-bg: var(--zone-foundation-bg); --zone-border: var(--zone-foundation-border); }
.study-zone-core .study-zone-label { --zone-color: var(--zone-core); --zone-bg: var(--zone-core-bg); --zone-border: var(--zone-core-border); }
.study-zone-extension .study-zone-label { --zone-color: var(--zone-extension); --zone-bg: var(--zone-extension-bg); --zone-border: var(--zone-extension-border); }
.zone-color-name { color: var(--zone-color); font-weight: 700; }
.zone-divider { margin: 0 .55em; color: var(--line); }
.study-zone-label strong { font-weight: 650; }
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
.book-figure img.line-art-figure { background: transparent; }
.book-figure figcaption { margin-top: 10px; color: var(--muted); font-size: 12px; line-height: 1.5; }
.math-inline { display: inline-flex; align-items: baseline; max-width: 100%; margin: 0 .22em; vertical-align: -.25em; white-space: nowrap; }
.math-inline math { font-family: "Times New Roman", Times, serif; font-size: 1.13em; }
.math-display { display: block; margin: 1.2em 0; overflow-x: auto; text-align: center; }
.math-display math { margin: auto; font-family: "Times New Roman", Times, serif; font-size: 1.42em; }
.math-fallback { display: none; font-family: "Times New Roman", Times, serif; font-style: italic; }
.code-listing { margin: 28px 0; break-inside: avoid; page-break-inside: avoid; }
.code-listing .code-block { margin: 0; }
.code-listing figcaption { margin-top: 9px; color: var(--muted); font-size: 12px; line-height: 1.5; text-align: center; }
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
.code-blank { display: inline-block; min-width: 4.5em; padding: 0 .35em .08em; border-bottom: 1.5px solid currentColor; color: #f0d58a; line-height: 1.25; text-align: center; vertical-align: baseline; }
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
.site-footer { max-width: 870px; margin: auto; padding: 26px 48px 42px; border-top: 1px solid var(--line); color: var(--muted); display: flex; justify-content: space-between; gap: 18px; font: 11px var(--sans); }
.footer-links { display: flex; align-items: center; gap: 18px; }
.site-footer a { text-underline-offset: 3px; }
.github-link { display: inline-flex; align-items: center; gap: 6px; }
.github-link svg { width: 15px; height: 15px; flex: 0 0 auto; }
.sr-only { position: absolute; width: 1px; height: 1px; overflow: hidden; clip: rect(0,0,0,0); }
.lang-en { display: none; }
[data-lang="en"] .lang-zh { display: none; }
[data-lang="en"] .lang-en { display: inline; }
[data-theme="ink"] { --paper: #1d1d1b; --sheet: #242421; --ink: #e7e2d7; --muted: #aaa49a; --line: #48453f; --accent: #d48175; --accent-soft: #3a2b28; --code: #121211; --zone-foundation: #70b890; --zone-foundation-bg: #253b30; --zone-foundation-border: #3e6951; --zone-core: #70acd2; --zone-core-bg: #233846; --zone-core-border: #3e6680; --zone-extension: #dc7b73; --zone-extension-bg: #422a28; --zone-extension-border: #7c4944; }
[data-theme="ink"] .sidebar { background: #191917; }
[data-theme="ink"] th { background: #302f2b; }
[data-theme="ink"] .book-figure img { background: #f8f7f3; }
[data-theme="ink"] .book-figure img.line-art-figure { background: transparent; filter: invert(1); opacity: .92; }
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
  .study-method { grid-template-columns: 1fr; gap: 24px; }
  .chapter-meta { grid-template-columns: repeat(2, 1fr); }
}
@media (max-width: 560px) {
  .cover { padding: 75px 26px 54px; justify-content: flex-start; }
  .cover-rule { left: 26px; top: 46px; }
  .cover h1 { font-size: 46px; }
  [data-lang="en"] .cover h1 { font-size: 40px; letter-spacing: 0; overflow-wrap: anywhere; }
  .cover-en { font-size: 16px; }
  .cover-deck { margin-top: 30px; }
  .cover-author { margin-top: 36px; }
  .start-reading { margin-top: 38px; }
  .contents-section { padding: 62px 18px; }
  .contents-head { align-items: flex-start; flex-direction: column; }
  .book-stats { font-size: 18px; gap: 14px; }
  .study-method-zones { grid-template-columns: 1fr; }
  .chapter-card { padding: 24px 20px; min-height: auto; }
  .chapter { padding: 60px 20px 20px; }
  .chapter-header h1 { font-size: 38px; }
  [data-lang="en"] .chapter-header h1 { font-size: 34px; letter-spacing: 0; overflow-wrap: anywhere; }
  .chapter-meta { grid-template-columns: 1fr 1fr; }
  .chapter-body { font-size: 16px; line-height: 1.92; }
  .study-zone-label { margin: 52px 0 24px; padding: 8px 11px 8px 9px; }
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
  .study-zone-label { box-shadow: none; }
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
    zh: { skip: '跳到正文', theme: '夜间阅读', start: '开始阅读', contents: '章节目录', chapters: '章', minutes: '分钟正文', media: '项媒体', difficulty: '难度', readingTime: '阅读时间', exerciseTime: '习题时间', characters: '字数', characterUnit: '字', copy: '复制', copied: '已复制', previous: '上一篇', next: '下一篇', markComplete: '标记本章已读', completed: '本章已读' },
    en: { skip: 'Skip to content', theme: 'Night reading', start: 'Start reading', contents: 'Contents', chapters: 'chapters', minutes: 'min reading', media: 'media items', difficulty: 'Level', readingTime: 'Reading', exerciseTime: 'Exercises', characters: 'Characters', characterUnit: 'characters', copy: 'Copy', copied: 'Copied', previous: 'Previous', next: 'Next', markComplete: 'Mark as read', completed: 'Completed' }
  };
  const applyLanguage = (lang) => {
    root.dataset.lang = lang; root.lang = lang === 'zh' ? 'zh-CN' : 'en'; localStorage.setItem('ebook-lang', lang);
    document.querySelectorAll('[data-lang-choice]').forEach(b => b.classList.toggle('selected', b.dataset.langChoice === lang));
    document.querySelectorAll('[data-i18n]').forEach(el => { const key = el.dataset.i18n; if (dict[lang][key]) el.textContent = dict[lang][key]; });
  };
  document.querySelectorAll('[data-lang-choice]').forEach(b => b.addEventListener('click', () => applyLanguage(b.dataset.langChoice)));
  const requestedLanguage = new URLSearchParams(location.search).get('lang');
  applyLanguage(['zh', 'en'].includes(requestedLanguage) ? requestedLanguage : (localStorage.getItem('ebook-lang') || 'zh'));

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
- 使用“三区学习法”区分基础与核心内容；仅当原稿出现高难度提示图片时加入扩展区，练习题保持独立
- 每章标注学习难度、预计阅读时间和预计习题完成时间
- 多页面纸书风阅读界面，适配桌面端、移动端、夜间模式与打印
- 中英双语导航、章节标题、正文、表格与图注；代码和插图保持原稿内容
- 插图、表格与公式保留在正文语义位置；公式使用 Times New Roman 风格的 MathML
- C# 代码使用跨平台等宽字体与离线语法着色
- 目录搜索、阅读进度、代码复制与本地已读标记
- 零构建依赖：纯 HTML、CSS 和 JavaScript

## 内容状态

本书目前发布 4 章。`项目实战一` 正在合并；第四章已更新至双向链表，并开始进入特殊线性表的搜索问题。后续内容将随写作进度持续更新。

阅读时间按零基础读者估算：中文正文按约 260 字/分钟计算，并额外预留 20% 的理解和思考时间；代码清单、表格和插图另行追加停留时间。习题时间根据题目数量与综合程度给出区间，仅供参考。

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
├─ translations/en.json         # 英文正文翻译缓存（按源文哈希保存）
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
        uses: actions/configure-pages@v6
      - name: Upload site
        uses: actions/upload-pages-artifact@v4
        with:
          path: .
      - name: Deploy
        id: deployment
        uses: actions/deploy-pages@v5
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
    (OUT / ".gitignore").write_text(
        ".DS_Store\nThumbs.db\n.vscode/\n.idea/\n__pycache__/\n*.py[cod]\n~$*.docx\nwork/\n",
        encoding="utf-8",
    )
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
            "study_zones": [zone.kind for zone in section.zones],
        }
        for section in SECTIONS
    }
    (OUT / "book-meta.json").write_text(json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT / "tools").mkdir(parents=True, exist_ok=True)
    listing_entries = []
    for section in SECTIONS:
        section_position = 0
        for block in section.blocks:
            if block.get("kind") != "code":
                continue
            section_position += 1
            code_lines = [line.strip() for line in block.get("code", "").splitlines() if line.strip()]
            listing_entries.append({
                "section": section.slug,
                "position": section_position,
                "caption": block.get("caption", ""),
                "captioned": bool(block.get("caption")),
                "blank_count": block.get("blank_count", 0),
                "first_line": code_lines[0] if code_lines else "",
            })
    (OUT / "tools" / "listing-audit.json").write_text(json.dumps({
        "source": SOURCE.name,
        "policy": "Code tables and their following 清单 captions are emitted as one indivisible figure; Word-underlined fill-in blanks remain visibly underlined.",
        "listings": listing_entries,
    }, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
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
    if MISSING_TRANSLATIONS:
        examples = " | ".join(sorted(MISSING_TRANSLATIONS)[:3])
        raise RuntimeError(
            f"Missing {len(MISSING_TRANSLATIONS)} English translations. "
            f"Run tools/translate_with_deepseek.py first. Examples: {examples}"
        )
    print(json.dumps({s.slug: {"minutes": s.read_minutes, "characters": s.text_chars, "images": s.image_count, "code": s.code_blocks, "tables": s.data_tables} for s in SECTIONS}, ensure_ascii=False))


if __name__ == "__main__":
    main()
