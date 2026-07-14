from __future__ import annotations

import getpass
import hashlib
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

from docx import Document
from docx.table import Table


API_URL = "https://api.deepseek.com/chat/completions"
MODEL = "deepseek-v4-flash"
CHINESE_RE = re.compile(r"[\u3400-\u9fff]")
CODE_SIGNALS = ("{", "}", ";", "Console.", "var ", "static ", "namespace ", "foreach ", "if (", "while (")


def text_id(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:20]


def is_code_table(table: Table) -> bool:
    if not table.rows or len(table.columns) != 2:
        return False
    left = table.cell(0, 0).text.strip()
    right = table.cell(0, 1).text.strip()
    numbers = re.sub(r"\s+", "", left)
    return bool(numbers) and bool(re.fullmatch(r"[0-9]+", numbers)) and any(signal in right for signal in CODE_SIGNALS)


def collect_source_texts(source: Path) -> dict[str, str]:
    document = Document(source)
    texts: dict[str, str] = {}
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if text and CHINESE_RE.search(text):
            texts[text_id(text)] = text
    for table in document.tables:
        if is_code_table(table):
            continue
        for row in table.rows:
            for cell in row.cells:
                text = cell.text.strip()
                if text and CHINESE_RE.search(text):
                    texts[text_id(text)] = text
    return texts


def make_batches(items: list[tuple[str, str]], char_limit: int = 4200) -> list[list[tuple[str, str]]]:
    batches: list[list[tuple[str, str]]] = []
    current: list[tuple[str, str]] = []
    size = 0
    for item in items:
        if current and size + len(item[1]) > char_limit:
            batches.append(current)
            current = []
            size = 0
        current.append(item)
        size += len(item[1])
    if current:
        batches.append(current)
    return batches


def request_translation(api_key: str, batch: list[tuple[str, str]]) -> dict[str, str]:
    source = {key: text for key, text in batch}
    prompt = (
        "Translate every value in the following JSON object from Simplified Chinese into natural, "
        "publication-quality English for a beginner-friendly C# programming book. Preserve code, "
        "identifiers, URLs, mathematical symbols, numbering markers such as 【1】, and line breaks. "
        "Use consistent terms: 语句=statement, 表达式=expression, 顺序表=sequential list, "
        "链表=linked list, 列表=List when it refers to C# List<T>. Do not summarize, omit, explain, "
        "or add content. Return one valid JSON object with exactly the same keys and translated string values.\n\n"
        + json.dumps(source, ensure_ascii=False)
    )
    payload = json.dumps({
        "model": MODEL,
        "messages": [
            {"role": "system", "content": "You are a careful book translator and technical editor. Output JSON only."},
            {"role": "user", "content": prompt},
        ],
        "thinking": {"type": "disabled"},
        "response_format": {"type": "json_object"},
        "temperature": 0.2,
        "max_tokens": 8192,
        "stream": False,
    }, ensure_ascii=False).encode("utf-8")
    request = urllib.request.Request(
        API_URL,
        data=payload,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=180) as response:
        result = json.loads(response.read().decode("utf-8"))
    content = result["choices"][0]["message"]["content"]
    translated = json.loads(content)
    if set(translated) != set(source):
        missing = sorted(set(source) - set(translated))
        extra = sorted(set(translated) - set(source))
        raise ValueError(f"Key mismatch; missing={missing[:3]}, extra={extra[:3]}")
    return {key: str(value).strip() for key, value in translated.items()}


def main() -> None:
    if len(sys.argv) != 3:
        raise SystemExit("Usage: python tools/translate_with_deepseek.py SOURCE.docx translations/en.json")
    source = Path(sys.argv[1])
    output = Path(sys.argv[2])
    existing: dict = {}
    if output.exists():
        existing = json.loads(output.read_text(encoding="utf-8"))
    translations: dict[str, dict[str, str]] = existing.get("translations", {})
    source_texts = collect_source_texts(source)
    pending = [
        (key, text) for key, text in source_texts.items()
        if key not in translations or translations[key].get("source") != text or not translations[key].get("en")
    ]
    if not pending:
        print("All Chinese source strings already have English translations.")
        return

    api_key = os.environ.pop("DEEPSEEK_API_KEY", "") or getpass.getpass("DeepSeek API key: ")
    if not api_key:
        raise SystemExit("No API key supplied.")
    batches = make_batches(pending)
    output.parent.mkdir(parents=True, exist_ok=True)
    try:
        for number, batch in enumerate(batches, 1):
            for attempt in range(1, 4):
                try:
                    translated = request_translation(api_key, batch)
                    break
                except (urllib.error.URLError, TimeoutError, ValueError, KeyError, json.JSONDecodeError) as exc:
                    if attempt == 3:
                        raise
                    print(f"Batch {number}/{len(batches)} retry {attempt}: {type(exc).__name__}")
                    time.sleep(2 * attempt)
            for key, source_text in batch:
                translations[key] = {"source": source_text, "en": translated[key]}
            document = {
                "meta": {
                    "model": MODEL,
                    "updated_at_utc": datetime.now(timezone.utc).replace(microsecond=0).isoformat(),
                    "source_sha256": hashlib.sha256(source.read_bytes()).hexdigest(),
                    "source_strings": len(source_texts),
                },
                "translations": translations,
            }
            output.write_text(json.dumps(document, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            print(f"Translated batch {number}/{len(batches)} ({len(batch)} strings); progress saved.")
    finally:
        api_key = ""


if __name__ == "__main__":
    main()
