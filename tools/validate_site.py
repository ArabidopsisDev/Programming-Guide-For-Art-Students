from __future__ import annotations

import html
import json
import re
import sys
from collections import Counter
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import unquote, urlsplit

from PIL import Image


class AssetParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.assets: list[str] = []
        self.has_title = False
        self.section_stack: list[bool] = []
        self.exercise_inside_study_zone = False

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        values = dict(attrs)
        if tag == "title":
            self.has_title = True
        if tag == "section":
            classes = set((values.get("class") or "").split())
            is_study_zone = "study-zone" in classes
            if "exercise-set" in classes and any(self.section_stack):
                self.exercise_inside_study_zone = True
            self.section_stack.append(is_study_zone)
        for key in ("href", "src"):
            value = values.get(key)
            if value:
                self.assets.append(value)

    def handle_endtag(self, tag: str) -> None:
        if tag == "section" and self.section_stack:
            self.section_stack.pop()


def main() -> None:
    root = Path(sys.argv[1]).resolve()
    html_files = sorted(root.glob("*.html"))
    if not html_files:
        raise SystemExit("No HTML pages found")

    errors: list[str] = []
    math_count = 0
    syntax_token_count = 0
    answer_strip_count = 0
    code_listing_count = 0
    code_blank_count = 0
    captioned_listing_count = 0
    uncaptioned_listing_count = 0
    forbidden_formula_assets = {
        "figure-54530ed22898.png",
        "figure-bf9ce9a46eae.png",
        "figure-eb6d4cd61bb6.png",
        "figure-280c1a9c7f98.png",
    }

    for page in html_files:
        source = page.read_text(encoding="utf-8")
        parser = AssetParser()
        parser.feed(source)
        math_count += source.count("<math ")
        syntax_token_count += source.count('class="tok-')
        code_blank_count += source.count('class="code-blank"')
        answer_strip_count += source.count('class="answer-strip"')
        listings = re.findall(r'<figure class="code-listing"[^>]*>.*?</figure>', source, flags=re.DOTALL)
        code_listing_count += len(listings)
        captioned_listing_count += sum('data-captioned="true"' in listing for listing in listings)
        uncaptioned_listing_count += sum('data-captioned="false"' in listing for listing in listings)
        if source.count('class="code-block"') != len(listings):
            errors.append(f"{page.name}: a code block is not bound to a code-listing figure")
        if re.search(r'<p class="caption"><span class="lang-zh">清单\s*\d', source):
            errors.append(f"{page.name}: a listing caption is orphaned as a body paragraph")
        for listing in listings:
            captioned = 'data-captioned="true"' in listing
            has_caption = bool(re.search(r'<figcaption><span class="lang-zh">清单\s*\d', listing))
            if captioned != has_caption:
                errors.append(f"{page.name}: code listing caption binding is inconsistent")
        if page.name != "index.html" and 'class="chapter-body"' in source and 'class="lang-en"' not in source:
            errors.append(f"{page.name}: missing English content layer")
        if parser.exercise_inside_study_zone:
            errors.append(f"{page.name}: exercises must remain outside all study zones")
        if re.search(r'data-image-count="(?!1")\d+"', source):
            errors.append(f"{page.name}: a visual composition is split into multiple HTML images")
        if re.search(r'<p class="caption"><span class="lang-zh">图\s*\d', source):
            errors.append(f"{page.name}: figure caption is duplicated as a body paragraph")
        figure_captions = [
            html.unescape(re.sub(r"<[^>]+>", "", caption)).strip()
            for caption in re.findall(
                r'<figcaption><span class="lang-zh">(图\s*\d.*?)</span>',
                source,
                flags=re.DOTALL,
            )
        ]
        duplicate_captions = [caption for caption, count in Counter(figure_captions).items() if count > 1]
        if duplicate_captions:
            errors.append(f"{page.name}: duplicate figure captions {duplicate_captions}")
        if not parser.has_title:
            errors.append(f"{page.name}: missing title")
        if "<html lang=" not in source:
            errors.append(f"{page.name}: missing document language")
        if re.search(r"\.(wmf|emf|wdp|jxr)(?:[\"?#])", source, re.I):
            errors.append(f"{page.name}: browser-incompatible vector/image reference")
        if any(asset in source for asset in forbidden_formula_assets):
            errors.append(f"{page.name}: formula rendered as a fragile bitmap")
        if 'class="math-block"' in source:
            errors.append(f"{page.name}: formula detached from its source paragraph")
        for asset in parser.assets:
            parsed = urlsplit(asset)
            if parsed.scheme or asset.startswith(("#", "mailto:")):
                continue
            target = (page.parent / unquote(parsed.path)).resolve()
            if not target.exists():
                errors.append(f"{page.name}: missing {asset}")

    if math_count < 4:
        errors.append(f"Expected at least 4 MathML formulas, found {math_count}")
    if syntax_token_count == 0:
        errors.append("No syntax-highlighted C# tokens found")
    if answer_strip_count == 0:
        errors.append("No structured fill-in answer strips found")

    extension_notice_assets = {
        "assets/images/figure-ee867d04e364.png",
    }
    for chapter_name in ("chapter-1.html", "chapter-2.html", "chapter-3.html", "chapter-4.html"):
        source = (root / chapter_name).read_text(encoding="utf-8")
        expected = ["foundation", "core"]
        notice_positions = [
            source.index(f'src="{asset}"')
            for asset in extension_notice_assets
            if f'src="{asset}"' in source
        ]
        if notice_positions:
            expected.append("extension")
        actual = re.findall(r'data-study-zone="([a-z]+)"', source)
        if actual != expected:
            errors.append(f"{chapter_name}: expected study zones {expected}, found {actual}")
        if notice_positions:
            extension_position = source.find('data-study-zone="extension"')
            if extension_position < max(notice_positions):
                errors.append(f"{chapter_name}: extension zone must begin after the difficulty notice image")
    index_source = (root / "index.html").read_text(encoding="utf-8")
    for zone in ("foundation", "core", "extension"):
        if f"method-zone-{zone}" not in index_source:
            errors.append(f"index.html: missing {zone} study-zone explanation")

    listing_audit_path = root / "tools" / "listing-audit.json"
    if listing_audit_path.exists():
        listing_audit = json.loads(listing_audit_path.read_text(encoding="utf-8"))
        book_meta = json.loads((root / "book-meta.json").read_text(encoding="utf-8"))
        entries = listing_audit.get("listings", [])
        expected_captioned = sum(bool(entry.get("captioned")) for entry in entries)
        expected_uncaptioned = len(entries) - expected_captioned
        expected_blanks = sum(int(entry.get("blank_count", 0)) for entry in entries)
        if code_listing_count != len(entries):
            errors.append(f"Expected {len(entries)} bound code listings, found {code_listing_count}")
        if captioned_listing_count != expected_captioned or uncaptioned_listing_count != expected_uncaptioned:
            errors.append(
                "Listing caption totals do not match the source audit "
                f"({captioned_listing_count}/{uncaptioned_listing_count} vs "
                f"{expected_captioned}/{expected_uncaptioned})"
            )
        if code_blank_count != expected_blanks:
            errors.append(f"Expected {expected_blanks} underlined code blanks, found {code_blank_count}")
        for entry in entries:
            caption = entry.get("caption", "")
            if not caption:
                continue
            page_name = next(
                (item.get("file") for key, item in book_meta.items() if key == entry.get("section")),
                None,
            )
            if page_name and html.escape(caption) not in (root / page_name).read_text(encoding="utf-8"):
                errors.append(f"{page_name}: missing audited listing caption {caption}")

    for chapter_name, required_values in {
        "chapter-2.html": (1, 2, 3),
        "chapter-3.html": (1, 2, 3, 4, 5),
    }.items():
        source = (root / chapter_name).read_text(encoding="utf-8")
        values = {int(value) for value in re.findall(r'<li value="(\d+)"', source)}
        missing = set(required_values) - values
        if missing:
            errors.append(f"{chapter_name}: exercise numbering is missing {sorted(missing)}")

    for image_path in (root / "assets" / "images").glob("*"):
        try:
            with Image.open(image_path) as image:
                image.verify()
        except Exception as exc:
            errors.append(f"{image_path.relative_to(root)}: invalid image ({exc})")

    audit_path = root / "tools" / "figure-audit.json"
    if audit_path.exists():
        audit = json.loads(audit_path.read_text(encoding="utf-8"))
        for figure in audit.get("figures", []):
            asset = root / "assets" / "images" / figure["asset"]
            if not asset.exists():
                errors.append(f"figure audit: missing {figure['asset']}")
            if not figure.get("checked"):
                errors.append(f"figure audit: unchecked {figure.get('label', figure['asset'])}")

    if errors:
        print("Site validation failed:")
        for error in errors:
            print(f"- {error}")
        raise SystemExit(1)
    print(f"Validated {len(html_files)} HTML pages with {math_count} MathML formulas.")


if __name__ == "__main__":
    main()
