import re
import sys
from html.parser import HTMLParser
from pathlib import Path


class _IdExtractor(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.ids: set[str] = set()

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        for k, v in attrs:
            if k == "id" and v:
                self.ids.add(v)


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    js_path = root / "web" / "static" / "app.js"
    html_path = root / "web" / "static" / "index.html"

    js = js_path.read_text(encoding="utf-8")
    html = html_path.read_text(encoding="utf-8")

    parser = _IdExtractor()
    parser.feed(html)
    ids = set(re.findall(r"document\.getElementById\(['\"]([^'\"]+)['\"]\)", js))
    missing = [i for i in sorted(ids) if i not in parser.ids]

    if missing:
        print(f"FAILED: Missing IDs in HTML ({len(missing)}): {missing}")
        sys.exit(1)

    print(f"SUCCESS: All {len(ids)} DOM element IDs from app.js are present in index.html")


if __name__ == "__main__":
    main()
