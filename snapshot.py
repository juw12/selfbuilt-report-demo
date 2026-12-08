"""Print the report to PDF and save one PNG per page, with headless Edge through Playwright.

    python snapshot.py [report.html] [output folder]

Prints the number of PDF pages and which pages (if any) have content spilling over.
"""
import json
import re
import sys
from pathlib import Path

from playwright.sync_api import sync_playwright

EDGE_PATHS = [r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
              r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"]
SPILL_CHECK = """() => [...document.querySelectorAll('.page')].map(page => {
    const box = page.getBoundingClientRect();
    const limit = page.querySelector('.footer').getBoundingClientRect().top;
    const kids = [...page.children].filter(kid => !kid.classList.contains('footer'));
    const tall = box.height > 297 * 96 / 25.4 + 2;
    const wide = [...page.querySelectorAll('table,svg')].some(item => item.getBoundingClientRect().right > box.right - 40);
    return tall || wide || kids.some(kid => kid.getBoundingClientRect().bottom > limit);
})"""


def snapshot(report, folder):
    edge = next((path for path in EDGE_PATHS if Path(path).exists()), None)
    if not edge:
        raise RuntimeError("Edge not found")
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as play:
        browser = play.chromium.launch(executable_path=edge, headless=True)
        tab = browser.new_page(viewport={"width": 900, "height": 1200})
        tab.goto(Path(report).resolve().as_uri())
        spill = tab.evaluate(SPILL_CHECK)
        for number, page in enumerate(tab.query_selector_all(".page"), start=1):
            page.screenshot(path=str(folder / f"page{number}.png"))
        tab.pdf(path=str(folder / "report.pdf"), format="A4", print_background=True)
        browser.close()
    pages = len(re.findall(rb"/Type\s*/Page[^s]", (folder / "report.pdf").read_bytes()))
    return {"pdf_pages": pages, "spilling_pages": [index + 1 for index, bad in enumerate(spill) if bad]}


if __name__ == "__main__":
    here = Path(__file__).parent
    report = sys.argv[1] if len(sys.argv) > 1 else here / "out" / "report.html"
    folder = sys.argv[2] if len(sys.argv) > 2 else here / "out"
    print(json.dumps(snapshot(report, folder)))
