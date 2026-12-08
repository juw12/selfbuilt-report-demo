"""Code gates for the report demo. Run:  python test_report.py
Each gate prints PASS or FAIL. Exit code 0 only when every gate passes.
"""
import csv
import json
import re
import shutil
import subprocess
import sys
import tempfile
import time
from decimal import Decimal
from html.parser import HTMLParser
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).parent
PYTHON = sys.executable
EXPECTED_PAGES = 5  # demo cover + 4 report pages
results = []


def run(script, *args):
    return subprocess.run([PYTHON, str(HERE / script), *map(str, args)], capture_output=True, text=True)


def gate(name):
    def wrap(function):
        try:
            note = function() or ""
            results.append((name, "PASS", note))
        except AssertionError as problem:
            results.append((name, "FAIL", str(problem)))
        except Exception as problem:  # a crash in a gate is a failed gate
            results.append((name, "FAIL", f"{type(problem).__name__}: {problem}"))
        return function
    return wrap


class PageText(HTMLParser):
    """Splits the page text into the commentary block and everything else."""

    def __init__(self):
        super().__init__()
        self.depth = 0
        self.commentary_depth = None
        self.in_figure = False
        self.in_style = False
        self.figures = []
        self.commentary_plain = []
        self.outside = []
        self.attributes = []

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        self.attributes.append((tag, attrs))
        if tag in ("br", "meta", "line", "rect"):
            return
        self.depth += 1
        if attrs.get("id") == "commentary":
            self.commentary_depth = self.depth
        if tag == "style":
            self.in_style = True
        if tag == "span" and "fig" in (attrs.get("class") or ""):
            self.in_figure = True
            self.figures.append([attrs.get("data-key"), ""])

    def handle_endtag(self, tag):
        if tag == "style":
            self.in_style = False
        if tag == "span":
            self.in_figure = False
        if self.commentary_depth is not None and self.depth == self.commentary_depth:
            self.commentary_depth = None
        self.depth -= 1

    def handle_data(self, data):
        if self.in_style:
            return
        if self.in_figure:
            self.figures[-1][1] += data
        elif self.commentary_depth is not None:
            self.commentary_plain.append(data)
        else:
            self.outside.append(data)


def parse_page(path):
    parser = PageText()
    parser.feed(Path(path).read_text(encoding="utf-8"))
    return parser


def fresh(months=3):
    """Made-up exports and a built report in a new temp folder."""
    folder = Path(tempfile.mkdtemp(prefix="report_demo_"))
    made = run("make_sample_data.py", "--out", folder / "data", "--months", months)
    assert made.returncode == 0, made.stderr
    return folder


def build(folder, *args):
    return run("build_report.py", "--data", folder / "data", "--out", folder / "out", *args)


BASE = fresh()
START = time.time()
BASE_BUILD = build(BASE)
BUILD_SECONDS = time.time() - START
OUT = BASE / "out"


@gate("G01 one command builds the report, exit 0, under 10 seconds")
def _():
    assert BASE_BUILD.returncode == 0, BASE_BUILD.stdout + BASE_BUILD.stderr
    for name in ("report.html", "numbers_pack.xlsx", "report_data.json"):
        assert (OUT / name).stat().st_size > 1000, f"{name} missing or empty"
    assert BUILD_SECONDS < 10, f"took {BUILD_SECONDS:.1f} s"
    return f"{BUILD_SECONDS:.1f} s"


@gate("G02 every account total matches the generator's own totals to the cent")
def _():
    truth = json.loads((BASE / "data" / "_expected_totals_for_tests.json").read_text(encoding="utf-8"))
    data = json.loads((OUT / "report_data.json").read_text(encoding="utf-8"))
    assert data["pl"]["exact"] == truth["totals"], "account totals differ from the generator"
    assert Decimal(data["receivables"]["exact_total"]) <= Decimal(truth["receivables_outstanding"])
    return f"{sum(len(month) for month in truth['totals'].values())} account-month totals"


@gate("G03 the page adds up: totals equal the sum of the lines shown")
def _():
    pl = json.loads((OUT / "report_data.json").read_text(encoding="utf-8"))["pl"]
    for column in ("actual", "prior", "budget"):
        sums = {}
        for line in pl["lines"]:
            sums[line["section"]] = sums.get(line["section"], 0) + (line[column] or 0)
        for section, total in sums.items():
            assert (pl["totals"][section][column] or 0) == total, f"{section} {column} does not add up"
        gross = sums["Revenue"] - sums["Cost of sales"]
        net = gross - sums["Operating expenses"] - sums.get("Unmapped", 0)
        assert pl["gross"][column] == gross and pl["net"][column] == net, f"profit {column} does not add up"
    shown = parse_page(OUT / "report.html")
    page_text = " ".join(shown.outside)
    assert f"{pl['net']['actual']:,}" in page_text, "net profit in the page differs from the data"


@gate("G04 every figure in the commentary is traced, and appears in a table")
def _():
    data = json.loads((OUT / "report_data.json").read_text(encoding="utf-8"))
    shown = parse_page(OUT / "report.html")
    plain = " ".join(shown.commentary_plain)
    assert not re.search(r"\d", plain), f"untraced digit in the commentary: {plain}"
    assert shown.figures, "no traced figures found"
    outside = " ".join(shown.outside)
    for key, text in shown.figures:
        assert key in data["facts"], f"{key} is not a registered fact"
        assert data["facts"][key]["text"] == text, f"{key}: page says {text}, data says {data['facts'][key]['text']}"
        core = text.replace("S$", "").replace("\u2212", "")
        assert re.search(r"(?<![\d,.])" + re.escape(core) + r"(?![\d,]|\.\d)", outside), \
            f"{key} = {text} is not in any table"
    return f"{len(shown.figures)} figures"


@gate("G05 all control checks pass on the sample, including the export's own total row")
def _():
    data = json.loads((OUT / "report_data.json").read_text(encoding="utf-8"))
    assert len(data["checks"]) >= 5
    for check in data["checks"]:
        assert check["status"] == "ok", f"{check['name']}: {check['status']}"
    return f"{len(data['checks'])} checks"


@gate("G06 only made-up names, and the made-up-data banner is on every page")
def _():
    truth = json.loads((BASE / "data" / "_expected_totals_for_tests.json").read_text(encoding="utf-8"))
    data = json.loads((OUT / "report_data.json").read_text(encoding="utf-8"))
    text = (OUT / "report.html").read_text(encoding="utf-8")
    assert "made-up" in data["company"].lower()
    assert text.count("<b>Made-up data.</b>") == EXPECTED_PAGES, "banner missing on a page"
    customers = {row["customer"] for row in data["receivables"]["rows"]}
    assert customers <= set(truth["customers"]), f"unexpected names: {customers - set(truth['customers'])}"


@gate("G07 the report is one self-contained file: no links, scripts or outside resources")
def _():
    text = (OUT / "report.html").read_text(encoding="utf-8")
    for needle in ("http://", "https://", "<script", "<link", "<img", "<iframe", "url(", "@import"):
        assert needle not in text, f"found {needle}"


@gate("G08 same input gives the same report, byte for byte")
def _():
    other = BASE / "out_again"
    again = run("build_report.py", "--data", BASE / "data", "--out", other)
    assert again.returncode == 0
    for name in ("report.html", "report_data.json"):
        assert (OUT / name).read_bytes() == (other / name).read_bytes(), f"{name} differs between runs"
    first, second = load_workbook(OUT / "numbers_pack.xlsx"), load_workbook(other / "numbers_pack.xlsx")
    assert first.sheetnames == second.sheetnames
    for name in first.sheetnames:
        assert list(first[name].values) == list(second[name].values), f"sheet {name} differs between runs"


@gate("G09 a new month with a never-seen account still builds, and the account is flagged, not dropped")
def _():
    folder = fresh(months=4)
    built = build(folder)
    assert built.returncode == 0, built.stdout + built.stderr
    truth = json.loads((folder / "data" / "_expected_totals_for_tests.json").read_text(encoding="utf-8"))
    data = json.loads((folder / "out" / "report_data.json").read_text(encoding="utf-8"))
    assert data["month"] == "2026-12" and data["prior"] == "2026-11"
    assert data["pl"]["exact"] == truth["totals"]
    assert data["pl"]["exact"]["2026-12"]["Unmapped: Staff welfare"] == "1280.50"
    assert any("Staff welfare" in item["detail"] for item in data["review"]), "new account not in Needs review"
    assert data["pl"]["totals"]["Unmapped"]["actual"] == 1281, "new account not on the Unmapped line"
    text = (folder / "out" / "report.html").read_text(encoding="utf-8")
    assert "Unmapped items (need review)" in text
    older = build(folder, "--month", "2026-10", "--no-cover")
    assert older.returncode == 0, "an earlier month could not be rebuilt"
    text = (folder / "out" / "report.html").read_text(encoding="utf-8")
    assert "builds itself" not in text and text.count('<section class="page') == 4, "--no-cover left the cover in"


@gate("G10 unreadable lines are set aside and listed; a wrong export total fails loudly (exit 2)")
def _():
    folder = fresh()
    path = folder / "data" / "ledger_export.csv"
    rows = list(csv.reader(open(path, newline="", encoding="utf-8")))
    total_row = rows.pop()
    rows.append(["15/11/2026", "Rent", "Amount still to be confirmed", "GL-X1", "TBC"])
    rows.append(["31/02/2026", "Utilities", "Impossible date", "GL-X2", "100.00"])
    rows.append(total_row)
    csv.writer(open(path, "w", newline="", encoding="utf-8")).writerows(rows)
    built = build(folder)
    assert built.returncode == 0, built.stdout + built.stderr
    data = json.loads((folder / "out" / "report_data.json").read_text(encoding="utf-8"))
    unreadable = [item for item in data["review"] if item["issue"].startswith("Unreadable")]
    assert len(unreadable) == 2, f"expected 2 unreadable lines in Needs review, got {len(unreadable)}"
    assert data["counts"]["set aside"] == 2
    assert all(check["status"] == "ok" for check in data["checks"])

    rows[-1][-1] = "1,000,000.00"
    csv.writer(open(path, "w", newline="", encoding="utf-8")).writerows(rows)
    built = build(folder)
    assert built.returncode == 2, f"expected exit 2, got {built.returncode}"
    text = (folder / "out" / "report.html").read_text(encoding="utf-8")
    assert "Do not send this report" in text, "no warning on page 1"


@gate("G11 a missing file or missing column gives a plain message and exit 1, not a crash")
def _():
    folder = fresh()
    (folder / "data" / "budget.csv").unlink()
    built = build(folder)
    assert built.returncode == 1 and "budget.csv is missing" in built.stdout, built.stdout + built.stderr
    assert "Traceback" not in built.stderr
    folder = fresh()
    path = folder / "data" / "ledger_export.csv"
    path.write_text(path.read_text(encoding="utf-8").replace("Amount", "Value"), encoding="utf-8")
    built = build(folder)
    assert built.returncode == 1 and "no header row" in built.stdout, built.stdout + built.stderr


@gate("G13 every profit-and-loss line can be traced: its listed export lines add up to its total")
def _():
    data = json.loads((OUT / "report_data.json").read_text(encoding="utf-8"))
    book = load_workbook(OUT / "numbers_pack.xlsx")
    amounts = {row[0]: Decimal(str(row[6])) for row in list(book["Clean ledger"].values)[1:]}
    raw = list(csv.reader(open(BASE / "data" / "ledger_export.csv", newline="", encoding="utf-8")))
    traced = 0
    for section, name, actual, _, _, count, lines in list(book["Profit and loss"].values)[1:]:
        if not lines:
            continue
        numbers = [int(number) for number in lines.split(", ")]
        assert len(numbers) == count
        total = sum(amounts[number] for number in numbers)
        assert total == Decimal(data["pl"]["exact"][data["month"]][name]), f"{name}: listed lines do not add up"
        for number in numbers[:3]:  # the line numbers really point into the raw file
            assert raw[number - 1][3] and raw[number - 1][3].startswith("GL-"), f"line {number} is not a transaction"
        traced += len(numbers)
    month_rows = sum(1 for row in list(book["Clean ledger"].values)[1:] if row[2] == data["month"])
    assert traced == month_rows, f"{traced} lines traced, {month_rows} transactions in the month"
    return f"{traced} transactions traced"


@gate(f"G12 prints as exactly {EXPECTED_PAGES} A4 pages with nothing spilling over (headless Edge)")
def _():
    from snapshot import snapshot
    found = snapshot(OUT / "report.html", BASE / "print_check")
    assert found["pdf_pages"] == EXPECTED_PAGES, f"printed {found['pdf_pages']} pages"
    assert not found["spilling_pages"], f"content spills on page(s) {found['spilling_pages']}"


def main():
    width = max(len(name) for name, _, _ in results)
    for name, status, note in results:
        print(f"{status}  {name.ljust(width)}  {note}")
    passed = sum(1 for _, status, _ in results if status == "PASS")
    print(f"\n{passed}/{len(results)} gates passed")
    shutil.rmtree(BASE, ignore_errors=True)
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
