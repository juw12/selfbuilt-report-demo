"""Build the monthly management report from the raw exports. One command:

    python build_report.py

Reads   data/ledger_export.csv, data/budget.csv, data/invoice_list.csv, data/account_map.csv
Writes  out/report.html, out/numbers_pack.xlsx, out/report_data.json

Exit codes: 0 = built, 1 = an input file could not be read, 2 = built but a check failed (do not send).
Only the Python standard library and openpyxl are used. No network, no AI model.
"""
import argparse
import calendar
import csv
import html
import json
import re
import sys
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September",
               "October", "November", "December"]
MONTH_LOOKUP = {name[:3].lower(): number for number, name in enumerate(MONTH_NAMES, start=1)}
SECTIONS = ["Revenue", "Cost of sales", "Operating expenses", "Unmapped"]
UNMAPPED_LABEL = "Unmapped items (need review)"
SHOWN_DIFFERENCES = 5
BUCKETS = ["Not yet due", "1-30 days", "31-60 days", "61-90 days", "Over 90 days"]
MINUS = "\u2212"
DASH = "\u2013"


class InputError(Exception):
    """A raw file is missing or does not have the columns we need."""


# ---------------------------------------------------------------- small helpers

def norm(text):
    """'SALES-WHOLESALE ' and 'Sales - Wholesale' both become 'sales wholesale'."""
    return re.sub(r"[^a-z0-9]+", " ", text.lower().replace("&", " and ")).strip()


def parse_date(text):
    """Read 03/11/2026 (day first), 2026-11-03 or 3 Nov 2026. Returns None if unreadable."""
    text = text.strip()
    try:
        match = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", text)
        if match:
            return date(int(match[1]), int(match[2]), int(match[3]))
        match = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", text)
        if match:
            return date(int(match[3]), int(match[2]), int(match[1]))
        match = re.fullmatch(r"(\d{1,2}) ([A-Za-z]{3})[a-z]* (\d{4})", text)
        if match and match[2].lower() in MONTH_LOOKUP:
            return date(int(match[3]), MONTH_LOOKUP[match[2].lower()], int(match[1]))
    except ValueError:
        return None
    return None


def parse_amount(text):
    """Read '1,234.50', 'S$1,234.50', ' 500 ' or '(250.00)' (negative). Returns None if unreadable."""
    text = text.strip()
    negative = text.startswith("(") and text.endswith(")")
    cleaned = text.strip("()").replace("S$", "").replace("$", "").replace(",", "").strip()
    try:
        value = Decimal(cleaned)
    except InvalidOperation:
        return None
    return -value if negative else value


def dollars(value):
    return int(Decimal(value).quantize(Decimal(1), rounding=ROUND_HALF_UP))


def percent(part, whole):
    """part / |whole| as a percentage with one decimal, or None when whole is zero or missing."""
    if part is None or not whole:
        return None
    return (Decimal(part) / abs(Decimal(whole)) * 100).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def month_label(month, long=False):
    year, number = month.split("-")
    name = MONTH_NAMES[int(number) - 1]
    return f"{name} {year}" if long else f"{name[:3]} {year}"


def month_name(month):
    return MONTH_NAMES[int(month.split("-")[1]) - 1]


def day_label(day):
    return f"{day.day} {MONTH_NAMES[day.month - 1][:3]} {day.year}"


def previous_month(month):
    year, number = (int(part) for part in month.split("-"))
    return f"{year - 1}-12" if number == 1 else f"{year}-{number - 1:02d}"


def fmt_int(value):
    if value is None:
        return DASH
    return f"({-value:,})" if value < 0 else f"{value:,}"


def fmt_signed(value):
    if value is None:
        return DASH
    if value == 0:
        return "0"
    return f"+{value:,}" if value > 0 else f"{MINUS}{-value:,}"


def fmt_money(value):
    return f"{MINUS}S${-value:,}" if value < 0 else f"S${value:,}"


def fmt_cents(value):
    return f"{value:,.2f}"


def fmt_pct(value, signed=False):
    if value is None:
        return DASH
    if abs(value) >= 1000:
        return ">999%" if value > 0 else f"<{MINUS}999%"
    if signed and value > 0:
        return f"+{value}%"
    if value < 0:
        return f"{MINUS}{-value}%"
    return f"{value}%"


def read_rows(folder, name):
    path = Path(folder) / name
    if not path.exists():
        raise InputError(f"{name} is missing from {folder}")
    with open(path, newline="", encoding="utf-8-sig") as handle:
        return list(csv.reader(handle))


def find_columns(rows, name, wanted):
    """Find the header row and return (its index, {column name: position})."""
    for index, row in enumerate(rows):
        cells = [norm(cell) for cell in row]
        if all(column in cells for column in wanted):
            return index, {cell: position for position, cell in enumerate(cells) if cell}
    raise InputError(f"{name}: no header row with the columns {', '.join(wanted)}")


# ---------------------------------------------------------------- reading the raw files

def load_account_map(folder):
    rows = read_rows(folder, "account_map.csv")
    start, columns = find_columns(rows, "account_map.csv", ["account", "type"])
    lookup, order = {}, []
    for row in rows[start + 1:]:
        if not any(cell.strip() for cell in row):
            continue
        name, kind = row[columns["account"]].strip(), row[columns["type"]].strip()
        if kind not in SECTIONS[:3]:
            raise InputError(f"account_map.csv: '{name}' has type '{kind}', expected one of {SECTIONS[:3]}")
        order.append((name, kind))
        aliases = row[columns["also written as"]].split("|") if "also written as" in columns else []
        for spelling in [name] + aliases:
            if spelling.strip():
                lookup[norm(spelling)] = name
    return lookup, order


def load_ledger(folder, lookup):
    """Clean the ledger export. Nothing is dropped silently: every line is counted somewhere."""
    rows = read_rows(folder, "ledger_export.csv")
    start, columns = find_columns(rows, "ledger_export.csv", ["date", "account", "amount"])
    header = [norm(cell) for cell in rows[start]]
    width = len(rows[start])
    counts = Counter({"lines read": len(rows), "title lines": start, "header rows": 1})
    kept, log, review, export_totals = [], [], [], []

    for line_number, row in enumerate(rows[start + 1:], start=start + 2):
        row = row + [""] * (width - len(row))
        if not any(cell.strip() for cell in row):
            counts["blank lines"] += 1
            continue
        if [norm(cell) for cell in row] == header:
            counts["header rows"] += 1
            continue
        raw_date, raw_account, raw_amount = (row[columns[key]] for key in ("date", "account", "amount"))
        description = row[columns["description"]].strip() if "description" in columns else ""
        ref = row[columns["ref"]].strip() if "ref" in columns else ""
        if not raw_date.strip() and any(norm(cell).startswith("total") for cell in row):
            counts["total rows"] += 1
            export_totals.append(parse_amount(raw_amount))
            continue

        day, amount = parse_date(raw_date), parse_amount(raw_amount)
        if day is None or amount is None:
            counts["set aside"] += 1
            problem = "date" if day is None else "amount"
            review.append({"line": line_number, "issue": f"Unreadable {problem}, left out of the totals",
                           "detail": f"{raw_date.strip()} | {raw_account.strip()} | {description} | {raw_amount.strip()}"})
            continue

        account = lookup.get(norm(raw_account))
        if account is None:
            account = f"Unmapped: {raw_account.strip()}"
            review.append({"line": line_number, "issue": "Account not in the mapping, kept on the 'Unmapped' line",
                           "detail": f"{raw_account.strip()} | {description} | {fmt_cents(amount)} | {day_label(day)}"})
        if raw_date.strip() != day.isoformat():
            counts["dates put into one format"] += 1
            log.append((line_number, "Date format", raw_date, day.isoformat()))
        if raw_amount != str(amount):
            counts["amounts turned from text into numbers"] += 1
            log.append((line_number, "Amount as text", raw_amount, str(amount)))
        if raw_account != account and not account.startswith("Unmapped: "):
            counts["account names standardised"] += 1
            log.append((line_number, "Account name", raw_account, account))
        kept.append({"line": line_number, "date": day, "month": f"{day.year}-{day.month:02d}", "account": account,
                     "description": description, "ref": ref, "amount": amount})

    seen = Counter((row["date"], row["account"], row["description"], row["ref"], row["amount"]) for row in kept)
    for row in kept:
        key = (row["date"], row["account"], row["description"], row["ref"], row["amount"])
        if seen[key] > 1:
            review.append({"line": row["line"], "issue": "Possible duplicate, kept in the totals",
                           "detail": f"{row['account']} | {row['description']} | {row['ref']} | "
                                     f"{fmt_cents(row['amount'])} | {day_label(row['date'])}"})
    counts["transactions kept"] = len(kept)
    return kept, counts, log, review, export_totals


def load_budget(folder, lookup):
    rows = read_rows(folder, "budget.csv")
    start, columns = find_columns(rows, "budget.csv", ["account"])
    months = [cell.strip() for cell in rows[start] if re.fullmatch(r"\d{4}-\d{2}", cell.strip())]
    budget, review = {month: {} for month in months}, []
    for line_number, row in enumerate(rows[start + 1:], start=start + 2):
        if not any(cell.strip() for cell in row):
            continue
        account = lookup.get(norm(row[columns["account"]]))
        if account is None:
            review.append({"line": line_number, "issue": "Budget line for an account not in the mapping, ignored",
                           "detail": row[columns["account"]].strip()})
            continue
        for month in months:
            value = parse_amount(row[columns[norm(month)]])
            if value is not None:
                budget[month][account] = value
    return budget, review


def load_invoices(folder):
    rows = read_rows(folder, "invoice_list.csv")
    wanted = ["invoice no", "customer", "invoice date", "due date", "amount", "paid"]
    start, columns = find_columns(rows, "invoice_list.csv", wanted)
    invoices, review = [], []
    for line_number, row in enumerate(rows[start + 1:], start=start + 2):
        if not any(cell.strip() for cell in row):
            continue
        values = {key: row[columns[key]].strip() for key in wanted}
        issued, due = parse_date(values["invoice date"]), parse_date(values["due date"])
        amount, paid = parse_amount(values["amount"]), parse_amount(values["paid"])
        if None in (issued, due, amount, paid):
            review.append({"line": line_number, "issue": "Invoice line unreadable, left out of receivables",
                           "detail": " | ".join(values.values())})
            continue
        invoices.append({"number": values["invoice no"], "customer": values["customer"], "issued": issued,
                         "due": due, "amount": amount, "paid": paid})
    return invoices, review


# ---------------------------------------------------------------- the numbers

def build_profit_and_loss(ledger, budget, account_order, month, prior):
    exact = {}
    for row in ledger:
        month_totals = exact.setdefault(row["month"], {})
        month_totals[row["account"]] = month_totals.get(row["account"], Decimal(0)) + row["amount"]

    accounts = list(account_order)
    for name in sorted({row["account"] for row in ledger if row["account"].startswith("Unmapped: ")}):
        accounts.append((name, "Unmapped"))

    def rounded(source, name):
        return dollars(source[name]) if name in source else None

    lines = []
    for name, section in accounts:
        line = {"name": name, "section": section,
                "actual": rounded(exact.get(month, {}), name) or 0,
                "prior": (rounded(exact.get(prior, {}), name) or 0) if prior else None,
                "budget": rounded(budget.get(month, {}), name),
                "source_lines": [row["line"] for row in ledger if row["month"] == month and row["account"] == name]}
        if line["actual"] or line["prior"] or line["budget"]:
            lines.append(line)

    def section_total(section):
        chosen = [line for line in lines if line["section"] == section]
        budgets = [line["budget"] for line in chosen if line["budget"] is not None]
        return {"actual": sum(line["actual"] for line in chosen),
                "prior": sum(line["prior"] for line in chosen) if prior else None,
                "budget": sum(budgets) if budgets or section != "Unmapped" else None}

    totals = {section: section_total(section) for section in SECTIONS}

    def combine(signs):
        result = {}
        for column in ("actual", "prior", "budget"):
            if column == "prior" and not prior:
                result[column] = None
                continue
            result[column] = sum(sign * (totals[section][column] or 0) for section, sign in signs.items())
        return result

    gross = combine({"Revenue": 1, "Cost of sales": -1})
    net = combine({"Revenue": 1, "Cost of sales": -1, "Operating expenses": -1, "Unmapped": -1})
    margin = {column: percent(gross[column], totals["Revenue"][column]) for column in ("actual", "prior", "budget")}
    exact_net = sum((amount if dict(accounts).get(name) == "Revenue" else -amount)
                    for name, amount in exact.get(month, {}).items())
    return {"lines": lines, "totals": totals, "gross": gross, "net": net, "margin": margin,
            "exact": exact, "exact_net": exact_net}


def biggest_mover(ledger, account, month, prior):
    """Inside one account, the description whose monthly total changed most since the prior month."""
    now, before, earlier, dates = {}, {}, set(), {}
    for row in ledger:
        if row["account"] != account:
            continue
        name = row["description"]
        if row["month"] == month:
            now[name] = now.get(name, Decimal(0)) + row["amount"]
            dates.setdefault(name, []).append(row["date"])
        elif row["month"] < month:
            earlier.add(name)
            if row["month"] == prior:
                before[name] = before.get(name, Decimal(0)) + row["amount"]
    if not now and not before:
        return None
    if not prior:
        name = max(sorted(now), key=lambda item: abs(now[item]))
        kind = "largest"
    else:
        moves = {item: now.get(item, Decimal(0)) - before.get(item, Decimal(0)) for item in set(now) | set(before)}
        name = max(sorted(moves), key=lambda item: abs(moves[item]))
        kind = "new" if name not in earlier else "gone" if name not in now else "moved"
    shown_now, shown_before = dollars(now.get(name, 0)), dollars(before.get(name, 0))
    one_date = dates[name][0] if len(dates.get(name, [])) == 1 else None
    return {"kind": kind, "description": name, "now": shown_now, "before": shown_before,
            "change": shown_now - shown_before, "date": one_date}


def mover_text(mover):
    if mover is None:
        return DASH
    when = f" on {day_label(mover['date'])}" if mover["date"] else ""
    if mover["kind"] == "new":
        return f"New: {mover['description']}, {fmt_int(mover['now'])}{when}"
    if mover["kind"] == "largest":
        return f"Largest: {mover['description']}, {fmt_int(mover['now'])}{when}"
    if mover["kind"] == "gone":
        return f"None this month: {mover['description']} (was {fmt_int(mover['before'])})"
    return f"{mover['description']}: {fmt_int(mover['now'])}, was {fmt_int(mover['before'])} ({fmt_signed(mover['change'])})"


def build_variances(pl, ledger, month, prior):
    """Accounts ranked by how far they moved profit away from budget, each with what changed most inside it."""
    result = []
    for line in pl["lines"]:
        if line["budget"] is None:
            continue
        difference = line["actual"] - line["budget"]
        if difference == 0:
            continue
        good = difference > 0 if line["section"] == "Revenue" else difference < 0
        result.append({"name": line["name"], "section": line["section"], "actual": line["actual"],
                       "budget": line["budget"], "difference": difference, "good": good,
                       "pct": percent(difference, line["budget"]),
                       "mover": biggest_mover(ledger, line["name"], month, prior)})
    result.sort(key=lambda item: (-abs(item["difference"]), item["name"]))
    return result


def build_receivables(invoices, as_of):
    rows = []
    for invoice in invoices:
        outstanding = invoice["amount"] - invoice["paid"]
        if invoice["issued"] > as_of or outstanding <= 0:
            continue
        days = (as_of - invoice["due"]).days
        bucket = 0 if days <= 0 else 1 if days <= 30 else 2 if days <= 60 else 3 if days <= 90 else 4
        rows.append({**invoice, "outstanding": outstanding, "shown": dollars(outstanding),
                     "days": max(days, 0), "bucket": bucket})
    customers = {}
    for row in rows:
        customers.setdefault(row["customer"], [0] * 5)[row["bucket"]] += row["shown"]
    by_customer = sorted(([name] + cells + [sum(cells)] for name, cells in customers.items()),
                         key=lambda item: (-item[-1], item[0]))
    bucket_totals = [sum(item[1 + index] for item in by_customer) for index in range(5)]
    overdue = sorted((row for row in rows if row["bucket"] >= 1), key=lambda row: (-row["days"], row["number"]))
    return {"rows": rows, "by_customer": by_customer, "bucket_totals": bucket_totals,
            "total": sum(bucket_totals), "overdue": overdue,
            "exact_total": sum((row["outstanding"] for row in rows), Decimal(0))}


def build_checks(ledger, counts, export_totals, pl, receivables, months, month):
    checks = []

    def add(name, left, right, passed, note=""):
        checks.append({"name": name, "left": left, "right": right, "status": "ok" if passed else "FAILED",
                       "note": note})

    removed = sum(counts[key] for key in ("title lines", "header rows", "blank lines", "total rows", "set aside"))
    add("Every line of the export is accounted for",
        f"{counts['lines read']:,} lines read",
        f"{counts['transactions kept']:,} kept + {removed:,} not transactions",
        counts["lines read"] == counts["transactions kept"] + removed,
        "titles, repeated headers, blank lines, total rows and unreadable lines are counted, never ignored")

    kept_total = sum((row["amount"] for row in ledger), Decimal(0))
    readable = [value for value in export_totals if value is not None]
    if readable:
        add("Our total equals the export's own total row", f"{fmt_cents(readable[-1])} total row",
            f"{fmt_cents(kept_total)} sum of kept rows", kept_total == readable[-1],
            "if these differ, a transaction was lost or misread")
    else:
        checks.append({"name": "Our total equals the export's own total row", "left": fmt_cents(kept_total),
                       "right": "the export has no total row", "status": "not possible", "note": ""})

    month_rows = [row for row in ledger if row["month"] == month]
    on_lines = sum(1 for row in month_rows if any(line["name"] == row["account"] for line in pl["lines"]))
    unmapped = sum(1 for row in month_rows if row["account"].startswith("Unmapped: "))
    add("Every transaction of the month sits on a report line", f"{len(month_rows):,} transactions",
        f"{on_lines:,} on report lines ({unmapped} of them on 'Unmapped')", on_lines == len(month_rows))

    rounding = Decimal(pl["net"]["actual"]) - pl["exact_net"]
    add("Net profit on the page equals the ledger to the cent, apart from rounding",
        f"{fmt_cents(pl['exact_net'])} ledger", f"{pl['net']['actual']:,} on the page",
        abs(rounding) <= Decimal(len(pl["lines"])) / 2,
        f"rounding difference {fmt_cents(rounding)}; each line is rounded to the dollar, totals add the rounded lines")

    run = [months[0]]
    while run[-1] != months[-1] and len(run) < 240:
        year, number = (int(part) for part in run[-1].split("-"))
        run.append(f"{year + 1}-01" if number == 12 else f"{year}-{number + 1:02d}")
    add("Dates form an unbroken run of months", f"{len(months)} months with transactions",
        f"{month_label(months[0])} to {month_label(months[-1])}", run == months,
        "03/11/2026 is read day-first (3 November); a misread date would land in a stray month")

    add("Receivables buckets add up to the open invoices", f"{fmt_cents(receivables['exact_total'])} open invoices",
        f"{receivables['total']:,} in the buckets",
        abs(Decimal(receivables["total"]) - receivables["exact_total"]) <= Decimal(len(receivables["rows"])) / 2)
    return checks


class Facts:
    """Every figure in the commentary is registered here with where it comes from."""

    def __init__(self):
        self.items = {}

    def add(self, key, text, source):
        self.items[key] = {"text": text, "source": source}
        return "{{" + key + "}}"


def build_commentary(pl, variances, receivables, review_count, month, prior):
    facts, sentences = Facts(), []
    revenue, net, margin = pl["totals"]["Revenue"], pl["net"], pl["margin"]
    table = "Profit and loss table"

    def gap(key, value, base, source):
        """'S$1,200 (5.0%)' as two traced figures."""
        amount = facts.add(f"{key}.amount", fmt_money(abs(value - base)), source)
        share = facts.add(f"{key}.pct", fmt_pct(abs(percent(value - base, base) or 0)), source)
        return f"{amount} ({share})"

    text = f"Revenue for {facts.add('month', month_label(month, long=True), 'Report month')} was " \
           f"{facts.add('revenue', fmt_money(revenue['actual']), table + ', Total revenue')}"
    if prior:
        word = "higher" if revenue["actual"] >= revenue["prior"] else "lower"
        text += f", {gap('revenue.change', revenue['actual'], revenue['prior'], table + ', Total revenue, change')} " \
                f"{word} than {month_name(prior)}"
    word = "above" if revenue["actual"] >= revenue["budget"] else "below"
    text += f" and {gap('revenue.budget', revenue['actual'], revenue['budget'], table + ', Total revenue, vs budget')} " \
            f"{word} budget."
    short = [item for item in variances[:SHOWN_DIFFERENCES] if item["section"] == "Revenue" and not item["good"]]
    if short and revenue["actual"] < revenue["budget"]:
        source = f"Differences from budget table, {short[0]['name']}"
        lead = "The larger shortfall was" if len(short) > 1 else "The shortfall was in"
        text += f" {lead} {short[0]['name']}, " \
                f"{facts.add('revenue.short', fmt_money(-short[0]['difference']), source)} under its budget."
    sentences.append(text)

    text = f"Gross margin was {facts.add('margin', fmt_pct(margin['actual']), table + ', Gross margin')}"
    if prior:
        text += f", against {facts.add('margin.prior', fmt_pct(margin['prior']), table + ', Gross margin')} " \
                f"in {month_name(prior)}"
    text += f" and {facts.add('margin.budget', fmt_pct(margin['budget']), table + ', Gross margin')} in the budget."
    cost_of_sales = pl["totals"]["Cost of sales"]
    if prior and margin["prior"] is not None and margin["prior"] - margin["actual"] >= Decimal("0.5"):
        cost_growth = percent(cost_of_sales["actual"] - cost_of_sales["prior"], cost_of_sales["prior"])
        sales_growth = percent(revenue["actual"] - revenue["prior"], revenue["prior"])
        if cost_growth and sales_growth and cost_growth > sales_growth > 0:
            text += f" Cost of sales grew {facts.add('cogs.growth', fmt_pct(cost_growth), table + ', Total cost of sales, change %')}" \
                    f" while revenue grew {facts.add('revenue.growth', fmt_pct(sales_growth), table + ', Total revenue, change %')}."
    sentences.append(text)

    costs = pl["totals"]["Operating expenses"]
    word = "over" if costs["actual"] > costs["budget"] else "under"
    text = f"Operating expenses were {facts.add('opex', fmt_money(costs['actual']), table + ', Total operating expenses')}, " \
           f"{facts.add('opex.budget', fmt_money(abs(costs['actual'] - costs['budget'])), table + ', Total operating expenses, vs budget')} " \
           f"{word} budget."
    shown = variances[:SHOWN_DIFFERENCES]
    over = [item for item in shown if item["section"] == "Operating expenses" and not item["good"]][:2]
    for position, item in enumerate(over):
        source = f"Differences from budget table, {item['name']}"
        lead = " Furthest over budget: " if position == 0 else " Next: "
        text += f"{lead}{item['name']}, {facts.add(f'over{position}.amount', fmt_money(item['difference']), source)} over"
        mover = item["mover"]
        if mover and mover["kind"] == "new":
            text += f" (mainly \u201c{mover['description']}\u201d, " \
                    f"{facts.add(f'over{position}.item', fmt_money(mover['now']), source)}"
            if mover["date"]:
                text += f" on {facts.add(f'over{position}.date', day_label(mover['date']), source)}"
            text += ", not seen in earlier months)"
        elif mover and mover["kind"] == "moved" and mover["change"]:
            word = "higher" if mover["change"] > 0 else "lower"
            text += f" (biggest change since {month_name(prior)}: \u201c{mover['description']}\u201d, " \
                    f"{facts.add(f'over{position}.item', fmt_money(abs(mover['change'])), source)} {word})"
        text += "."
    under = [item for item in shown if item["section"] == "Operating expenses" and item["good"]][:1]
    for item in under:
        source = f"Differences from budget table, {item['name']}"
        text += f" Furthest under budget: {item['name']}, " \
                f"{facts.add('under.amount', fmt_money(-item['difference']), source)} under."
    sentences.append(text)

    word = "Net profit" if net["actual"] >= 0 else "Net loss"
    text = f"{word} was {facts.add('net', fmt_money(abs(net['actual'])), table + ', Net profit')} ("
    if prior:
        text += f"{month_name(prior)}: {facts.add('net.prior', fmt_money(net['prior']), table + ', Net profit')}; "
    text += f"budget: {facts.add('net.budget', fmt_money(net['budget']), table + ', Net profit')})."
    sentences.append(text)

    if receivables["rows"]:
        source = "Receivables table"
        past_due = sum(receivables["bucket_totals"][1:])
        old = sum(receivables["bucket_totals"][3:])
        text = f"Customers owe {facts.add('owed', fmt_money(receivables['total']), source + ', Total')} in total; " \
               f"{facts.add('owed.pastdue', fmt_money(past_due), source + ', Past due')} of it is past its due date."
        old_invoices = [row for row in receivables["overdue"] if row["bucket"] >= 3]
        if old_invoices:
            worst = max(old_invoices, key=lambda row: (row["shown"], row["number"]))
            source = "Overdue invoices table"
            text += f" {facts.add('owed.old', fmt_money(old), 'Receivables table, 61-90 days + Over 90 days')} is more " \
                    f"than {facts.add('threshold', '60', 'Receivables table, row More than 60 days overdue')} " \
                    f"days overdue. The largest is {worst['customer']}: " \
                    f"{facts.add('worst.amount', fmt_money(worst['shown']), source)} on invoice " \
                    f"{facts.add('worst.invoice', worst['number'], source)}, " \
                    f"{facts.add('worst.days', str(worst['days']), source)} days overdue."
        sentences.append(text)

    if review_count:
        noun = "item needs" if review_count == 1 else "items need"
        sentences.append(f"{facts.add('review', str(review_count), 'Needs review list')} {noun} a person to look "
                         f"before this report is final (see \u201cNeeds review\u201d on the last page).")
    return sentences, facts.items


# ---------------------------------------------------------------- HTML

CSS = """
*{box-sizing:border-box}
body{margin:0;background:#e9edf2;color:#1b2533;font:10.5pt/1.45 'Segoe UI',Arial,Helvetica,sans-serif}
.page{width:210mm;min-height:297mm;margin:8mm auto;padding:11mm 15mm 16mm;background:#fff;position:relative}
.banner{background:#fff4d6;border:1px solid #e0b84a;color:#5b4400;padding:2.2mm 4mm;font-size:9.5pt;margin-bottom:6mm}
.banner.thin{padding:1mm 4mm;font-size:8.5pt;margin-bottom:4mm}
.two{display:grid;grid-template-columns:1fr 1fr;gap:8mm;align-items:start}
pre.raw{font:7.6pt/1.5 Consolas,'Courier New',monospace;background:#f6f6f2;border:1px solid #d6d6cc;padding:3mm 4mm;margin:0;white-space:pre;overflow:hidden}
.stats{display:grid;grid-template-columns:repeat(5,1fr);gap:3mm}
.stat{border:1px solid #cfd7e2;border-top:3px solid #1f3a5f;padding:2.5mm;font-size:8.5pt;color:#3d4a5c}
.stat b{display:block;font-size:15pt;color:#1f3a5f;font-weight:600}
.cover ul{margin:0;padding-left:5mm}.cover li{margin-bottom:1.2mm}
.alert{background:#fde8e6;border:1px solid #b3261e;color:#7a1610;padding:3mm 4mm;font-weight:600;margin-bottom:5mm}
h1{font-size:20pt;margin:0;color:#1f3a5f}
h2{font-size:13pt;margin:0 0 3mm;color:#1f3a5f;border-bottom:1.5px solid #1f3a5f;padding-bottom:1.5mm}
h3{font-size:10.5pt;margin:4.5mm 0 2mm;color:#1f3a5f}
.sub{color:#5a6778;margin:1mm 0 6mm}
.tiles{display:grid;grid-template-columns:repeat(4,1fr);gap:4mm;margin-bottom:6mm}
.tile{border:1px solid #cfd7e2;border-top:3px solid #1f3a5f;padding:3mm}
.tile .label{font-size:8.5pt;color:#5a6778;text-transform:uppercase;letter-spacing:.04em}
.tile .value{font-size:17pt;font-weight:600;margin:1mm 0}
.tile .delta{font-size:8.5pt}
.good{color:#17694b}.bad{color:#b3261e}
.commentary{border-left:3px solid #1f3a5f;background:#f5f8fb;padding:3mm 5mm;margin-bottom:6mm}
.commentary .draft{font-size:8.5pt;color:#5a6778;margin-bottom:1.5mm}
.commentary ul{margin:0;padding-left:5mm}.commentary li{margin-bottom:1.6mm}
.fig{font-weight:600;border-bottom:1px dotted #8a97a8;cursor:help}
table{border-collapse:collapse;width:100%;font-size:9pt}
th,td{padding:1mm 1.6mm;text-align:right;white-space:nowrap}
th:first-child,td:first-child{text-align:left;white-space:normal}
td.text,th.text{text-align:left;white-space:normal}
thead th{border-bottom:1.5px solid #1f3a5f;color:#1f3a5f;font-weight:600;vertical-align:bottom}
tbody td{border-bottom:1px solid #e3e8ef}
tr.section td{font-weight:600;color:#1f3a5f;padding-top:2.5mm;border-bottom:none}
tr.subtotal td{font-weight:600;border-top:1px solid #1b2533}
tr.total td{font-weight:700;border-top:1.5px solid #1b2533;border-bottom:3px double #1b2533;background:#f5f8fb}
tr.ratio td{font-style:italic;color:#3d4a5c}
td.indent{padding-left:5mm}
.note{font-size:8.5pt;color:#5a6778;margin-top:2mm}
.ok{color:#17694b;font-weight:700}.failed{color:#b3261e;font-weight:700}
.footer{position:absolute;left:15mm;right:15mm;bottom:7mm;font-size:8pt;color:#7a8696;
 border-top:1px solid #e3e8ef;padding-top:1.5mm;display:flex;justify-content:space-between}
svg text{font-family:'Segoe UI',Arial,Helvetica,sans-serif}
@page{size:A4;margin:0}
@media print{body{background:#fff}.page{margin:0;height:297mm;min-height:0;overflow:hidden;page-break-after:always}
 .page:last-child{page-break-after:auto}}
"""


def esc(value):
    return html.escape(str(value))


def tone(good):
    return "" if good is None else ("good" if good else "bad")


def bar_chart(groups, series, width=660, height=210):
    """Grouped vertical bars. groups: labels; series: [(name, colour, [values])]."""
    top, bottom, left = 22, 40, 8
    highest = max([1] + [value for _, _, values in series for value in values])
    lowest = min([0] + [value for _, _, values in series for value in values])
    scale = (height - top - bottom) / (highest - lowest)
    zero = top + highest * scale
    group_width = (width - 2 * left) / len(groups)
    bar_width = min(46, group_width * 0.8 / len(series))
    parts = [f'<svg viewBox="0 0 {width} {height}" width="100%" role="img">',
             f'<line x1="{left}" x2="{width - left}" y1="{zero:.1f}" y2="{zero:.1f}" stroke="#1b2533" stroke-width="1"/>']
    for group_index, label in enumerate(groups):
        centre = left + group_width * (group_index + 0.5)
        start = centre - bar_width * len(series) / 2
        for series_index, (_, colour, values) in enumerate(series):
            value = values[group_index]
            bar_height = abs(value) * scale
            x = start + series_index * bar_width
            y = zero - bar_height if value >= 0 else zero
            parts.append(f'<rect x="{x + 1.5:.1f}" y="{y:.1f}" width="{bar_width - 3:.1f}" height="{bar_height:.1f}" '
                         f'fill="{colour}"/>')
            label_y = y - 4 if value >= 0 else y + bar_height + 11
            parts.append(f'<text x="{x + bar_width / 2:.1f}" y="{label_y:.1f}" font-size="9" text-anchor="middle" '
                         f'fill="#1b2533">{esc(fmt_int(value))}</text>')
        parts.append(f'<text x="{centre:.1f}" y="{height - bottom + 15:.1f}" font-size="10" text-anchor="middle" '
                     f'fill="#1b2533">{esc(label)}</text>')
    x = left
    for name, colour, _ in series:
        parts.append(f'<rect x="{x}" y="{height - 12}" width="10" height="10" fill="{colour}"/>')
        parts.append(f'<text x="{x + 14}" y="{height - 3}" font-size="9.5" fill="#1b2533">{esc(name)}</text>')
        x += 24 + len(name) * 5.6
    parts.append("</svg>")
    return "".join(parts)


def render_commentary(sentences, facts):
    def span(match):
        fact = facts[match[1]]
        return f'<span class="fig" data-key="{esc(match[1])}" title="From: {esc(fact["source"])}">{esc(fact["text"])}</span>'

    items = "".join("<li>" + re.sub(r"\{\{(.+?)\}\}", span, esc(sentence)) + "</li>" for sentence in sentences)
    return ('<div class="commentary" id="commentary"><div class="draft">Draft commentary, written by fixed rules from '
            'the tables in this pack, for the accountant to edit. Every underlined figure is copied from a table; '
            f'hover to see which.</div><ul>{items}</ul></div>')


def plain_commentary(sentences, facts):
    return [re.sub(r"\{\{(.+?)\}\}", lambda match: facts[match[1]]["text"], sentence) for sentence in sentences]


def render_pl_table(pl, month, prior):
    def cells(values, cost, ratio=False):
        actual, before, budget = values["actual"], values["prior"], values["budget"]
        change = None if before is None else actual - before
        gap = None if budget is None else actual - budget
        if ratio:
            show = [fmt_pct(actual), fmt_pct(before), DASH if change is None else fmt_signed(change) + " pts", "",
                    fmt_pct(budget), DASH if gap is None else fmt_signed(gap) + " pts", ""]
        else:
            show = [fmt_int(actual), fmt_int(before), fmt_signed(change), fmt_pct(percent(change, before), True),
                    fmt_int(budget), fmt_signed(gap), fmt_pct(percent(gap, budget), True)]
        good = None if not gap else (gap < 0 if cost else gap > 0)
        out = ""
        for position, text in enumerate(show):
            css = f' class="{tone(good)}"' if position >= 5 and good is not None else ""
            out += f"<td{css}>{esc(text)}</td>"
        return out

    labels = {"Revenue": "Total revenue", "Cost of sales": "Total cost of sales",
              "Operating expenses": "Total operating expenses", "Unmapped": UNMAPPED_LABEL}
    body = ""
    for section in SECTIONS:
        lines = [line for line in pl["lines"] if line["section"] == section]
        if not lines:
            continue
        if section != "Unmapped":
            body += f'<tr class="section"><td colspan="8">{esc(section)}</td></tr>'
            for line in lines:
                body += f'<tr data-section="{esc(section)}"><td class="indent">{esc(line["name"])}</td>' \
                        f'{cells(line, section != "Revenue")}</tr>'
        body += f'<tr class="subtotal" data-total="{esc(section)}"><td>{esc(labels[section])}</td>' \
                f'{cells(pl["totals"][section], section != "Revenue")}</tr>'
        if section == "Cost of sales":
            body += f'<tr class="subtotal" data-total="Gross"><td>Gross profit</td>{cells(pl["gross"], False)}</tr>'
            body += f'<tr class="ratio"><td>Gross margin</td>{cells(pl["margin"], False, ratio=True)}</tr>'
    body += f'<tr class="total" data-total="Net"><td>Net profit</td>{cells(pl["net"], False)}</tr>'
    before = month_label(prior) if prior else "Prior month"
    return (f'<table id="pl"><thead><tr><th>S$</th><th>{esc(month_label(month))}</th><th>{esc(before)}</th>'
            f'<th>Change</th><th>Change %</th><th>Budget</th><th>vs budget</th><th>vs budget %</th></tr></thead>'
            f'<tbody>{body}</tbody></table>')


def render_cover(data, passed):
    """Demo cover: the raw input, what comes out, and what stops being done by hand."""
    counts = data["counts"]
    fixes = sum(counts.get(key, 0) for key in ("dates put into one format", "amounts turned from text into numbers",
                                                 "account names standardised"))
    stats = [(f'{counts["lines read"]:,} \u2192 {counts["transactions kept"]:,}', "raw lines in, clean transactions out"),
             (f"{fixes:,}", "fixes to dates, amounts stored as text and account names"),
             (f'{passed} of {len(data["checks"])}', "checks passed, including the export\u2019s own total row"),
             (f'{len(data["review"])}', "items flagged for a person; nothing dropped silently"),
             ("4 pages", "plus an Excel numbers pack with every cleaned line")]
    tiles = "".join(f'<div class="stat"><b>{esc(big)}</b>{esc(small)}</div>' for big, small in stats)
    by_hand = ["Copying the exports into the report template", "Fixing dates and numbers stored as text",
               "Matching account names to the report lines", "Rebuilding actual against budget and last month",
               "Ageing the unpaid invoices", "Writing the first draft of the commentary",
               "Ticking the totals back to the ledger"]
    stays = ["Looking at the \u201cNeeds review\u201d list", "Editing the draft commentary",
             "Deciding what the numbers mean", "Signing off before it goes to the client"]
    return ('<section class="page cover"><div class="banner"><b>Made-up data.</b> Demo for a company that does not '
            'exist. Every name and figure was generated for this demo.</div>'
            '<h1>This monthly report builds itself</h1>'
            '<div class="sub">One command turns the raw exports below into the checked 4-page pack that follows.</div>'
            '<h3>What goes in: the ledger export, exactly as the system writes it</h3>'
            f'<pre class="raw">{esc(chr(10).join(data["raw_sample"]))}</pre>'
            '<div class="note">Three date formats, amounts stored as text with S$ and commas, brackets for negatives, '
            'several spellings of one account, a header repeated mid-file, a total row at the end. '
            'Two more files go in: budget.csv and invoice_list.csv.</div>'
            f'<h3>What comes out for {esc(month_label(data["month"], long=True))}</h3><div class="stats">{tiles}</div>'
            '<div class="two"><div><h3>What stops being done by hand each month</h3><ul>'
            + "".join(f"<li>{esc(item)}</li>" for item in by_hand) + "</ul></div>"
            '<div><h3>What stays with the accountant</h3><ul>'
            + "".join(f"<li>{esc(item)}</li>" for item in stays) + "</ul></div></div>"
            f'<div class="footer"><span>{esc(data["company"])} \u00b7 demo cover, not part of the report pack</span>'
            '<span>The report starts on the next page</span></div></section>')


def raw_sample(folder):
    """A few untouched lines of the ledger export: the top, a repeated header, a bracketed negative, the end."""
    lines = (Path(folder) / "ledger_export.csv").read_text(encoding="utf-8-sig").splitlines()
    header = next((index for index, line in enumerate(lines) if norm(line).startswith("date account")), 0)
    repeat = next((index for index in range(header + 1, len(lines)) if lines[index] == lines[header]), None)
    negative = next((index for index in range(header + 1, len(lines)) if ',"(' in lines[index] or ",(" in lines[index]),
                    None)
    wanted = set(range(0, min(header + 6, len(lines)))) | set(range(max(len(lines) - 3, 0), len(lines)))
    if repeat:
        wanted |= {repeat - 2, repeat - 1, repeat, repeat + 1}
    if negative:
        wanted.add(negative)
    sample, last = [], -1
    for index in sorted(wanted):
        if index != last + 1:
            sample.append("   ...")
        sample.append(f"{index + 1:>4}  {lines[index]}")
        last = index
    return sample


def render_html(data):
    month, prior, pl, receivables = data["month"], data["prior"], data["pl"], data["receivables"]
    company, title = data["company"], month_label(data["month"], long=True)
    failed = [check for check in data["checks"] if check["status"] == "FAILED"]
    passed = sum(1 for check in data["checks"] if check["status"] == "ok")
    total_pages = 4
    pages = []

    def page(number, body):
        banner = '<div class="banner"><b>Made-up data.</b> Demo report for a company that does not exist. ' \
                 'Every name and figure was generated for this demo.</div>'
        if number > 1:
            banner = '<div class="banner thin"><b>Made-up data.</b> Demo report, the company does not exist.</div>'
        alert = ""
        if failed and number == 1:
            alert = f'<div class="alert">{len(failed)} check(s) FAILED. Do not send this report. ' \
                    f'See \u201cChecks\u201d on the last page.</div>'
        footer = f'<div class="footer"><span>{esc(company)} \u00b7 Management report \u00b7 {esc(title)} \u00b7 ' \
                 f'made-up data</span><span>Page {number} of {total_pages}</span></div>'
        pages.append(f'<section class="page">{banner}{alert}{body}{footer}</section>')

    # --- page 1: summary
    revenue, costs, net, margin = pl["totals"]["Revenue"], pl["totals"]["Operating expenses"], pl["net"], pl["margin"]

    def delta(label, value, base, cost=False, points=False):
        if base is None:
            return ""
        gap = value - base
        good = None if gap == 0 else (gap < 0 if cost else gap > 0)
        if points:
            text = f"{fmt_signed(gap)} pts"
        else:
            text = f"{fmt_signed(gap)} ({fmt_pct(percent(gap, base), True)})"
        return f'<div class="delta {tone(good)}">{esc(label)}: {esc(text)}</div>'

    def tile(label, shown, values, cost=False, points=False):
        before = delta(f"vs {month_name(prior)}", values["actual"], values["prior"], cost, points) if prior else ""
        return (f'<div class="tile"><div class="label">{esc(label)}</div><div class="value">{esc(shown)}</div>'
                f'{before}{delta("vs budget", values["actual"], values["budget"], cost, points)}</div>')

    tiles = '<div class="tiles" id="tiles">' \
            + tile("Revenue", fmt_money(revenue["actual"]), revenue) \
            + tile("Gross margin", fmt_pct(margin["actual"]), margin, points=True) \
            + tile("Operating expenses", fmt_money(costs["actual"]), costs, cost=True) \
            + tile("Net profit", fmt_money(net["actual"]), net) + "</div>"
    trend = data["trend"]
    chart = bar_chart([month_label(item["month"]) for item in trend],
                      [("Revenue", "#1f3a5f", [item["revenue"] for item in trend]),
                       ("Gross profit", "#6f8fb3", [item["gross"] for item in trend]),
                       ("Net profit", "#c9a227", [item["net"] for item in trend])], height=175)
    page(1, f'<h1>{esc(company)}</h1><div class="sub">Monthly management report \u00b7 {esc(title)} \u00b7 '
            f'amounts in Singapore dollars</div>{tiles}{render_commentary(data["commentary"], data["facts"])}'
            '<h3>Largest differences from budget (S$)</h3>{VARIANCES}'
            f'<div class="note" id="built-from">Built by one command from 3 raw exports: '
            f'{data["counts"]["lines read"]:,} ledger lines read, {data["counts"]["transactions kept"]:,} transactions '
            f'kept, {passed} of {len(data["checks"])} checks passed, {len(data["review"])} items need review. '
            'Details on the last page.</div>')

    # --- page 2: profit and loss
    rows = ""
    for item in data["variances"][:SHOWN_DIFFERENCES]:
        driver = mover_text(item["mover"])
        rows += (f'<tr><td>{esc(item["name"])}</td><td>{fmt_int(item["actual"])}</td><td>{fmt_int(item["budget"])}</td>'
                 f'<td class="{tone(item["good"])}">{esc(fmt_signed(item["difference"]))}</td>'
                 f'<td class="{tone(item["good"])}">{"helps profit" if item["good"] else "hurts profit"}</td>'
                 f'<td class="text">{esc(driver)}</td></tr>')
    mover_heading = f"What changed most since {month_name(prior)}" if prior else "Largest item this month"
    variance_table = (f'<table id="variances"><thead><tr><th>Account</th><th>Actual</th><th>Budget</th><th>Difference</th>'
                      f'<th>Effect</th><th class="text">{esc(mover_heading)}</th></tr></thead>'
                      f'<tbody>{rows}</tbody></table>')
    pages[0] = pages[0].replace("{VARIANCES}", variance_table)
    page(2, f'<h2>Profit and loss \u00b7 {esc(title)}</h2>{render_pl_table(pl, month, prior)}'
            '<div class="note">Each line is rounded to the dollar and totals add the rounded lines, so the page adds up. '
            'Green = better for profit than budget, red = worse.</div>'
            f'<h3>Revenue, gross profit and net profit by month (S$)</h3>{chart}')

    # --- page 3: receivables
    head = "".join(f"<th>{esc(bucket)}</th>" for bucket in BUCKETS)
    rows = "".join("<tr><td>" + esc(item[0]) + "</td>" + "".join(f"<td>{fmt_int(cell) if cell else DASH}</td>"
                                                                 for cell in item[1:]) + "</tr>"
                   for item in receivables["by_customer"])
    rows += '<tr class="total"><td>Total</td>' + "".join(f"<td>{fmt_int(cell)}</td>" for cell in
                                                         receivables["bucket_totals"] + [receivables["total"]]) + "</tr>"
    past_due = sum(receivables["bucket_totals"][1:])
    rows += f'<tr class="ratio"><td>Past due (all buckets after \u201cNot yet due\u201d)</td><td></td>' \
            f'<td colspan="4"></td><td>{fmt_int(past_due)}</td></tr>'
    rows += f'<tr class="ratio"><td>More than 60 days overdue</td><td colspan="5"></td>' \
            f'<td>{fmt_int(sum(receivables["bucket_totals"][3:]))}</td></tr>'
    ageing = f'<table id="ageing"><thead><tr><th>Customer (S$)</th>{head}<th>Total</th></tr></thead><tbody>{rows}</tbody></table>'
    chart = bar_chart(BUCKETS, [("Amount owed (S$)", "#1f3a5f", receivables["bucket_totals"])], height=180)
    rows = "".join(f'<tr><td>{esc(row["number"])}</td><td class="text">{esc(row["customer"])}</td>'
                   f'<td>{esc(day_label(row["due"]))}</td><td>{row["days"]}</td><td>{fmt_int(row["shown"])}</td></tr>'
                   for row in receivables["overdue"][:10])
    hidden = len(receivables["overdue"]) - 10
    overdue_note = (f'<div class="note">{hidden} more in the numbers pack, sheet \u201cReceivables\u201d.</div>'
                    if hidden > 0 else "")
    overdue = ('<table id="overdue"><thead><tr><th>Invoice</th><th class="text">Customer</th><th>Due date</th>'
               f'<th>Days overdue</th><th>Still owed</th></tr></thead><tbody>{rows}</tbody></table>')
    page(3, f'<h2>Money owed by customers \u00b7 as at {esc(day_label(data["as_of"]))}</h2>{ageing}'
            f'<h3>Amount owed by age (S$)</h3>{chart}<h3>Overdue invoices, oldest first</h3>{overdue}{overdue_note}')

    # --- page 4: how the report was built
    counts = data["counts"]
    rows = "".join(f'<tr><td>{esc(check["name"])}<div class="note">{esc(check["note"])}</div></td>'
                   f'<td class="text">{esc(check["left"])}</td><td class="text">{esc(check["right"])}</td>'
                   f'<td class="{"ok" if check["status"] == "ok" else "failed"}">{esc(check["status"])}</td></tr>'
                   for check in data["checks"])
    checks = ('<table id="checks"><thead><tr><th style="width:46%">Check</th><th class="text">From the raw files</th>'
              f'<th class="text">In this report</th><th>Result</th></tr></thead><tbody>{rows}</tbody></table>')
    def count_table(heading, keys):
        body = "".join(f"<tr><td>{esc(key.capitalize())}</td><td>{counts.get(key, 0):,}</td></tr>" for key in keys)
        return f'<table><thead><tr><th>{esc(heading)}</th><th>Count</th></tr></thead><tbody>{body}</tbody></table>'

    cleaning = '<div class="two" id="cleaning">' \
               + count_table("Lines in ledger_export.csv", ["lines read", "transactions kept", "title lines", "header rows",
                                                            "blank lines", "total rows", "set aside"]) \
               + count_table("Fixes made to the kept lines", ["dates put into one format",
                                                             "amounts turned from text into numbers",
                                                             "account names standardised"]) + "</div>"
    rows = "".join(f'<tr><td>{esc(item["source"])}, line {item["line"]}</td><td class="text">{esc(item["issue"])}</td>'
                   f'<td class="text">{esc(item["detail"])}</td></tr>' for item in data["review"][:8])
    more = len(data["review"]) - 8
    extra = f'<div class="note">{more} more in the numbers pack, sheet \u201cNeeds review\u201d.</div>' if more > 0 else ""
    review = ('<table id="review"><thead><tr><th>Where</th><th class="text">What</th><th class="text">Detail</th></tr>'
              f'</thead><tbody>{rows}</tbody></table>{extra}') if data["review"] else '<div class="note">Nothing.</div>'
    page(4, '<h2>How this report was built</h2>'
            '<div class="note" style="margin:0">Built by one command from three raw exports. '
            'No figure was typed by hand.</div>'
            f'<h3>Checks</h3>{checks}<h3>What was cleaned</h3>{cleaning}'
            '<div class="note">Every change is listed line by line in the numbers pack, sheet \u201cCleaning log\u201d. '
            'To trace a figure: commentary \u2192 table (hover the figure) \u2192 numbers pack, sheet \u201cProfit and '
            'loss\u201d, which lists the export lines behind each report line.</div>'
            f'<h3 id="review-title">Needs review ({len(data["review"])})</h3>{review}')

    if data["cover"]:
        pages.insert(0, render_cover(data, passed))
    return ('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">'
            f'<title>{esc(company)} - management report - {esc(title)} (made-up data)</title>'
            f'<style>{CSS}</style></head><body>{"".join(pages)}</body></html>')


# ---------------------------------------------------------------- Excel and JSON

def write_workbook(path, data, ledger, log):
    book = Workbook()
    bold, fill = Font(bold=True), PatternFill("solid", fgColor="DDE6F0")

    def sheet(title, header, rows, widths):
        page = book.create_sheet(title)
        page.append(header)
        for cell in page[1]:
            cell.font, cell.fill, cell.alignment = bold, fill, Alignment(wrap_text=True, vertical="top")
        for row in rows:
            page.append(row)
        for column, width in zip("ABCDEFGHIJ", widths):
            page.column_dimensions[column].width = width
        for row in page.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, int):
                    cell.number_format = "#,##0;(#,##0)"
                elif isinstance(cell.value, float):
                    cell.number_format = "#,##0.00;(#,##0.00)"
        page.freeze_panes = "A2"
        return page

    book.remove(book.active)
    month, prior, pl = data["month"], data["prior"], data["pl"]
    sheet("Read me", ["MADE-UP DATA - demo report for a company that does not exist"],
          [[data["company"]], [f"Management report, {month_label(month, long=True)}"],
           ["Built by build_report.py from ledger_export.csv, budget.csv and invoice_list.csv"], [""],
           ["Draft commentary (written by fixed rules from the tables, for the accountant to edit):"]]
          + [[line] for line in plain_commentary(data["commentary"], data["facts"])], [120])

    rows = []
    for section in SECTIONS:
        for line in (line for line in pl["lines"] if line["section"] == section):
            rows.append([section, line["name"], line["actual"], line["prior"], line["budget"],
                         len(line["source_lines"]), ", ".join(str(number) for number in line["source_lines"])])
        if any(line["section"] == section for line in pl["lines"]):
            total = pl["totals"][section]
            rows.append([section, "TOTAL", total["actual"], total["prior"], total["budget"]])
        if section == "Cost of sales":
            rows.append(["", "GROSS PROFIT", pl["gross"]["actual"], pl["gross"]["prior"], pl["gross"]["budget"]])
    rows.append(["", "NET PROFIT", pl["net"]["actual"], pl["net"]["prior"], pl["net"]["budget"]])
    sheet("Profit and loss", ["Section", "Line", month_label(month), month_label(prior) if prior else "Prior month",
                              "Budget", "Transactions", "Built from these lines of ledger_export.csv"],
          rows, [22, 30, 14, 14, 14, 13, 90])
    sheet("Differences from budget", ["Account", "Actual", "Budget", "Difference", "Effect",
                                      "What changed most since the prior month"],
          [[item["name"], item["actual"], item["budget"], item["difference"],
            "helps profit" if item["good"] else "hurts profit", mover_text(item["mover"])]
           for item in data["variances"]],
          [28, 12, 12, 12, 14, 70])
    sheet("Receivables", ["Invoice", "Customer", "Invoice date", "Due date", "Days overdue", "Bucket", "Still owed"],
          [[row["number"], row["customer"], row["issued"].isoformat(), row["due"].isoformat(), row["days"],
            BUCKETS[row["bucket"]], float(row["outstanding"])] for row in data["receivables"]["rows"]],
          [12, 24, 13, 13, 13, 14, 14])
    sheet("Checks", ["Check", "From the raw files", "In this report", "Result", "Note"],
          [[check["name"], check["left"], check["right"], check["status"], check["note"]] for check in data["checks"]],
          [52, 36, 44, 10, 80])
    sheet("Needs review", ["File", "Line", "What", "Detail"],
          [[item["source"], item["line"], item["issue"], item["detail"]] for item in data["review"]], [20, 8, 50, 90])
    sheet("Cleaning log", ["Line in ledger_export.csv", "What", "Before", "After"],
          [[line, what, before, after] for line, what, before, after in log], [22, 18, 30, 30])
    sheet("Clean ledger", ["Line in export", "Date", "Month", "Account", "Description", "Ref", "Amount"],
          [[row["line"], row["date"].isoformat(), row["month"], row["account"], row["description"], row["ref"],
            float(row["amount"])] for row in ledger], [14, 12, 10, 30, 42, 12, 14])
    book.properties.created = book.properties.modified = datetime(2026, 1, 1)
    book.save(path)


def to_json(value):
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, date):
        return value.isoformat()
    raise TypeError(type(value))


# ---------------------------------------------------------------- main

def build(data_folder, out_folder, month=None, cover=True):
    lookup, account_order = load_account_map(data_folder)
    ledger, counts, log, review, export_totals = load_ledger(data_folder, lookup)
    budget, budget_review = load_budget(data_folder, lookup)
    invoices, invoice_review = load_invoices(data_folder)
    if not ledger:
        raise InputError("ledger_export.csv: no readable transactions")

    months = sorted({row["month"] for row in ledger})
    month = month or months[-1]
    if month not in months:
        raise InputError(f"no transactions for {month}; the export has {', '.join(months)}")
    prior = previous_month(month) if previous_month(month) in months else None
    year, number = (int(part) for part in month.split("-"))
    as_of = date(year, number, calendar.monthrange(year, number)[1])

    pl = build_profit_and_loss(ledger, budget, account_order, month, prior)
    variances = build_variances(pl, ledger, month, prior)
    receivables = build_receivables(invoices, as_of)
    review_all = ([dict(item, source="ledger_export.csv") for item in review]
                  + [dict(item, source="budget.csv") for item in budget_review]
                  + [dict(item, source="invoice_list.csv") for item in invoice_review])
    for line in pl["lines"]:
        if line["budget"] is None and line["section"] != "Unmapped":
            review_all.append({"source": "budget.csv", "line": 0, "issue": "No budget for this account",
                               "detail": line["name"]})
    checks = build_checks(ledger, counts, export_totals, pl, receivables, months, month)
    commentary, facts = build_commentary(pl, variances, receivables, len(review_all), month, prior)

    trend = []
    for item in [m for m in months if m <= month][-6:]:
        one = build_profit_and_loss(ledger, budget, account_order, item, None)
        trend.append({"month": item, "revenue": one["totals"]["Revenue"]["actual"], "gross": one["gross"]["actual"],
                      "net": one["net"]["actual"]})

    first_line = read_rows(data_folder, "ledger_export.csv")[0]
    company = first_line[0].strip() if first_line and first_line[0].strip() else "Company"
    data = {"company": company, "month": month, "prior": prior, "as_of": as_of, "months": months,
            "pl": pl, "variances": variances, "receivables": receivables, "checks": checks, "counts": dict(counts),
            "review": review_all, "commentary": commentary, "facts": facts, "trend": trend,
            "cover": cover, "raw_sample": raw_sample(data_folder)}

    out_folder = Path(out_folder)
    out_folder.mkdir(parents=True, exist_ok=True)
    (out_folder / "report.html").write_text(render_html(data), encoding="utf-8", newline="\n")
    (out_folder / "report_data.json").write_text(json.dumps(data, indent=1, default=to_json, sort_keys=True),
                                                 encoding="utf-8", newline="\n")
    write_workbook(out_folder / "numbers_pack.xlsx", data, ledger, log)
    return data


def main():
    here = Path(__file__).parent
    parser = argparse.ArgumentParser(description="Build the monthly management report from the raw exports.")
    parser.add_argument("--data", default=str(here / "data"), help="folder with the raw exports")
    parser.add_argument("--out", default=str(here / "out"), help="folder for the finished report")
    parser.add_argument("--month", help="report month as YYYY-MM (default: the latest month in the ledger)")
    parser.add_argument("--no-cover", action="store_true", help="leave out the demo cover page")
    args = parser.parse_args()
    try:
        data = build(args.data, args.out, args.month, cover=not args.no_cover)
    except InputError as problem:
        print(f"Cannot build the report: {problem}")
        return 1

    failed = [check for check in data["checks"] if check["status"] == "FAILED"]
    counts = data["counts"]
    print(f"Report for {month_label(data['month'], long=True)}: {counts['transactions kept']} transactions from "
          f"{counts['lines read']} raw lines, {len(data['checks']) - len(failed)}/{len(data['checks'])} checks passed, "
          f"{len(data['review'])} items need review.")
    print(f"Open {Path(args.out) / 'report.html'}")
    if failed:
        print("A CHECK FAILED - do not send this report: " + "; ".join(check["name"] for check in failed))
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
