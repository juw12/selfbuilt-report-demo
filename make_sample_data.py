"""Make the made-up raw exports for the demo.

    python make_sample_data.py                 # 3 months, Sep-Nov 2026, into data/
    python make_sample_data.py --months 4 --out some_folder

Fixed seed, so the same files come out every time. Every name is a placeholder.
"""
import argparse
import calendar
import csv
import json
import random
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

COMPANY = "Demo Wholesale Foods (made-up company)"
SEED = 42
CENT = Decimal("0.01")
MONTH_STARTS = [date(2026, 9, 1), date(2026, 10, 1), date(2026, 11, 1), date(2026, 12, 1)]
MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
CUSTOMERS = [
    "Alpha Cafe", "Bravo Bistro", "Charlie Canteen", "Delta Deli",
    "Echo Eatery", "Foxtrot Foods", "Golf Grill", "Hotel Hawker Stall",
]

# actual / budget: one figure per month (Sep, Oct, Nov, Dec).
# spellings: how the export writes the name. aliases: real other names kept in account_map.csv.
ACCOUNTS = [
    dict(name="Sales - Wholesale", type="Revenue", aliases=["Wholesale sales"],
         spellings=["Sales - Wholesale", "SALES-WHOLESALE", "sales wholesale", "Wholesale sales"],
         actual=[152000, 158000, 175000, 178000], budget=[150000, 160000, 180000, 185000], count=22,
         descriptions=["Sales invoice run - wholesale", "Wholesale orders batch", "Restaurant orders"]),
    dict(name="Sales - Online", type="Revenue", aliases=["Online shop sales"],
         spellings=["Sales - Online", "Sales-Online", "Online shop sales"],
         actual=[21000, 23000, 22000, 26000], budget=[20000, 22000, 24000, 26000], count=10,
         descriptions=["Online shop payout", "Online orders batch"]),
    dict(name="Purchases", type="Cost of sales", aliases=["Cost of goods sold", "COGS"],
         spellings=["Purchases", "PURCHASES", "Cost of goods sold", "COGS"],
         actual=[108000, 112000, 121000, 124000], budget=[105000, 112000, 124000, 128000], count=14,
         descriptions=["Supplier invoice - dry goods", "Supplier invoice - frozen", "Supplier invoice - produce"]),
    dict(name="Freight inwards", type="Cost of sales", aliases=["Freight in"],
         spellings=["Freight inwards", "Freight in", "FREIGHT INWARDS"],
         actual=[6200, 6500, 7400, 7600], budget=[6000, 6400, 7000, 7200], count=6,
         descriptions=["Inbound freight", "Port handling charges"]),
    dict(name="Salaries & CPF", type="Operating expenses", aliases=["Payroll"],
         spellings=["Salaries & CPF", "Salaries and CPF", "Payroll"],
         actual=[28000, 28000, 28600, 28600], budget=[28000, 28000, 28000, 28000], count=2,
         descriptions=["Monthly salaries", "CPF contributions"], day=28),
    dict(name="Rent", type="Operating expenses", aliases=["Warehouse rent"],
         spellings=["Rent", "RENT", "Warehouse rent"],
         actual=[9500, 9500, 9500, 9500], budget=[9500, 9500, 9500, 9500], count=1,
         descriptions=["Warehouse rent"], day=1, exact=True),
    dict(name="Utilities", type="Operating expenses", aliases=[],
         spellings=["Utilities", "utilities"],
         actual=[2100, 2300, 2600, 2700], budget=[2200, 2200, 2200, 2200], count=2,
         descriptions=["Electricity", "Water"]),
    dict(name="Delivery & vehicle", type="Operating expenses", aliases=["Delivery and vehicle costs"],
         spellings=["Delivery & vehicle", "Delivery and vehicle", "DELIVERY & VEHICLE"],
         actual=[5800, 6100, 6900, 7000], budget=[6000, 6000, 6500, 6500], count=8,
         descriptions=["Diesel", "Van servicing", "ERP and parking", "Courier top-up"]),
    dict(name="Marketing", type="Operating expenses", aliases=["Advertising"],
         spellings=["Marketing", "Advertising"],
         actual=[3000, 3200, 1400, 2900], budget=[3000, 3000, 3000, 3000], count=3,
         descriptions=["Online ads", "Printed flyers", "Trade fair deposit"]),
    dict(name="Software & subscriptions", type="Operating expenses", aliases=["Subscriptions"],
         spellings=["Software & subscriptions", "Software and subscriptions", "Subscriptions"],
         actual=[1100, 1100, 1150, 1150], budget=[1100, 1100, 1100, 1100], count=3,
         descriptions=["Accounting software", "Online shop platform fee", "Phone and internet"]),
    dict(name="Professional fees", type="Operating expenses", aliases=[],
         spellings=["Professional fees", "PROFESSIONAL FEES"],
         actual=[1500, 1500, 1500, 1500], budget=[1500, 1500, 1500, 1500], count=1,
         descriptions=["Monthly bookkeeping fee"], exact=True),
    dict(name="Repairs & maintenance", type="Operating expenses", aliases=["Repairs"],
         spellings=["Repairs & maintenance", "Repairs and maintenance", "Repairs"],
         actual=[800, 600, 7900, 900], budget=[1000, 1000, 1000, 1000], count=2,
         descriptions=["Forklift servicing", "Racking repair"],
         fixed={2: (12, "Cold-room chiller compressor replacement", Decimal("6800.00"))}),
    dict(name="Bank charges", type="Operating expenses", aliases=[],
         spellings=["Bank charges", "bank charges"],
         actual=[350, 340, 365, 360], budget=[400, 400, 400, 400], count=3,
         descriptions=["Bank service fee", "Card terminal fee", "Transfer fee"]),
]


def cents(value):
    return Decimal(value).quantize(CENT, rounding=ROUND_HALF_UP)


def month_key(day):
    return f"{day.year}-{day.month:02d}"


def split_amount(rng, total, parts):
    """Split total into uneven parts that add back to total exactly."""
    weights = [rng.uniform(0.6, 1.4) for _ in range(parts)]
    amounts = [cents(total * Decimal(weight / sum(weights))) for weight in weights]
    amounts[-1] += total - sum(amounts)
    return amounts


def make_transactions(rng, month_count):
    rows = []
    for month_index in range(month_count):
        start = MONTH_STARTS[month_index]
        last_day = calendar.monthrange(start.year, start.month)[1]
        for account in ACCOUNTS:
            target = Decimal(account["actual"][month_index])
            if not account.get("exact"):
                target = cents(target * Decimal(rng.uniform(0.99, 1.01)))
            parts = account["count"]
            fixed = account.get("fixed", {}).get(month_index)
            if fixed:
                day, description, amount = fixed
                rows.append([start.replace(day=day), account, description, amount])
                target -= amount
                parts -= 1
            for position, amount in enumerate(split_amount(rng, target, parts)):
                day = account.get("day") or rng.randint(1, last_day)
                description = account["descriptions"][position % len(account["descriptions"])]
                rows.append([start.replace(day=day), account, description, amount])
            if account["name"] == "Sales - Wholesale":
                credit = -cents(Decimal(rng.uniform(600, 1500)))
                rows.append([start.replace(day=rng.randint(5, 25)), account, "Credit note - goods returned", credit])
    return rows


def messy_date(rng, day):
    style = rng.choice(["dmy", "dmy", "iso", "text"])
    if style == "dmy":
        return f"{day.day:02d}/{day.month:02d}/{day.year}"
    if style == "iso":
        return day.isoformat()
    return f"{day.day} {MONTH_ABBR[day.month - 1]} {day.year}"


def messy_amount(rng, amount):
    if amount < 0:
        return f"({-amount:,.2f})"
    style = rng.choice(["comma", "comma", "plain", "currency", "spaces"])
    if style == "plain":
        return f"{amount:.2f}"
    if style == "currency":
        return f"S${amount:,.2f}"
    if style == "spaces":
        return f" {amount:,.2f} "
    return f"{amount:,.2f}"


def write_ledger(rng, folder, month_count):
    rows = make_transactions(rng, month_count)
    rows.sort(key=lambda row: (row[0], row[1]["name"], row[2]))

    lines = []
    truth = {}
    for number, (day, account, description, amount) in enumerate(rows, start=1):
        lines.append([messy_date(rng, day), rng.choice(account["spellings"]), description, f"GL-{number:05d}",
                      messy_amount(rng, amount)])
        month_totals = truth.setdefault(month_key(day), {})
        month_totals[account["name"]] = month_totals.get(account["name"], Decimal(0)) + amount

    def add_extra(day, account_text, truth_name, description, ref, amount):
        lines.append([messy_date(rng, day), account_text, description, ref, messy_amount(rng, amount)])
        month_totals = truth.setdefault(month_key(day), {})
        month_totals[truth_name] = month_totals.get(truth_name, Decimal(0)) + amount

    # One account the mapping has never seen, and one row the system exported twice.
    add_extra(date(2026, 11, 17), "Suspense", "Unmapped: Suspense", "Payment - payee not identified",
              "GL-90001", Decimal("1250.00"))
    add_extra(date(2026, 11, 9), "Delivery & vehicle", "Delivery & vehicle", "Diesel", "GL-90002", Decimal("184.60"))
    add_extra(date(2026, 11, 9), "Delivery & vehicle", "Delivery & vehicle", "Diesel", "GL-90002", Decimal("184.60"))
    if month_count >= 4:
        add_extra(date(2026, 12, 18), "Staff welfare", "Unmapped: Staff welfare", "Year-end team lunch",
                  "GL-90003", Decimal("860.00"))
        add_extra(date(2026, 12, 22), "Staff welfare", "Unmapped: Staff welfare", "Staff gift vouchers",
                  "GL-90004", Decimal("420.50"))

    grand_total = sum(sum(month.values()) for month in truth.values())
    first = MONTH_STARTS[0]
    last_start = MONTH_STARTS[month_count - 1]
    last = last_start.replace(day=calendar.monthrange(last_start.year, last_start.month)[1])
    header = ["Date", "Account", "Description", "Ref", "Amount"]
    with open(folder / "ledger_export.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow([COMPANY])
        writer.writerow([f"General ledger transactions {first:%d/%m/%Y} to {last:%d/%m/%Y}"])
        writer.writerow([f"Exported {last + timedelta(days=1):%d/%m/%Y} 09:14"])
        writer.writerow([])
        writer.writerow(header)
        for position, line in enumerate(lines, start=1):
            writer.writerow(line)
            if position % 45 == 0:
                writer.writerow([])
                writer.writerow(header)
            elif position % 17 == 0:
                writer.writerow(["", "", "", "", ""])
        writer.writerow(["", "", "Total", "", f"{grand_total:,.2f}"])
    return truth, len(lines)


def write_budget(folder, month_count):
    months = [month_key(start) for start in MONTH_STARTS[:month_count]]
    with open(folder / "budget.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Account"] + months)
        for account in ACCOUNTS:
            writer.writerow([account["name"]] + [f"{value:,}" for value in account["budget"][:month_count]])


def write_account_map(folder):
    with open(folder / "account_map.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Account", "Type", "Also written as"])
        for account in ACCOUNTS:
            writer.writerow([account["name"], account["type"], " | ".join(account["aliases"])])


def write_invoices(rng, folder, month_count):
    last_start = MONTH_STARTS[month_count - 1]
    as_of = last_start.replace(day=calendar.monthrange(last_start.year, last_start.month)[1])
    invoices = [
        ["Golf Grill", date(2026, 7, 20), Decimal("4260.00"), Decimal("0.00")],
        ["Charlie Canteen", date(2026, 8, 12), Decimal("18420.00"), Decimal("0.00")],
    ]
    day = date(2026, 8, 3)
    while day <= as_of - timedelta(days=3):
        for customer in rng.sample(CUSTOMERS, 3):
            amount = cents(Decimal(rng.uniform(1500, 9000)))
            days_past_due = (as_of - (day + timedelta(days=30))).days
            chance = rng.random()
            if days_past_due > 20 and chance < 0.88:
                paid = amount
            elif days_past_due > 20 and chance < 0.94:
                paid = cents(amount / 2)
            elif days_past_due > 0 and chance < 0.5:
                paid = amount
            else:
                paid = Decimal("0.00")
            invoices.append([customer, day, amount, paid])
        day += timedelta(days=rng.choice([6, 7, 8]))
    invoices.sort(key=lambda invoice: (invoice[1], invoice[0]))

    outstanding = Decimal(0)
    with open(folder / "invoice_list.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Invoice No", "Customer", "Invoice Date", "Due Date", "Amount", "Paid"])
        for number, (customer, invoice_day, amount, paid) in enumerate(invoices, start=1):
            due = invoice_day + timedelta(days=30)
            writer.writerow([f"INV-{2600 + number}", customer, f"{invoice_day:%d/%m/%Y}", f"{due:%d/%m/%Y}",
                             f"{amount:,.2f}", f"{paid:,.2f}"])
            outstanding += amount - paid
    return outstanding


def main():
    parser = argparse.ArgumentParser(description="Write made-up raw exports for the report demo.")
    parser.add_argument("--out", default=str(Path(__file__).parent / "data"))
    parser.add_argument("--months", type=int, default=3, choices=[3, 4])
    args = parser.parse_args()

    folder = Path(args.out)
    folder.mkdir(parents=True, exist_ok=True)
    rng = random.Random(SEED)
    truth, row_count = write_ledger(rng, folder, args.months)
    write_budget(folder, args.months)
    write_account_map(folder)
    outstanding = write_invoices(rng, folder, args.months)

    expected = {
        "company": COMPANY,
        "customers": CUSTOMERS,
        "ledger_rows": row_count,
        "receivables_outstanding": str(outstanding),
        "totals": {month: {name: str(value) for name, value in sorted(accounts.items())}
                   for month, accounts in sorted(truth.items())},
    }
    (folder / "_expected_totals_for_tests.json").write_text(json.dumps(expected, indent=2), encoding="utf-8")
    print(f"Wrote made-up exports to {folder} ({row_count} ledger rows, {args.months} months)")


if __name__ == "__main__":
    main()
