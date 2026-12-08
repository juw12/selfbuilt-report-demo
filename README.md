# Self-building monthly report - demo (made-up data)

Shows one thing to a small accounting practice: the monthly management report their team builds by hand
can build itself from the raw exports, with checks, in about a second.

Everything here is made up. "Demo Wholesale Foods" does not exist. Never put a real file in this folder.

## See it first

The built report, as a web page: https://juw12.github.io/selfbuilt-report-demo/out/report.html
(cover plus 4 pages; hover an underlined figure to see which table it comes from).
The same report as a PDF: https://juw12.github.io/selfbuilt-report-demo/out/report.pdf. The Excel numbers pack: https://juw12.github.io/selfbuilt-report-demo/out/numbers_pack.xlsx

This is a demo you run with Python, not an app: there is no Windows, Mac, Android or iPhone download.

## Run it

    python make_sample_data.py     # writes the messy made-up exports into data/
    python build_report.py         # builds out/report.html, out/numbers_pack.xlsx, out/report_data.json
    python snapshot.py             # optional: out/report.pdf and one PNG per page (needs Playwright + Edge)
    python test_report.py          # 13 code gates, about 20 seconds

`build_report.py --no-cover` leaves out the demo cover. `--month 2026-10` rebuilds an earlier month.
Exit code 2 means a check failed and page 1 says "Do not send this report".
Needs Python 3.10+ and openpyxl. No network, no AI model: the commentary is written by fixed rules.

## 60-second demo

1. Open `data/ledger_export.csv` in a text editor. "This is what your system gives you: three date
   formats, amounts stored as text, a header repeated in the middle, a total row at the end."
2. Run `python build_report.py`. It takes about a second.
3. Open `out/report.html`. Cover = what went in and what came out. Page 1 = the month in four figures
   and a draft commentary. Hover an underlined figure: it says which table it comes from.
4. Last page: the checks. "Our total equals the export's own total row. If it did not, page 1 would say
   do not send." Then the Needs review list: nothing is dropped silently.
5. Show it keeps running: `python make_sample_data.py --months 4 --out data_dec` then
   `python build_report.py --data data_dec --out out_dec`. December builds, and the account it has never
   seen ("Staff welfare") lands on the Needs review list instead of disappearing.
6. Ask: "Can I do this with one of your reports?"

## What a real client version needs that this demo does not have

- The reader is written for this made-up export layout. Each real system (Xero, QuickBooks, MYOB,
  an ERP) needs its own reader and its own account map. That is the paid setup work.
- Sign conventions, debits and credits, multi-currency, GST, accruals and prior-period adjustments
  are not handled.
- Budget and invoice files are assumed clean.
- Not reviewed by an accountant. Do not describe it as audit-ready.

## Files

- `make_sample_data.py` - made-up exports, fixed seed
- `build_report.py` - cleaning, numbers, checks, commentary, HTML and Excel
- `snapshot.py` - PDF and page pictures through headless Edge
- `test_report.py` - the gates
- `index.html` - sends the web address above to `out/report.html`

## Licence

MIT. See `LICENSE`. The demo is free to use and change; the made-up data is not real and proves nothing about a real firm.
