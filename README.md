# Excel Reporting ETL (sample)

A Python pipeline that replaces the monthly copy-paste job of merging Excel exports from several branches into one report. It reads every workbook in a folder, works out each file's layout, cleans and validates the data, removes bookings exported twice, and writes a formatted Excel report, including a sheet of the rows that need fixing.

> **This is a learning and portfolio sample.** The input workbooks are generated: customers, reps and bookings are made up ("Customer 01032", "North Rep 2"). No code or data comes from any employer.

![12 messy branch exports, one clean report](docs/pipeline_summary.svg)

## The problem

Each branch sends a monthly export, and no two look the same:

| Problem | Example |
|---|---|
| Title rows above the header, a Total row at the bottom | "North branch - bookings export", "Generated Oct 2026" |
| Different column names for the same field | Booking ID / Ref No / booking_id / Booking # |
| Amounts in any format | 120000, "Rs 1,20,000", "1.20 L", "0.012 Cr" |
| Dates in any format | real Excel dates, 12/03/2026, 2026-03-12, 12 Mar 2026 |
| Inconsistent status | "Confirmed", "CONFIRMED", " confirmed " |
| Repeat exports | a pending booking appears again next month with its final status |
| Broken rows | missing booking ID, zero amount, date written as "TBC" |

## What the pipeline does

1. **Find the header.** Scan the first rows of each sheet for the row that contains known column names, whatever the title rows above it say.
2. **Standardise columns.** Map every known spelling to one standard name; stop with a clear error if a required column is missing.
3. **Parse values.** Convert amounts (lakh and crore included), dates and status to clean types.
4. **Validate.** Rows with a missing ID, an unreadable date or amount, a zero amount or an unknown status go to a Data quality sheet with the file name, Excel row number and reason, so the branch can correct them.
5. **De-duplicate.** When a booking appears in several months' exports, keep the latest one.
6. **Report.** Write one workbook with formatted sheets.

| Sheet | Contents |
|---|---|
| Summary | files, rows read, rejected, repeats removed, confirmed bookings and value |
| By month | confirmed / pending / cancelled counts, confirmed value, cancellation rate |
| By branch | confirmed value by product, total and share |
| By rep | confirmed bookings, value and average booking per rep |
| Clean data | every unique, valid booking with its source file |
| Data quality | every rejected row with file, row number and reason |

Headers are styled, panes frozen, column widths fitted, and amounts shown in Indian digit grouping (12,34,567).

### Sample run (generated data)

~~~
files                  12
rows read           1,493
rows rejected          46
repeats removed       371
unique bookings     1,076
confirmed value  Rs    206,222,300
~~~

## Run it

Needs Python 3.10+.

~~~bash
pip install -r requirements.txt
python3 generate_samples.py          # 12 messy workbooks in input/
python3 run_etl.py                   # output/bookings_report.xlsx
python3 -m unittest discover -s tests
~~~

To use it on real files, drop the exports into input/ and add any new column spellings to COLUMN_ALIASES in etl/clean.py.

GitHub Actions runs the tests, builds the sample report and attaches it to each run as a downloadable file.

## Layout

~~~
generate_samples.py     fictional messy exports (4 branches x 3 months)
etl/clean.py            header detection, column mapping, parsing, validation, de-duplication
etl/report.py           summary tables and formatted Excel output
run_etl.py              command-line entry point
tests/test_etl.py       parsing, validation and end-to-end tests
~~~

## License

MIT
