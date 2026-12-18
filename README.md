# merge_files.py - merge every Excel / CSV file in a folder into one sheet

Free and open source (MIT License). One Python file, no setup beyond pandas.

Point it at a folder of monthly exports and get one workbook with:

- **Merged** - every row from every file, with `Source file` and `Source row` so you
  can trace any number back to where it came from
- **Summary** - client × month totals with a Total row and column
- **Needs review** - rows with an unreadable date, an amount that is not a number, or a
  blank client, with the reason (they are never dropped silently)
- **Files** - which files were merged or skipped, and why

It prints a check line at the end: the total of the merged rows must equal the
Summary total. Your original files are never changed. Everything runs on your computer.

> Built with AI tools and verified by running on sample data.

## Install

Python 3.9 or newer:

```bash
pip install pandas openpyxl
```

(Windows: `py -m pip install pandas openpyxl`, then use `py` instead of `python`.)

## Use

```bash
python merge_files.py <folder> [-o merged.xlsx]
```

Real output on the included fictional sample folder (a file without an amount column,
a title row above a header, `TBD` in a date, `about 250` in an amount, extra spaces):

```text
$ python merge_files.py samples/sales_folder
Done: 3 file(s) merged, 1 skipped · 59 rows read → merged.xlsx
Check: merged rows total 51,490.24 = Summary total 51,490.24 → OK
Rows: 59 read = 51 merged + 8 need review → OK
Blank rows ignored: 1
Skipped:
  returns_log.xlsx - missing column(s): Amount (found: Date, Client, Reason)
Needs review: 8 row(s) - see the "Needs review" sheet (unreadable date/amount or blank Client)
Note: 1 Client name(s) differ only by upper/lower case (e.g. 'Moonbeam Bakery Co' / 'MOONBEAM BAKERY CO') - they are separate rows in Summary. Run clean_dedupe.py first to unify them.
```

Your files use other headers? Map them:

```bash
python merge_files.py my_exports --date-col "Invoice Date" --client-col Customer --amount-col "Total (EUR)"
```

- Headers are matched ignoring upper/lower case and extra spaces; title rows above the
  table are fine.
- `--dayfirst` for day/month/year dates, `--decimal-comma` for amounts like `1.234,56`.
- `--all-sheets` reads every sheet, `--recursive` includes sub-folders,
  `--encoding` / `--sep` force the CSV encoding / separator, `--lang ko` for Korean.
- `python merge_files.py -h` shows everything.

Exit codes: 0 done · 1 nothing usable or bad input · 2 bad options · 3 total check failed.

## Want more?

`merge_files.py` is part of the **Spreadsheet Automation Toolkit**, which also has:

- `split_by_column.py` - one file (or sheet) per client / region, safe file names
- `clean_dedupe.py` - trim spaces, fix case, standardize dates, remove duplicates with
  a "Removed rows" sheet that says why
- `monthly_report.py` - any column × month, totals, month-over-month %, chart
- `sheets_email_digest.gs` - daily e-mail summary of a Google Sheet
- a test script that runs every tool on messy sample data
Full toolkit (merge, split, clean & dedupe, monthly report, Google Sheets email digest) and more notes: https://franklee0001.github.io/ai-work-studio/en/

## 한국어

폴더 안의 모든 엑셀·CSV 파일을 한 시트로 합치는 무료 도구입니다(MIT 라이선스).
`pip install pandas openpyxl` 후 `python merge_files.py <폴더>` 로 실행합니다.
칸 이름이 다르면 `--date-col`, `--client-col`, `--amount-col` 로 알려 주고,
`--lang ko` 를 붙이면 안내 글·시트 이름이 한국어가 되고 기본 칸 이름이
날짜 / 거래처 / 금액 이 됩니다. 원본은 바꾸지 않고, 못 읽은 줄은 '확인 필요' 시트에
이유와 함께 모으며, 끝에 합계 검산 줄을 찍습니다.

## License

MIT - see `LICENSE`. The sample data is fictional.
