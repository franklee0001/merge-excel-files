#!/usr/bin/env python3
"""
merge_files.py - merge every .xlsx / .csv file in a folder into one sheet
                 (폴더 안의 모든 엑셀·CSV 파일을 한 시트로 합치기)

Usage:
  python merge_files.py <folder> [-o merged.xlsx] [options]

Examples:
  python merge_files.py samples/sales_folder
  python merge_files.py samples/eu_exports -o eu_merged.xlsx \\
      --date-col "Invoice Date" --client-col Customer --amount-col "Total (EUR)" \\
      --dayfirst --decimal-comma

What it does:
  1. Reads every .xlsx / .xlsm / .csv / .tsv file in the folder.
  2. Finds the header row by itself (title rows above the table are fine) and
     matches column names ignoring upper/lower case and extra spaces.
  3. Skips files that are missing a required column - and prints why.
  4. Adds "Source file" and "Source row" so every row can be traced back.
  5. Rows with an unreadable date, an amount that is not a number, or a blank
     client go to a "Needs review" sheet with the reason - never dropped silently.
  6. Writes a client x month "Summary" and prints a check line:
     total of the merged rows = grand total of the summary.

Output sheets: Summary, Merged, Needs review (only when needed), Files.

Options:
  -o, --output FILE    result workbook (default: merged.xlsx)
  --date-col NAME      date column        (default: Date)
  --client-col NAME    key column, e.g. client / customer / region (default: Client)
                       (--key-col is the same option)
  --amount-col NAME    amount column      (default: Amount)
  --dayfirst           read 03/04/2026 as 3 April 2026 (default: March 4)
  --decimal-comma      amounts are written like 1.234,56
  --all-sheets         read every sheet of each workbook (default: the first sheet
                       that has the required columns)
  --recursive          also read files in sub-folders
  --encoding NAME      force the CSV encoding (default: auto)
  --sep CHAR           force the CSV separator (default: auto-detect , ; tab |)
  --lang en|ko         message language (default: en). With ko the default column
                       names become 날짜 / 거래처 / 금액.

Exit codes: 0 done · 1 nothing usable or bad input · 2 bad options · 3 total check failed
"""
import argparse
import sys

MSG = {
    "en": {
        "err_not_folder": "Folder not found: {path}",
        "err_out_xlsx": "The output file must end with .xlsx: {path}",
        "err_no_files": "No .xlsx / .csv files in: {path}",
        "err_no_usable": "No usable files. Skipped:",
        "skip_lock": "Excel lock file (the workbook is open in Excel) - ignored",
        "skip_output": "this is the output file of this tool - ignored",
        "skip_unreadable": "cannot read: {err}",
        "r_date": "unreadable date {raw}",
        "r_date_blank": "date is blank",
        "r_amount": "amount is not a number {raw}",
        "r_amount_blank": "amount is blank",
        "r_key_blank": "{col} is blank",
        "sh_summary": "Summary", "sh_merged": "Merged", "sh_review": "Needs review", "sh_files": "Files",
        "c_source": "Source file", "c_row": "Source row", "c_month": "Month", "c_reason": "Reason",
        "c_total": "Total", "c_file": "File", "c_status": "Status", "c_read": "Rows read",
        "c_merged": "Rows merged", "c_review": "Needs review",
        "st_merged": "merged", "st_skipped": "skipped",
        "done": "Done: {files} file(s) merged, {skipped} skipped · {rows} rows read → {out}",
        "check": "Check: merged rows total {a} = Summary total {b} → {ok}",
        "rows": "Rows: {read} read = {merged} merged + {review} need review → {ok}",
        "blank_rows": "Blank rows ignored: {n}",
        "skipped": "Skipped:",
        "review": 'Needs review: {n} row(s) - see the "Needs review" sheet (unreadable date/amount or blank {col})',
        "case_note": "Note: {n} {col} name(s) differ only by upper/lower case (e.g. {ex}) - they are separate rows in Summary. Run clean_dedupe.py first to unify them.",
        "check_failed": "The totals do not match - please report this file to the author.",
    },
    "ko": {
        "err_not_folder": "폴더가 없습니다: {path}",
        "err_out_xlsx": "결과 파일 이름은 .xlsx 로 끝나야 합니다: {path}",
        "err_no_files": ".xlsx / .csv 파일이 없습니다: {path}",
        "err_no_usable": "쓸 수 있는 파일이 없습니다. 건너뛴 파일:",
        "skip_lock": "엑셀 잠금 파일(엑셀에서 열려 있음) - 무시",
        "skip_output": "이 도구의 결과 파일 - 무시",
        "skip_unreadable": "읽을 수 없음: {err}",
        "r_date": "날짜를 읽을 수 없음 {raw}",
        "r_date_blank": "날짜가 비어 있음",
        "r_amount": "금액이 숫자가 아님 {raw}",
        "r_amount_blank": "금액이 비어 있음",
        "r_key_blank": "{col} 이(가) 비어 있음",
        "sh_summary": "요약", "sh_merged": "합친 원본", "sh_review": "확인 필요", "sh_files": "파일 목록",
        "c_source": "원본 파일", "c_row": "원본 행", "c_month": "월", "c_reason": "사유",
        "c_total": "합계", "c_file": "파일", "c_status": "상태", "c_read": "읽은 행",
        "c_merged": "합친 행", "c_review": "확인 필요",
        "st_merged": "합침", "st_skipped": "건너뜀",
        "done": "완료: 파일 {files}개 합침, {skipped}개 건너뜀 · {rows}행 읽음 → {out}",
        "check": "검산: 합친 행 합계 {a} = 요약 합계 {b} → {ok}",
        "rows": "행 수: 읽은 {read}행 = 합친 {merged}행 + 확인 필요 {review}행 → {ok}",
        "blank_rows": "빈 행 무시: {n}개",
        "skipped": "건너뜀:",
        "review": "확인 필요 {n}행 - '확인 필요' 시트를 보세요(날짜·금액을 못 읽었거나 {col} 이(가) 빈 줄)",
        "case_note": "참고: {col} 이름 {n}개가 대소문자만 다릅니다(예: {ex}) - 요약에서 따로 줄이 생깁니다. 먼저 clean_dedupe.py 로 맞추세요.",
        "check_failed": "합계가 맞지 않습니다 - 이 파일을 제작자에게 알려 주세요.",
    },
}

# ==== shared helpers: begin (same block in every tool of the toolkit) ====
import csv
import datetime as _dt
import io
import math
import re
import unicodedata
from pathlib import Path

import pandas as pd
from dateutil import parser as _dateparser

LANG = "en"                      # set from --lang in main()
ROW = "__row__"                  # internal: row number in the source file
BLANK = "__blank__"              # internal: True if the whole row is empty
SPREADSHEET_SUFFIXES = (".xlsx", ".xlsm", ".csv", ".tsv")
HEADER_FILL = "3182F6"           # header background
TOTAL_FILL = "F2F4F6"            # totals row background
_EXCEL_EPOCH = _dt.datetime(1899, 12, 30)

SHARED_MSG = {
    "en": {
        "err_xls": "old .xls format - open it in Excel and use Save As > .xlsx",
        "err_type": "not a spreadsheet ({suffix})",
        "err_open": "cannot open the file (damaged or password-protected?): {err}",
        "err_encoding": "cannot decode the text with encoding '{enc}'",
        "err_no_sheet": "no sheet named '{sheet}' (sheets: {sheets})",
        "err_empty": "the sheet is empty",
        "err_missing": "missing column(s): {missing} (found: {found})",
        "err_locked": "cannot write {path} - close it in Excel (or pick another name) and try again",
        "col_unnamed": "Column {letter}",
        "ok": "OK",
        "mismatch": "MISMATCH",
        "blank_value": "(blank)",
    },
    "ko": {
        "err_xls": "옛 .xls 형식 - 엑셀에서 열어 [다른 이름으로 저장] > .xlsx 로 바꿔 주세요",
        "err_type": "스프레드시트가 아님 ({suffix})",
        "err_open": "파일을 열 수 없음(손상되었거나 암호가 걸림?): {err}",
        "err_encoding": "'{enc}' 인코딩으로 글자를 읽을 수 없음",
        "err_no_sheet": "'{sheet}' 시트가 없음 (있는 시트: {sheets})",
        "err_empty": "빈 시트",
        "err_missing": "없는 칸: {missing} (있는 칸: {found})",
        "err_locked": "{path} 에 쓸 수 없음 - 엑셀에서 닫거나 다른 이름으로 다시 실행하세요",
        "col_unnamed": "{letter}열",
        "ok": "일치 OK",
        "mismatch": "불일치 MISMATCH",
        "blank_value": "(빈 값)",
    },
}


def t(msg_id, **kw):
    """Message in the chosen language (falls back to English)."""
    for lang in (LANG, "en"):
        for table in (MSG, SHARED_MSG):
            if msg_id in table.get(lang, {}):
                text = table[lang][msg_id]
                return text.format(**kw) if kw else text
    raise KeyError(msg_id)


class TableError(Exception):
    """A file or sheet that cannot be used, with a human-readable reason."""


def is_blank(v):
    if v is None or v is pd.NaT:
        return True
    try:
        if v is pd.NA:
            return True
    except AttributeError:  # very old pandas
        pass
    if isinstance(v, float) and math.isnan(v):
        return True
    if isinstance(v, str) and not v.replace("\u00a0", " ").replace("\u200b", "").strip():
        return True
    return False


def clean_text(v, squeeze=True):
    """Trim spaces (also non-breaking / zero-width) at both ends; squeeze repeated inner spaces."""
    if not isinstance(v, str):
        return None if is_blank(v) else v
    s = v.replace("\u00a0", " ").replace("\u200b", "").replace("\ufeff", "")
    if squeeze:
        s = re.sub(r"[ \t]+", " ", s)
    s = s.strip()
    return s if s else None


def norm_header(v):
    if is_blank(v):
        return ""
    if isinstance(v, _dt.datetime):
        v = v.strftime("%Y-%m-%d")
    elif isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v).replace("\u00a0", " ")).strip()


def header_key(v):
    return norm_header(v).casefold()


def show(v, limit=40):
    """Short quoted text of a raw cell value, for messages and reasons."""
    if is_blank(v):
        return '""'
    if isinstance(v, _dt.datetime):
        s = v.strftime("%Y-%m-%d %H:%M").replace(" 00:00", "")
    else:
        s = str(v)
    s = s.replace("\n", " ")
    return '"' + (s if len(s) <= limit else s[: limit - 1] + "…") + '"'


def fmt_num(x, decimals=2):
    return ("{:,.%df}" % decimals).format(x)


def checked(a, b):
    """True if two totals match (tiny float noise ignored)."""
    return abs(float(a) - float(b)) <= 1e-6 * max(1.0, abs(float(a)), abs(float(b)))


# ---------- reading ----------

def _decode(raw, encoding):
    if encoding:
        try:
            return raw.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            raise TableError(t("err_encoding", enc=encoding))
    for enc in ("utf-8-sig", "cp949" if LANG == "ko" else "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise TableError(t("err_encoding", enc="auto"))


def _csv_rows(path, encoding=None, sep=None):
    text = _decode(Path(path).read_bytes(), encoding)
    if sep in ("\\t", "tab", "TAB"):
        sep = "\t"
    if not sep:
        if Path(path).suffix.lower() == ".tsv":
            sep = "\t"
        else:
            sample = "\n".join(text.splitlines()[:50])
            try:
                sep = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
            except csv.Error:
                sep = ","
    rows = []
    for r in csv.reader(io.StringIO(text, newline=""), delimiter=sep):
        rows.append([None if c == "" else c for c in r])
    return rows


def _xlsx_sheets(path, sheet=None):
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as e:  # damaged, encrypted, not really a workbook ...
        raise TableError(t("err_open", err=type(e).__name__))
    try:
        names = [ws.title for ws in wb.worksheets]
        if sheet is not None and sheet not in names:
            raise TableError(t("err_no_sheet", sheet=sheet, sheets=", ".join(names)))
        out = []
        for ws in wb.worksheets:
            if sheet is not None and ws.title != sheet:
                continue
            try:
                ws.reset_dimensions()  # some exporters write a wrong size; read everything
            except AttributeError:
                pass
            rows = [list(r) for r in ws.iter_rows(min_row=1, min_col=1, values_only=True)]
            out.append((ws.title, rows))
        return out
    finally:
        wb.close()


def _find_header(rows, required, scan=30):
    """Return (header_index or None, missing required names, header names found)."""
    top = rows[:scan]
    counts = [sum(1 for v in r if not is_blank(v)) for r in top]
    if not any(counts):
        return None, list(required), []
    mx = max(counts)
    need = mx if mx <= 2 else mx / 2.0
    guess = next(i for i, c in enumerate(counts) if c >= need)
    if not required:
        return guess, [], []
    want = [header_key(c) for c in required]
    best_i, best_hit = guess, 0
    for i, r in enumerate(top):
        keys = {header_key(v) for v in r if not is_blank(v)}
        hit = sum(1 for w in want if w in keys)
        if hit == len(want):
            return i, [], []
        if hit > best_hit:
            best_i, best_hit = i, hit
    keys = {header_key(v) for v in top[best_i] if not is_blank(v)}
    missing = [c for c, w in zip(required, want) if w not in keys]
    found = [norm_header(v) for v in top[best_i] if not is_blank(v)]
    return None, missing, found


def _frame(rows, h):
    from openpyxl.utils import get_column_letter
    header = [norm_header(v) for v in rows[h]]
    body = [list(r) for r in rows[h + 1:]]
    while body and all(is_blank(v) for v in body[-1]):
        body.pop()  # trailing empty rows are only formatting
    width = max([len(header)] + [len(r) for r in body])
    header += [""] * (width - len(header))
    keep = [j for j in range(width)
            if header[j] or any(j < len(r) and not is_blank(r[j]) for r in body)]
    names, seen = [], {}
    for j in keep:
        name = header[j] or t("col_unnamed", letter=get_column_letter(j + 1))
        k = name.casefold()
        if k in seen:
            seen[k] += 1
            name = "%s (%d)" % (name, seen[k])
        else:
            seen[k] = 1
        names.append(name)
    data = [[(r[j] if j < len(r) else None) for j in keep] for r in body]
    df = pd.DataFrame(data, columns=names, dtype=object)
    df[ROW] = list(range(h + 2, h + 2 + len(data)))
    df[BLANK] = [all(is_blank(v) for v in r) for r in data]
    return df


def _rename_required(df, required):
    mapping, used = {}, set()
    for want in required:
        for c in df.columns:
            if c not in used and header_key(c) == header_key(want):
                mapping[c] = want
                used.add(c)
                break
    return df.rename(columns=mapping)


_NUM_TEXT = re.compile(r"^-?(0|[1-9]\d{0,10})(\.\d+)?$")


def smart_numbers(df, skip=()):
    """CSV cells are text; turn columns that are clearly numbers into numbers.
    Columns with leading zeros (zip codes, IDs) or very long digit strings stay text."""
    for c in df.columns:
        if c in skip or c in (ROW, BLANK):
            continue
        vals = [v for v in df[c] if not is_blank(v)]
        if not vals or not all(isinstance(v, str) and _NUM_TEXT.match(v.strip()) for v in vals):
            continue
        conv = []
        for v in df[c]:
            if is_blank(v):
                conv.append(None)
            else:
                s = v.strip()
                conv.append(float(s) if "." in s else int(s))
        df[c] = pd.Series(conv, index=df.index, dtype=object)
    return df


def read_tables(path, required=(), sheet=None, encoding=None, sep=None, rename=True):
    """Read every sheet of a spreadsheet file (one 'sheet' for CSV).
    Returns a list of (sheet name or None, DataFrame or None, reason if unusable).
    rename=True renames the required columns to the spelling given in `required`."""
    path = Path(path)
    suf = path.suffix.lower()
    if suf == ".xls":
        raise TableError(t("err_xls"))
    if suf not in SPREADSHEET_SUFFIXES:
        raise TableError(t("err_type", suffix=suf or "?"))
    if suf in (".csv", ".tsv"):
        sheets = [(None, _csv_rows(path, encoding, sep))]
    else:
        sheets = _xlsx_sheets(path, sheet)
    out = []
    for name, rows in sheets:
        h, missing, found = _find_header(rows, list(required))
        if h is None:
            if not found and not any(not is_blank(v) for r in rows[:30] for v in r):
                out.append((name, None, t("err_empty")))
            else:
                shown = ", ".join(found[:8]) + (", …" if len(found) > 8 else "")
                out.append((name, None, t("err_missing", missing=", ".join(missing), found=shown or "-")))
            continue
        df = _frame(rows, h)
        if rename:
            df = _rename_required(df, required)
        if suf in (".csv", ".tsv"):
            df = smart_numbers(df)
        out.append((name, df, None))
    return out


def read_table(path, required=(), sheet=None, encoding=None, sep=None, rename=True):
    """One table: the named sheet, or else the first sheet that has the required columns."""
    results = read_tables(path, required, sheet, encoding, sep, rename)
    for name, df, reason in results:
        if df is not None:
            return name, df
    raise TableError(results[0][2] if results else t("err_empty"))


def find_col(df, name):
    """The real column name in df for `name` (ignoring case and extra spaces)."""
    for c in df.columns:
        if c not in (ROW, BLANK) and header_key(c) == header_key(name):
            return c
    raise KeyError(name)


# ---------- values ----------

_MONTH_WORD = re.compile(r"[^\W\d_]{3,}")
_TIME_PART = re.compile(r"\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:[AaPp]\.?[Mm]\.?)?")
_YMD = re.compile(r"^(\d{4})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{1,2})\.?(?=$|[\sT])(.*)$")


def _excel_serial(x):
    if isinstance(x, float) and (math.isnan(x) or math.isinf(x)):
        return None
    if not 20000 <= x <= 80000:  # 1954-10-04 ... 2119-01-11
        return None
    return _EXCEL_EPOCH + _dt.timedelta(seconds=round(float(x) * 86400))


def _parse_date_text(s, dayfirst):
    s = s.replace("\u00a0", " ").strip()
    if not s:
        return None
    if re.fullmatch(r"\d{5}(\.\d+)?", s):
        return _excel_serial(float(s))
    if re.fullmatch(r"\d{8}", s):
        try:
            return _dt.datetime.strptime(s, "%Y%m%d")
        except ValueError:
            return None
    s = re.sub(r"\([^)]*\)", " ", s)                  # "(Tue)" / "(화)"
    s = re.sub(r"\s*[년월]\s*", "-", s)                 # 2026년 11월 3일
    s = re.sub(r"\s*일(?=\s|$)", "", s).strip()
    m = _YMD.match(s)                                   # year first: never swap day/month
    if m:
        try:
            base = _dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
        rest = m.group(4).strip().lstrip("T").strip()
        if rest:
            try:
                base = _dateparser.parse(rest, default=base).replace(tzinfo=None)
            except (ValueError, OverflowError, TypeError):
                pass
        return base
    date_part = _TIME_PART.sub(" ", s)
    groups = re.findall(r"\d+", date_part)
    has_word = bool(_MONTH_WORD.search(date_part))
    has_year = any(len(g) == 4 for g in groups)
    if not (len(groups) >= 3 or (has_word and has_year and len(groups) >= 2)):
        return None  # e.g. "March", "3", "11/05" - not a full date
    try:
        return _dateparser.parse(s, dayfirst=dayfirst).replace(tzinfo=None)
    except (ValueError, OverflowError, TypeError):
        return None


def parse_date_value(v, dayfirst=False):
    """A datetime, or None if the value is blank or not a believable date (1900-2100)."""
    if is_blank(v) or isinstance(v, (bool, _dt.time)):
        return None
    if isinstance(v, _dt.datetime):
        d = v.replace(tzinfo=None)
        if hasattr(d, "to_pydatetime"):
            d = d.to_pydatetime()
    elif isinstance(v, _dt.date):
        d = _dt.datetime(v.year, v.month, v.day)
    elif isinstance(v, (int, float)):
        d = _excel_serial(v)
    else:
        d = _parse_date_text(str(v), dayfirst)
    if d is None or not 1900 <= d.year <= 2100:
        return None
    return d


def parse_dates(values, dayfirst=False):
    return pd.Series([parse_date_value(v, dayfirst) for v in values],
                     index=values.index, dtype="datetime64[ns]")


_CUR_LEFT = re.compile(r"^(?:[A-Z]{3}|[A-Z]{1,2}\$|[$€£¥₩₹])\s*")
_CUR_RIGHT = re.compile(r"\s*(?:[A-Z]{3}|[$€£¥₩₹]|원)$")


def parse_amount_value(v, decimal_comma=False):
    """A float, or None if the value is blank or not clearly a number.
    Accepts 1,234.50  $1,234.50  (500)  -500  500-  EUR 12  1 234,50 (with decimal_comma)."""
    if is_blank(v) or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        return None if (math.isnan(f) or math.isinf(f)) else f
    s = str(v).replace("\u00a0", " ").replace("\u202f", " ").replace("\u2212", "-").strip()
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1].strip()
    for _ in range(2):  # sign and currency in either order: -$5, $-5
        if s.startswith("-"):
            neg, s = not neg, s[1:].strip()
        elif s.endswith("-"):
            neg, s = not neg, s[:-1].strip()
        s = _CUR_RIGHT.sub("", _CUR_LEFT.sub("", s)).strip()
    dec, thou = (",", ".") if decimal_comma else (".", ",")
    if s.count(dec) > 1:
        return None
    whole, _, frac = s.partition(dec)
    if frac and not frac.isdigit():
        return None
    if not whole and frac:
        whole = "0"
    seps = {c for c in whole if c in (thou, " ", "'")}
    if len(seps) > 1:
        return None
    if seps:
        sp = seps.pop()
        if not re.fullmatch(r"\d{1,3}(?:%s\d{3})+" % re.escape(sp), whole):
            return None
        whole = whole.replace(sp, "")
    if not whole.isdigit() or not whole.isascii():
        return None
    f = float(whole + ("." + frac if frac else ""))
    return -f if neg else f


def parse_amounts(values, decimal_comma=False):
    return pd.Series([parse_amount_value(v, decimal_comma) for v in values],
                     index=values.index, dtype="float64")


# ---------- writing ----------

def _display_len(s):
    return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in s)


def finish_sheet(ws, formats=None, freeze="A2", widths_scan=2000):
    """Style the header row, set number formats, column widths, freeze the header, add a filter.
    formats: {header text: Excel number format}."""
    from openpyxl.styles import Alignment, Font, PatternFill
    if ws.max_row < 1 or ws.max_column < 1:
        return
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor=HEADER_FILL)
    by_col = {}
    for c in ws[1]:
        c.font, c.fill = head_font, head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        if formats and c.value in formats:
            by_col[c.column] = formats[c.value]
    ws.row_dimensions[1].height = 22
    widths = {}
    for r_i, row in enumerate(ws.iter_rows(min_row=1), start=1):
        for c in row:
            v = c.value
            if v is None:
                continue
            if r_i > 1:
                if c.column in by_col:
                    c.number_format = by_col[c.column]
                elif isinstance(v, _dt.datetime):
                    c.number_format = "yyyy-mm-dd" if v.time() == _dt.time(0) else "yyyy-mm-dd hh:mm"
            if r_i > widths_scan:
                continue
            if isinstance(v, _dt.datetime):
                n = 10 if v.time() == _dt.time(0) else 16
            elif isinstance(v, bool):
                n = 5
            elif isinstance(v, (int, float)):
                n = len(fmt_num(v)) + 1
            else:
                n = max(_display_len(line) for line in str(v).split("\n"))
            if r_i == 1:
                n += 3  # room for the filter button
            widths[c.column_letter] = max(widths.get(c.column_letter, 0), n)
    for letter, n in widths.items():
        ws.column_dimensions[letter].width = max(8, min(50, n + 2))
    if freeze:
        ws.freeze_panes = freeze
    ws.auto_filter.ref = ws.dimensions


def style_total_row(ws, row_idx):
    from openpyxl.styles import Font, PatternFill
    fill = PatternFill("solid", fgColor=TOTAL_FILL)
    for c in ws[row_idx]:
        c.font = Font(bold=True)
        c.fill = fill


def add_io_args(ap, sheet=True):
    if sheet:
        ap.add_argument("--sheet", help="sheet to read (default: first sheet that has the needed columns)")
    ap.add_argument("--encoding", help="CSV text encoding, e.g. utf-8, cp1252, cp949 (default: auto)")
    ap.add_argument("--sep", help="CSV separator: , ; | or tab (default: auto-detect)")
    ap.add_argument("--lang", choices=("en", "ko"), default="en",
                    help="message language: en (default) or ko (Korean)")
# ==== shared helpers: end ====


def list_inputs(folder, recursive):
    pattern = "**/*" if recursive else "*"
    files = [p for p in folder.glob(pattern) if p.is_file()]
    keep = [p for p in files
            if p.suffix.lower() in SPREADSHEET_SUFFIXES + (".xls",) and not p.name.startswith(".")]
    return sorted(keep, key=lambda p: str(p.relative_to(folder)).casefold())


def build_parser():
    ap = argparse.ArgumentParser(
        prog="merge_files.py", formatter_class=argparse.RawDescriptionHelpFormatter,
        description="Merge every .xlsx/.csv file in a folder into one sheet (see the top of this file for details).")
    ap.add_argument("folder", help="folder with the files to merge")
    ap.add_argument("-o", "--output", default="merged.xlsx", help="result workbook (default: merged.xlsx)")
    ap.add_argument("--date-col", help="date column (default: Date)")
    ap.add_argument("--client-col", "--key-col", dest="client_col", help="key column (default: Client)")
    ap.add_argument("--amount-col", help="amount column (default: Amount)")
    ap.add_argument("--dayfirst", action="store_true", help="dates are day/month/year")
    ap.add_argument("--decimal-comma", action="store_true", help="amounts look like 1.234,56")
    ap.add_argument("--all-sheets", action="store_true", help="read every sheet of each workbook")
    ap.add_argument("--recursive", action="store_true", help="include sub-folders")
    add_io_args(ap, sheet=False)
    return ap


def main(argv=None):
    global LANG
    argv = sys.argv[1:] if argv is None else argv
    if not argv:
        print(__doc__)
        return 2
    a = build_parser().parse_args(argv)
    LANG = a.lang
    ko = LANG == "ko"
    date_col = a.date_col or ("날짜" if ko else "Date")
    key_col = a.client_col or ("거래처" if ko else "Client")
    amt_col = a.amount_col or ("금액" if ko else "Amount")
    required = [date_col, key_col, amt_col]

    folder, out = Path(a.folder), Path(a.output)
    if not folder.is_dir():
        print(t("err_not_folder", path=folder))
        return 1
    if out.suffix.lower() != ".xlsx":
        print(t("err_out_xlsx", path=out))
        return 1
    files = list_inputs(folder, a.recursive)
    if not files:
        print(t("err_no_files", path=folder))
        return 1

    out_abs = out.resolve()
    frames, skipped, labels_in_order = [], [], []
    names = {}  # casefold column name -> first spelling seen, so "region" and "Region" merge
    for f in files:
        label = str(f.relative_to(folder))
        if f.name.startswith("~$"):
            skipped.append((label, t("skip_lock")))
            continue
        if f.resolve() == out_abs:
            skipped.append((label, t("skip_output")))
            continue
        try:
            if a.all_sheets:
                tables = [(name, df, reason) for name, df, reason in
                          read_tables(f, required, None, a.encoding, a.sep)]
            else:
                name, df = read_table(f, required, None, a.encoding, a.sep)
                tables = [(None, df, None)]
        except TableError as e:
            skipped.append((label, str(e)))
            continue
        except Exception as e:  # never crash on one bad file
            skipped.append((label, t("skip_unreadable", err="%s: %s" % (type(e).__name__, str(e)[:120]))))
            continue
        for sheet_name, df, reason in tables:
            lab = label if sheet_name is None else "%s [%s]" % (label, sheet_name)
            if df is None:
                skipped.append((lab, reason))
                continue
            df = df.rename(columns={c: names.setdefault(c.casefold(), c) for c in df.columns
                                    if c not in (ROW, BLANK)})
            df[t("c_source")] = lab
            frames.append(df)
            labels_in_order.append(lab)

    if not frames:
        print(t("err_no_usable"))
        for lab, why in skipped:
            print("  %s - %s" % (lab, why))
        return 1

    all_ = pd.concat(frames, ignore_index=True, sort=False)
    blank_rows = int(all_[BLANK].astype(bool).sum())
    all_ = all_[~all_[BLANK].astype(bool)].reset_index(drop=True)
    src_col, row_col = t("c_source"), t("c_row")
    all_ = all_.rename(columns={ROW: row_col}).drop(columns=[BLANK])

    dates = parse_dates(all_[date_col], a.dayfirst)
    amounts = parse_amounts(all_[amt_col], a.decimal_comma)
    keys = all_[key_col].map(lambda v: clean_text(v))
    reasons = []
    for raw_d, d, raw_a, x, k in zip(all_[date_col], dates, all_[amt_col], amounts, keys):
        r = []
        if pd.isna(d):
            r.append(t("r_date_blank") if is_blank(raw_d) else t("r_date", raw=show(raw_d)))
        if pd.isna(x):
            r.append(t("r_amount_blank") if is_blank(raw_a) else t("r_amount", raw=show(raw_a)))
        if is_blank(k):
            r.append(t("r_key_blank", col=key_col))
        reasons.append("; ".join(r))
    need = pd.Series([bool(r) for r in reasons], index=all_.index)

    order = required + [c for c in all_.columns if c not in required + [src_col, row_col]]
    review = all_.loc[need, order + [src_col, row_col]].copy()
    review.insert(0, t("c_reason"), [r for r in reasons if r])

    ok = all_[~need].copy()
    ok[date_col] = dates[~need]
    ok[amt_col] = amounts[~need]
    ok[key_col] = keys[~need]
    month_col = t("c_month")
    ok[month_col] = ok[date_col].dt.strftime("%Y-%m")
    lead = [date_col, key_col, amt_col, month_col]
    tail = [src_col, row_col]
    ok = ok[lead + [c for c in ok.columns if c not in lead + tail] + tail]
    ok = ok.sort_values([date_col], kind="stable")

    total_col = t("c_total")
    if len(ok):
        pivot = ok.groupby([key_col, month_col])[amt_col].sum().unstack(fill_value=0.0)
        pivot = pivot.reindex(columns=sorted(pivot.columns))
    else:
        pivot = pd.DataFrame(index=pd.Index([], name=key_col))
    pivot[total_col] = pivot.sum(axis=1)
    pivot = pivot.sort_values(total_col, ascending=False)
    pivot.loc[total_col] = pivot.sum()
    summary = pivot.reset_index().rename(columns={"index": key_col})
    summary.columns.name = None

    # per-file log
    log_rows = []
    counts_read = all_[src_col].value_counts()
    counts_ok = ok[src_col].value_counts()
    counts_rev = review[src_col].value_counts()
    for lab in labels_in_order:
        log_rows.append([lab, t("st_merged"), int(counts_read.get(lab, 0)),
                         int(counts_ok.get(lab, 0)), int(counts_rev.get(lab, 0)), ""])
    for lab, why in skipped:
        log_rows.append([lab, t("st_skipped"), None, None, None, why])
    files_df = pd.DataFrame(log_rows, dtype=object, columns=[
        t("c_file"), t("c_status"), t("c_read"), t("c_merged"), t("c_review"), t("c_reason")])

    amount_fmt = "#,##0.00"
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        with pd.ExcelWriter(out, engine="openpyxl") as w:
            summary.to_excel(w, sheet_name=t("sh_summary"), index=False)
            ok.to_excel(w, sheet_name=t("sh_merged"), index=False)
            if len(review):
                review.to_excel(w, sheet_name=t("sh_review"), index=False)
            files_df.to_excel(w, sheet_name=t("sh_files"), index=False)
            ws = w.sheets[t("sh_summary")]
            finish_sheet(ws, {c: amount_fmt for c in summary.columns if c != key_col}, freeze="B2")
            style_total_row(ws, ws.max_row)
            finish_sheet(w.sheets[t("sh_merged")], {amt_col: amount_fmt, date_col: "yyyy-mm-dd"})
            if len(review):
                finish_sheet(w.sheets[t("sh_review")])
            finish_sheet(w.sheets[t("sh_files")])
    except PermissionError:
        print(t("err_locked", path=out))
        return 1

    src_total = float(ok[amt_col].sum())
    sum_total = float(pivot[total_col].iloc[-1])
    total_ok = checked(src_total, sum_total)
    rows_ok = len(all_) == len(ok) + len(review)
    print(t("done", files=len(labels_in_order), skipped=len(skipped), rows=len(all_), out=out))
    print(t("check", a=fmt_num(src_total), b=fmt_num(sum_total), ok=t("ok") if total_ok else t("mismatch")))
    print(t("rows", read=len(all_), merged=len(ok), review=len(review), ok=t("ok") if rows_ok else t("mismatch")))
    if blank_rows:
        print(t("blank_rows", n=blank_rows))
    if skipped:
        print(t("skipped"))
        for lab, why in skipped:
            print("  %s - %s" % (lab, why))
    if len(review):
        print(t("review", n=len(review), col=key_col))
    variants = {}
    for k in ok[key_col].dropna().unique():
        variants.setdefault(str(k).casefold(), []).append(str(k))
    dup = [v for v in variants.values() if len(v) > 1]
    if dup:
        print(t("case_note", n=len(dup), col=key_col, ex=" / ".join("'%s'" % s for s in dup[0][:2])))
    if not (total_ok and rows_ok):
        print(t("check_failed"))
        return 3
    return 0


if __name__ == "__main__":
    sys.exit(main())
