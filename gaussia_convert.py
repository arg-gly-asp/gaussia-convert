#!/usr/bin/env python
# coding: utf-8
 
# In[14]:
 
import argparse
from tester import TEST_MODEL_FILE
from openpyxl import load_workbook
import pandas as pd
import time
from datetime import datetime
import re
from collections import defaultdict
import os
from itertools import groupby
 
# #### Project: These set of functions together take an excel file that tracks a certain cell line growth in our lab and converts it into a dataframe format.
 
# In[15]:
 
 
### Step 1: Classify sheet as 'good' format or 'bad' format
 
# In[16]:
 
 
### Step 2: For a good format sheet, On column b, look for the second date on that column. Look for uninterrupted chains of numbers where the chain length is divisble by 3 on that row with the date. 
##Once you've identified the chains, split that chain up. 
## If the chain is more than 1 cell from the date then don't proceed.
### Save the date, save the file name, get the passage from the sheet name. v1 you get from the first 3 in thatchain
### v2 you get from the second and v3 the third. The letter comes from counting the first multiple of the chain
#### Save that data in a dataframe.
 
# In[17]:
 
 
def load_workbooks(folder_path): #Loads all workbooks in a folder 
    workbooks = []
    for filename in os.listdir(folder_path):
        if filename.endswith(('.xlsx', '.xlsm')) and not filename.startswith('~$'):
            path = os.path.join(folder_path, filename)
            wb = load_workbook(path)
            workbooks.append({'filename': filename, 'path': path, 'workbook': wb})
    return workbooks
 
# In[18]:
 
 
def parse_gbx_string(s):
    match = re.match(r'^GBX(\d+)P(\d+)', s)
    if not match:
        raise ValueError(f"String '{s}' doesn't match expected GBX###P# format")
    
    model_number = match.group(1)
    passage_number = match.group(2)
    
    return model_number, passage_number
 
def get_model_number(s):
    return parse_gbx_string(s)[0]
 
def get_passage_number(s):
    return parse_gbx_string(s)[1]
 
def get_attempt_number(s):
    """GBX683P1_2 -> 2. No underscore (or nothing after it) -> 1."""
    return TEST_MODEL_FILE.parse_sheet_title(s)[2]
 
# In[19]:
 
 
def group_numbers(nums):
    trimmed = nums[:-4]
    result = {}
    for i, val in enumerate(trimmed):
        letter = chr(ord('A') + i // 3)
        result.setdefault(letter, []).append(val)
 
    # Drop any key whose group has a None, or doesn't have exactly 3 values
    result = {
        k: v for k, v in result.items()
        if len(v) == 3 and None not in v
    }
    return result
 
# In[20]:
 
 
def drop_non_numerics(lst):
    result = []
    for x in lst:
        if isinstance(x, bool):
            continue
        if isinstance(x, (int, float)):
            result.append(x)
        elif isinstance(x, str):
            try:
                result.append(float(x) if '.' in x else int(x))
            except ValueError:
                pass
    return result
 
# In[34]:
 
 
"""
QC pass for sgluc Excel files, meant to run BEFORE gaussia_values ingestion.
 
Strategy: skip + log. Nothing here modifies source files. Any sheet with a
flagged issue is left out of the "clean" list and written to the report,
so it can be fixed by hand in Excel and re-checked.
 
Checks:
- Sheet title parses into model_id/passage
- The header row (directly above the first date) has a Negative column.
  No Negative header is an ERROR, and the sheet is skipped by ingestion.
- Value count from column C through the Negative triplicate is a clean
  multiple of 3 (triplets). Nothing to the right of Negative is read.
- Designation letters in the header row run A, B, C... in order, with none
  skipped or repeated. Anything else is an ERROR, and the sheet is skipped
  by ingestion.
- Dates in column B start with the earliest and get later going down.
  Out-of-order or repeated dates are a WARNING; the rows are still ingested.
- No date in column B is in the future or before the Date of Surgery (ERROR).
  Ingestion leaves those rows out, or skips the whole sheet if it's day 0.
- Gaps of more than MAX_GAP_DAYS between dates (WARNING).
- Measurements (WARNINGs only): triplets with a CV above MAX_CV, the same
  triplet on two different dates, and zero or negative readings.
- Across all sheets and files: the same model/passage/attempt in more than
  one sheet is an ERROR, and ingestion skips every copy. A passage whose
  day 0 comes before the previous passage's last reading is a WARNING.
 
Assumes the same helper functions used in the ingestion script
(get_model_number, get_passage_number, load_workbooks) are importable
from your existing utils module — swap the import below to match.
"""
 
from datetime import datetime
import logging
from pathlib import Path
import statistics
 
# from your_utils_module import load_workbooks, get_model_number, get_passage_number
 
logging.basicConfig(
    filename='qc_report.log',
    filemode='w',
    level=logging.INFO,
    format='%(asctime)s | %(levelname)s | %(message)s'
)

SUCCESS = 26
logging.addLevelName(SUCCESS, 'SUCCESS')
LEVELS = {'ERROR': logging.ERROR, 'WARNING': logging.WARNING, 'SUCCESS': SUCCESS}
DATA_START_COL = 3  # column C — first real-data column, matches ingestion script
MAX_GAP_DAYS = 30   # warn when two measurement dates are further apart than this
MAX_CV = 0.25       # warn when a triplet's coefficient of variation is above this (25%)
 
 
def find_date_rows(ws):
    """Return list of row numbers in column B that hold a real datetime."""
    return [cell.row for cell in ws["B"] if isinstance(cell.value, datetime)]
 
 
def check_title_parses(ws_title):
    """Try the same title parsing the ingestion script relies on."""
    try:
        model_id = get_model_number(ws_title)
        passage = get_passage_number(ws_title)
        if model_id is None or passage is None:
            return None, None, f"Title '{ws_title}' parsed but returned None"
        return model_id, passage, None
    except Exception as e:
        return None, None, f"Title '{ws_title}' failed to parse: {e}"
 
 
def is_negative_label(val):
    """True for a Negative control header: 'Negative', 'Neg', 'Negative Control'..."""
    return isinstance(val, str) and val.strip().lower().startswith('neg')


def find_last_data_col(ws, header_row):
    """
    Last column that should ever be read: the 3rd replicate of the FIRST
    Negative header, reading left to right from column C. The header sits over
    the first of its 3 columns, same as the designation letters.

    Raises ValueError if the header row has no Negative column.
    """
    for col in range(DATA_START_COL, ws.max_column + 1):
        if is_negative_label(ws.cell(row=header_row, column=col).value):
            return col + 2
    raise ValueError(f"no Negative header found in header row {header_row}")


def scan_row(ws, row_num, last_col):
    """
    Every non-blank value on the row from column C through last_col (the end of
    the Negative triplicate, see find_last_data_col). Never reads past it.

    Stays inside ws.max_column, because openpyxl's ws.cell() creates cells that
    don't exist yet.
    """
    values = []
    for col in range(DATA_START_COL, min(last_col, ws.max_column) + 1):
        v = ws.cell(row=row_num, column=col).value
        if v is not None:
            values.append(v)
    return values


def check_first_date(ws):
    """The first date in column B should be the day-0 (injection) row, which
    has no measurements. If any of the 5 columns after B (C-G) holds a
    number on that row, the sheet has no real first_date. Returns an
    issue string, or None if the sheet is fine."""
    date_rows = find_date_rows(ws)
    if not date_rows:
        return None                       # already flagged by "No datetime found"
    row = date_rows[0]
    for col in range(DATA_START_COL, DATA_START_COL + 5):
        cell = ws.cell(row=row, column=col)
        if drop_non_numerics([cell.value]):
            return (f"Row {row}: first date has a number in {cell.coordinate} "
                    f"({cell.value}); expected a blank day-0 row, so this sheet "
                    f"has no first_date")
    return None
 
def check_date_order(ws, date_rows):
    """
    The first date in column B should be the earliest, and every date after it
    should be later than the one above. Returns a list of issue strings for
    dates that go backwards and dates that appear more than once. Only
    reports; the rows are still ingested.
    """
    dates = [(row, ws.cell(row=row, column=2).value.date()) for row in date_rows]
    if not dates:
        return []
    issues = []
    first_row, first_date = dates[0]
    for (prev_row, prev_date), (row, date) in zip(dates, dates[1:]):
        if date < first_date:
            issues.append(f"Row {row}: date {date} is before the first date "
                          f"({first_date}, row {first_row})")
        elif date < prev_date:
            issues.append(f"Row {row}: date {date} is earlier than the date above it "
                          f"({prev_date}, row {prev_row})")

    rows_by_date = defaultdict(list)
    for row, date in dates:
        rows_by_date[date].append(row)
    for date, rows in rows_by_date.items():
        if len(rows) > 1:
            issues.append(f"Date {date} appears {len(rows)} times: rows {rows}")
    return issues


def check_triplets(ws, date_rows, last_col):
    """
    For each date row, check that the number of readings from column C through
    the Negative triplicate is a clean multiple of 3.

    The first date row is day 0 (injection) and is blank by design, so it
    is skipped. Rows with no values at all (not measured yet / harvested)
    pass, since 0 is a multiple of 3.
    """
    issues = []
    for row_num in date_rows[1:]:          # skip day 0
        values = drop_non_numerics(scan_row(ws, row_num, last_col))
        if len(values) % 3 != 0:
            issues.append(
                f"Row {row_num}: {len(values)} readings found up to the Negative control, "
                f"not divisible by 3 (check for a missing/extra replicate or stray value)"
            )
    return issues
 
 
def find_labeled_date(ws, label, stop_row):
    """Date next to a label above the data, e.g. 'Date of Surgery' in C2 with
    the date in F2. Searches rows above stop_row for a cell starting with the
    label, then takes the first real date to its right. None if not found."""
    for row in ws.iter_rows(min_row=1, max_row=stop_row - 1):
        for cell in row:
            if isinstance(cell.value, str) and cell.value.strip().lower().startswith(label.lower()):
                for c in range(cell.column + 1, ws.max_column + 1):
                    v = ws.cell(row=cell.row, column=c).value
                    if isinstance(v, datetime):
                        return v.date()
    return None


def bad_date_rows(ws, date_rows):
    """{row: reason} for date rows whose date is in the future or before the
    Date of Surgery. Used by QC (ERROR) and build_records (row left out)."""
    today = datetime.now().date()
    surgery = find_labeled_date(ws, 'date of surgery', date_rows[0]) if date_rows else None
    bad = {}
    for row in date_rows:
        d = ws.cell(row=row, column=2).value.date()
        if d > today:
            bad[row] = f"date {d} is in the future"
        elif surgery and d < surgery:
            bad[row] = f"date {d} is before the Date of Surgery ({surgery})"
    return bad


def check_date_gaps(ws, date_rows):
    """Consecutive dates more than MAX_GAP_DAYS apart, which often means a
    missing row or a wrong month. Backwards dates are left to check_date_order."""
    issues = []
    dates = [(row, ws.cell(row=row, column=2).value.date()) for row in date_rows]
    for (prev_row, prev_date), (row, date) in zip(dates, dates[1:]):
        gap = (date - prev_date).days
        if gap > MAX_GAP_DAYS:
            issues.append(f"Row {row}: {gap} days since the date above it "
                          f"({prev_date}, row {prev_row}); more than {MAX_GAP_DAYS}")
    return issues


def triplet_columns(ws, header_row, last_col):
    """[(label, start_col), ...] for every letter plus the Negative control."""
    return designation_columns(ws, header_row) + [('Negative', last_col - 2)]


def check_measurements(ws, date_rows, last_col):
    """Warnings about the readings themselves, for every letter and the
    Negative control on every date after day 0:
      - triplets whose coefficient of variation is above MAX_CV
      - the same triplet on two different dates (often a copied row)
      - zero or negative readings"""
    issues = []
    seen = defaultdict(list)                  # (label, values) -> [(row, date)]
    for row in date_rows[1:]:
        date = ws.cell(row=row, column=2).value.date()
        for label, start_col in triplet_columns(ws, date_rows[0] - 1, last_col):
            values, status = read_triplet(ws, row, start_col)
            if status != 'ok':
                continue
            seen[(label, values)].append((row, date))
            mean = statistics.mean(values)
            if mean > 0:
                cv = statistics.stdev(values) / mean
                if cv > MAX_CV:
                    issues.append(f"Row {row} {label}: replicates {values} have a CV of "
                                  f"{cv:.0%}, above {MAX_CV:.0%}")
        for col in range(DATA_START_COL, min(last_col, ws.max_column) + 1):
            cell = ws.cell(row=row, column=col)
            nums = drop_non_numerics([cell.value])
            if nums and nums[0] <= 0:
                issues.append(f"{cell.coordinate}: reading is {nums[0]} (zero or negative)")

    for (label, values), hits in seen.items():
        if len({date for _, date in hits}) > 1:
            where = ', '.join(f"row {r} ({d})" for r, d in hits)
            issues.append(f"{label}: identical triplet {values} on different dates: {where}")
    return issues


def sheet_key(ws):
    """(model, passage, attempt) from the sheet title, or None if it doesn't parse."""
    try:
        return tuple(TEST_MODEL_FILE.parse_sheet_title(ws.title))
    except ValueError:
        return None


def find_duplicate_sheets(workbooks):
    """{(model, passage, attempt): [(filename, sheet), ...]} for every key that
    appears in more than one sheet, in the same file or across files.
    GBX720P1 and GBX720P1_1 count as the same sheet (attempt 1)."""
    found = defaultdict(list)
    for item in workbooks:
        for ws in item['workbook'].worksheets:
            key = sheet_key(ws)
            if key:
                found[key].append((item['filename'], ws.title))
    return {k: v for k, v in found.items() if len(v) > 1}


def last_reading_date(ws, date_rows, last_col):
    """Latest date row (after day 0) that has any numeric reading, or None."""
    dates = [ws.cell(row=r, column=2).value.date() for r in date_rows[1:]
             if drop_non_numerics(scan_row(ws, r, last_col))]
    return max(dates) if dates else None


def check_across_sheets(workbooks):
    """Checks that need more than one sheet. Returns
    {(filename, sheet): [(level, message), ...]}.
      - ERROR: the same model/passage/attempt in more than one sheet
      - WARNING: a passage's day 0 comes before the last reading of every
        sheet of the previous passage of the same model"""
    issues = defaultdict(list)
    for key, copies in find_duplicate_sheets(workbooks).items():
        for fname, sname in copies:
            others = '; '.join(f"{f} | {s}" for f, s in copies if (f, s) != (fname, sname))
            issues[(fname, sname)].append(
                ('ERROR', f"GBX{key[0]}P{key[1]} attempt {key[2]} is also in: {others}"))

    passages = defaultdict(lambda: defaultdict(list))   # model -> passage -> [sheet info]
    for item in workbooks:
        for ws in item['workbook'].worksheets:
            key = sheet_key(ws)
            date_rows = find_date_rows(ws)
            if not key or not date_rows:
                continue
            try:
                last_col = find_last_data_col(ws, date_rows[0] - 1)
            except ValueError:
                continue
            day0 = ws.cell(row=date_rows[0], column=2).value.date()
            passages[key[0]][int(key[1])].append(
                (item['filename'], ws.title, day0, last_reading_date(ws, date_rows, last_col)))

    for model, by_passage in passages.items():
        order = sorted(by_passage)
        for prev_p, next_p in zip(order, order[1:]):
            prev_lasts = [last for *_, last in by_passage[prev_p] if last]
            if not prev_lasts:
                continue
            earliest_last = min(prev_lasts)
            for fname, sname, day0, _ in by_passage[next_p]:
                if day0 < earliest_last:
                    issues[(fname, sname)].append(
                        ('WARNING', f"day 0 ({day0}) is before the last reading of passage "
                                    f"P{prev_p} ({earliest_last}); passages look out of time order"))
    return issues


def qc_check_workbook(item, cross_sheet_issues=None):
    filename = item['filename']
    wb = item['workbook']
    cross_sheet_issues = cross_sheet_issues or {}
    result = {'filename': filename, 'clean_sheets': [], 'flagged_sheets': []}
 
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        issues = list(cross_sheet_issues.get((filename, sheet_name), []))

        model_id, passage, title_err = check_title_parses(ws.title)
        if title_err:  # We don't need to read the file if the name is not in the correct format. It's redundant in many cases.
            issues.append(('ERROR', title_err))                  # <- was a WARNING
        else:
            date_rows = find_date_rows(ws)
            
            if not date_rows:                                
                issues.append(('ERROR', "No datetime found in column B"))
            else:
                first_date_issue = check_first_date(ws)
                if first_date_issue:
                    issues.append(('ERROR', first_date_issue))
                letter_issue = check_letter_sequence(ws, date_rows[0] - 1)
                if letter_issue:
                    issues.append(('ERROR', letter_issue))
                issues.extend(('WARNING', m) for m in check_date_order(ws, date_rows))
                for row, reason in bad_date_rows(ws, date_rows).items():
                    issues.append(('ERROR', f"Row {row}: {reason}"))
                issues.extend(('WARNING', m) for m in check_date_gaps(ws, date_rows))
                # Rows that have readings but no datetime in column B
                letter_cols = designation_columns(ws, date_rows[0] - 1)
                if letter_cols:
                    num_cols = (len(letter_cols) + 1) * 3      # letters + Negative control, 3 replicates each
                    undated = find_undated_data_rows(ws, date_rows, num_cols)
                    if undated:
                        issues.append(('WARNING',
                                       f"{len(undated)} data row(s) missing a date in column B: rows {undated}"))
                try:
                    last_col = find_last_data_col(ws, date_rows[0] - 1)
                except ValueError as e:      # no Negative header
                    issues.append(('ERROR', str(e)))
                else:
                    issues.extend(('WARNING', m) for m in check_triplets(ws, date_rows, last_col))
                    issues.extend(('WARNING', m) for m in check_measurements(ws, date_rows, last_col))

        for level, msg in issues:
            logging.log(LEVELS[level], f"{filename} | {sheet_name} | {msg}")

        if issues:
            result['flagged_sheets'].append({'sheet': sheet_name, 'issues': issues})
        else:
            logging.log(SUCCESS, f"{filename} | {sheet_name} | passed all checks")
            result['clean_sheets'].append(sheet_name)
 
    return result
 
 
# In[35]:
 
 
def run_qc(workbooks):
    """Run QC against an already-loaded list of workbook items (see
    load_workbooks). Returns the per-workbook results; does not load
    anything itself, so QC and ingestion always see the exact same
    in-memory sheets."""
    cross_sheet_issues = check_across_sheets(workbooks)
    all_results = [qc_check_workbook(item, cross_sheet_issues) for item in workbooks]
 
    total_flagged = sum(len(r['flagged_sheets']) for r in all_results)
    total_clean = sum(len(r['clean_sheets']) for r in all_results)
 
    print(f"QC complete: {total_clean} sheet(s) clean, {total_flagged} sheet(s) flagged.")
    if total_flagged:
        print("\nFlagged sheets:")
        for r in all_results:
            for flagged in r['flagged_sheets']:
                print(f"\n  {r['filename']} | {flagged['sheet']}")
                for level, issue in flagged['issues']:
                    print(f"    - [{level}] {issue}")
    return all_results


def find_undated_data_rows(ws, date_rows, num_cols, date_col=2):
    """
    Row numbers below the first (day-0) date row that hold numeric readings
    in the data columns but have no datetime in column B. These are the
    rows build_records() silently skips, because it only reads date rows.

    num_cols : how many columns from column C to check (letters + Negative, x3).
    """
    last_col = min(DATA_START_COL + num_cols - 1, ws.max_column)  # don't create cells past the sheet edge
    undated = []
    for r in range(date_rows[0] + 1, ws.max_row + 1):
        if isinstance(ws.cell(row=r, column=date_col).value, datetime):
            continue
        row_vals = [ws.cell(row=r, column=c).value for c in range(DATA_START_COL, last_col + 1)]
        if drop_non_numerics(row_vals):
            undated.append(r)
    return undated
# In[36]:
 
def load_one(path):
    """Load a single workbook in the same item shape load_workbooks() returns."""
    return {'filename': os.path.basename(path), 'path': path, 'workbook': load_workbook(path)}
 #comment under lod_one
 
def designation_columns(ws, header_row):
    """[(letter, start_col), ...] from the header row above the first date row.
    Reads left to right from column C and stops at the 'Negative' control
    column, so the control is never a designation. Each letter owns the 3
    columns starting at start_col (its triplicate)."""
    found = []
    for col in range(DATA_START_COL, ws.max_column + 1):
        val = ws.cell(row=header_row, column=col).value
        if is_negative_label(val):
            break
        if isinstance(val, str):
            label = val.strip()
            if len(label) == 1 and label.isalpha():
                found.append((label.upper(), col))
    return found
 
 
def designation_letters(ws, header_row):
    return [letter for letter, _ in designation_columns(ws, header_row)]
 
 
def check_letter_sequence(ws, header_row):
    """The designation letters in the header row (left of Negative) should run
    A, B, C... in order with none skipped or repeated. Returns an issue string,
    or None if they're fine or there are no letters (build_records already
    skips sheets with no letters). Used by both QC and build_records, so a
    sheet that fails here is flagged as an ERROR and never ingested."""
    letters = designation_letters(ws, header_row)
    if not letters:
        return None
    expected = [chr(ord('A') + i) for i in range(len(letters))]
    if letters != expected:
        return (f"Header row {header_row}: designation letters are "
                f"{', '.join(letters)}; expected {', '.join(expected)}")
    return None


def read_triplet(ws, row, start_col):
    """The 3 replicate readings for one mouse on one date row, read by column
    position (not by order), so a harvested/blank mouse can't shift the
    others. Returns (values, status): status is 'ok', 'empty' (nothing
    numeric, e.g. blank or a harvest note) or 'partial' (1-2 numbers)."""
    cells = [ws.cell(row=row, column=start_col + i).value for i in range(3)]
    nums = [drop_non_numerics([c]) for c in cells]
    n_ok = sum(1 for n in nums if n)
    if n_ok == 3:
        return tuple(n[0] for n in nums), 'ok'
    return None, ('empty' if n_ok == 0 else 'partial')
 
 
def build_records(workbooks, sheet=None, designation=None):
    """Loop every sheet of every workbook. Returns (records, skipped, warnings).
    One TEST_MODEL_FILE per designation letter per measurement date per sheet,
    carrying that mouse's 3 replicate values.
 
    The FIRST date row in column B is the injection date (day 0) and holds no
    measurements: it is recorded as first_date but never read for data. Real
    data starts on the second date row."""
    records, skipped, warnings = [], [], []
    duplicates = {copy for copies in find_duplicate_sheets(workbooks).values() for copy in copies}
    for item in workbooks:
        wb = item['workbook']
        for sheet_name in wb.sheetnames:
            if sheet and sheet_name != sheet:
                continue
            ws = wb[sheet_name]
            try:
                TEST_MODEL_FILE.parse_sheet_title(ws.title)
            except ValueError as e:      # bad sheet title
                skipped.append((item['filename'], sheet_name, str(e)))
                continue
            if (item['filename'], sheet_name) in duplicates:   # same sheet in 2+ places
                skipped.append((item['filename'], sheet_name,
                                "same model/passage/attempt is in another sheet; no copy is ingested"))
                continue
            date_rows = find_date_rows(ws)
            if not date_rows:
                skipped.append((item['filename'], sheet_name, "no datetime in column B"))
                continue
            if len(date_rows) < 2:
                skipped.append((item['filename'], sheet_name,
                                "only the first (day 0) date is present, no data rows yet"))
                continue
            try:
                last_col = find_last_data_col(ws, date_rows[0] - 1)
            except ValueError as e:      # no Negative header
                skipped.append((item['filename'], sheet_name, str(e)))
                continue
            columns = designation_columns(ws, date_rows[0] - 1)
            if not columns:
                skipped.append((item['filename'], sheet_name,
                                f"no designation letters found in header row {date_rows[0] - 1}"))
                continue
            letter_issue = check_letter_sequence(ws, date_rows[0] - 1)
            if letter_issue:             # letters out of order: don't write bad data
                skipped.append((item['filename'], sheet_name, letter_issue))
                continue
            bad_dates = bad_date_rows(ws, date_rows)
            if date_rows[0] in bad_dates:    # day 0 is wrong, so first_date would be too
                skipped.append((item['filename'], sheet_name,
                                f"day-0 row {date_rows[0]}: {bad_dates[date_rows[0]]}"))
                continue
            if bad_dates:
                warnings.append((item['filename'], sheet_name, "rows left out because of date errors: " +
                                 ', '.join(f"row {r} ({why})" for r, why in bad_dates.items())))
            # cross-check on the first data row: triplets = letters + 1 Negative control
            first_vals = scan_row(ws, date_rows[1], last_col)
            n_triplets = len(drop_non_numerics(first_vals)) // 3
            if n_triplets != len(columns) + 1:
                warnings.append((item['filename'], sheet_name,
                                 f"{len(columns)} letter(s) in header but {n_triplets} triplet(s) "
                                 f"on row {date_rows[1]} (expected letters + 1 Negative)"))
            partial = []
            for row_num in date_rows[1:]:           # skip row 0: day 0, no data
                if row_num in bad_dates:
                    continue                        # future / before surgery date
                row_date = ws.cell(row=row_num, column=2).value
                for letter, start_col in columns:
                    if designation and letter != designation.upper():
                        continue
                    values, status = read_triplet(ws, row_num, start_col)
                    if status == 'partial':
                        partial.append(f"row {row_num} {letter}")
                    if status != 'ok':
                        continue                    # harvested / no reading this date
                    records.append(TEST_MODEL_FILE.from_worksheet(
                        item['filename'], ws, designation=letter,
                        date=row_date, values=values))
            if partial:
                warnings.append((item['filename'], sheet_name,
                                 f"incomplete triplet (1-2 numbers) left out at: {', '.join(partial)}"))
    return records, skipped, warnings
 
 
def run(workbooks, sheet=None, designation=None):
    """QC the loaded workbooks, build the records, return (df, qc_results).
    QC only reports; it never removes sheets, so you can compare the QC
    report against what ended up in the dataframe."""
    qc_results = run_qc(workbooks)
    records, skipped, warnings = build_records(workbooks, sheet=sheet, designation=designation)
    for fname, sname, reason in warnings:
        print(f'WARNING {fname} | {sname} | {reason}')
    for fname, sname, reason in skipped:
        print(f'SKIPPED {fname} | {sname} | {reason}')
    df = pd.DataFrame([r.to_dict() for r in records])
    return df, qc_results
 
 
if __name__ == '__main__':
    parser = argparse.ArgumentParser(description="Build TEST_MODEL_FILE records from gaussia Excel files.")
    parser.add_argument("-d", help="Folder of workbooks to run.")
    parser.add_argument("-f", help="Single workbook file to run.")
    parser.add_argument("--sheet", help="Only process the sheet with this exact title, e.g. GBX683P1_2.")
    parser.add_argument("--designation", help="Only keep this designation letter, e.g. A.")
    parser.add_argument("-o", "--output", default="gaussia_inputs.xlsx",
                        help="Excel file to write the dataframe to (default gaussia_inputs.xlsx).")
    args = parser.parse_args()
    try:
        if args.d:
            workbooks = load_workbooks(args.d)
        elif args.f:
            workbooks = [load_one(args.f)]    #
        else:
            workbooks = []
            print('No workbook folder or file selected.')
        if workbooks:
            df, qc_results = run(workbooks, sheet=args.sheet, designation=args.designation)
            print(df.to_string(index=False) if not df.empty else 'No records built.')
            if not df.empty:
                df.to_excel(args.output, sheet_name='gaussia_inputs', index=False)
                print(f'Wrote {len(df)} row(s) to {args.output}')
    except Exception as e:
        print(str(e))
    finally:
        print('Done')