#!/usr/bin/env python3
"""Export only public, settled 2027 aggregate figures from the private workbook.

Requires openpyxl. Never copy the workbook, receipt numbers or source rows to Git.
No formulas are trusted as cached results: reproduce the workbook's settlement gate.
"""
import argparse
import datetime as dt
import json
import re
import sys
from collections import defaultdict
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

YEAR = 2027
MAX_SAFE = 2**53 - 1
SHEETS = {
    'actual': ('実馬券', 1207, ('開催日','区分','競馬場','R','券種','購入額（円）','払戻額（円）'), (11,)),
    'verification': ('検証', 2007, ('開催日','区分','競馬場','R','検証方式','仮想購入額（円）','仮想払戻（円）'), (11,12)),
}
KINDS = {'単勝','複勝','ワイド','馬連','馬単','3連複','3連単','その他'}


def present(value):
    return value is not None and value != ''


def integer(value, minimum):
    return type(value) in (int, float) and minimum <= value <= MAX_SAFE and value == int(value)


def label(value):
    return isinstance(value, str) and bool(value.strip()) and not value.startswith('=')


def race(value):
    if integer(value, 1):
        return str(int(value))
    if isinstance(value, str):
        found = re.fullmatch(r'([0-9]+)\s*[RrＲ]?', value.strip())
        if found and int(found[1]) > 0:
            return str(int(found[1]))
    return None


def export(path, today):
    book = load_workbook(path, read_only=True, data_only=False)
    result = {'schemaVersion': 1, 'year': YEAR, 'asOf': None}
    errors = []
    latest = None
    for mode, (name, limit, headers, extras) in SHEETS.items():
        if name not in book.sheetnames:
            errors.append(f'{name}: missing sheet')
            continue
        ws = book[name]
        header = tuple(c.value for c in next(ws.iter_rows(min_row=7,max_row=7,min_col=2,max_col=8)))
        if header != headers:
            errors.append(f'{name}: header changed; review before publishing')
            continue
        months = defaultdict(list)
        unsettled = set()
        seen = set()
        max_col = max(extras)
        for n, row in enumerate(ws.iter_rows(min_row=8,max_col=max_col,values_only=False), 8):
            date, group, venue, r, kind, cost, payout = [c.value for c in row[1:8]]
            supplemental = tuple(row[i-1].value for i in extras)
            if not any(present(x) for x in (date,group,venue,r,kind,cost,payout,*supplemental)):
                continue
            # The workbook aggregates only these original input ranges. Never silently ignore new rows.
            if n > limit:
                errors.append(f'{name} row {n}: exceeds workbook summary range; review')
                continue
            if isinstance(date, dt.datetime):
                date = date.date()
            valid = (isinstance(date,dt.date) and date.year == YEAR and group in ('JRA','地方','海外')
                     and label(venue) and race(r) is not None and label(kind) and integer(cost,1)
                     and (mode != 'actual' or kind in KINDS))
            if not valid:
                errors.append(f'{name} row {n}: invalid required input')
                continue
            key = (date, group, venue.strip(), race(r))
            if mode == 'verification':
                key += (kind.strip(),)
                dedup = key
            else:
                dedup = (*key,kind,cost,payout,*supplemental)
            # Duplicate actual rows are ambiguous; require review, never silently count twice.
            if dedup in seen:
                errors.append(f'{name} row {n}: possible duplicate')
                continue
            seen.add(dedup)
            if not present(payout):
                unsettled.add(key)
                continue
            if not integer(payout,0) or date > today:
                errors.append(f'{name} row {n}: invalid payout or future date')
                continue
            months[date.month].append((key,int(cost),int(payout)))
            latest = max(latest,date) if latest else date
        values = []
        for month in range(1,13):
            rows = months[month]
            if not rows:
                values.append(None)
                continue
            cost = sum(row[1] for row in rows)
            payout = sum(row[2] for row in rows)
            if max(cost,payout) > MAX_SAFE:
                errors.append(f'{name} month {month}: amount out of range')
            # Amounts follow the workbook's settled-row totals. A race with any pending actual
            # purchase is not a fully settled race. Verification is race × method, not a real bet.
            settled_keys = {row[0] for row in rows} - unsettled
            # Payout > 0 cannot establish a winning ticket: refunds may also be paid out.
            # There is no explicit confirmed-win column in the workbook. Do not invent hits.
            values.append({'cost':cost,'payout':payout,'races':len(settled_keys),'hits':None})
        if sum(v['cost'] for v in values if v) > MAX_SAFE or sum(v['payout'] for v in values if v) > MAX_SAFE:
            errors.append(f'{name}: annual amount out of range')
        result[mode] = values
    book.close()
    if errors:
        raise ValueError('\n'.join(errors[:25]) + (f'\n… {len(errors)-25} more' if len(errors)>25 else ''))
    if latest:
        result['asOf'] = latest.isoformat()
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook',type=Path)
    parser.add_argument('output',type=Path)
    args = parser.parse_args()
    try:
        result = export(args.workbook, dt.datetime.now(ZoneInfo('Asia/Tokyo')).date())
    except (ValueError, OSError, KeyError, TypeError) as error:
        print(f'Export blocked: {error}',file=sys.stderr)
        return 1
    # Never manufacture an update or alter the private workbook.
    args.output.write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print('Validated aggregate-only output. No source rows exported.')
    return 0


if __name__ == '__main__':
    sys.exit(main())

