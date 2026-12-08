"""Restore missing Maybank USD board history from dated, saved reports.

The input report is never modified. Only rates that have an unambiguous
bank/tenor/amount/date identity in a supplied prior report are restored.
"""
import argparse
from collections import defaultdict
from decimal import Decimal
from pathlib import Path

from market_rates.amount_rows import maybank_usd_board_tier
from market_rates.report_format import parse_date, row_contexts
from market_rates.report_xml import Book


def dated_rates(sheet):
    contexts, headers, _ = row_contexts(sheet, 2)
    found = defaultdict(list)
    for row, (currency, tenor, bank) in contexts.items():
        if currency != 'USD' or bank != 'Maybank':
            continue
        amount = maybank_usd_board_tier(sheet.value(row, 3))
        if amount is None:
            continue
        header = next((h for h in reversed(headers) if h < row), None)
        if header is None:
            continue
        for col in range(4, sheet.maxcol + 1):
            day = parse_date(sheet.value(header, col))
            if day is None:
                continue
            value = sheet.value(row, col)
            if isinstance(value, Decimal) and 0 < value < 1:
                found[day, tenor, amount].append((row, col, value))
    return found


def restore(target_path, sources, output_path):
    target = Book(target_path)
    sheet = target.sheets['USD挂牌']
    current = dated_rates(sheet)
    # A report from an earlier run may have retained a date that is no longer
    # available in its own current column. Compare every dated column.
    history = defaultdict(list)
    for source_path in sources:
        source = Book(source_path)
        for key, cells in dated_rates(source.sheets['USD挂牌']).items():
            for _, _, value in cells:
                history[key].append((source_path, value))
    conflicts = {key: values for key, values in history.items()
                 if any(abs(value - values[0][1]) > Decimal('0.000000001')
                        for _, value in values[1:])}
    if conflicts:
        raise ValueError(f'Conflicting saved Maybank rates: {conflicts}')

    contexts, headers, _ = row_contexts(sheet, 2)
    restored = []
    unavailable = []
    for row, (currency, tenor, bank) in contexts.items():
        if currency != 'USD' or bank != 'Maybank':
            continue
        amount = maybank_usd_board_tier(sheet.value(row, 3))
        if amount is None:
            continue
        header = next((h for h in reversed(headers) if h < row), None)
        if header is None:
            continue
        for col in range(5, sheet.maxcol + 1):
            day = parse_date(sheet.value(header, col))
            if day is None:
                continue
            key = day, tenor, amount
            existing = sheet.value(row, col)
            if isinstance(existing, Decimal):
                continue
            matches = current.get(key, [])
            if matches:
                raise ValueError(f'Duplicate target Maybank tier: {key}')
            values = history.get(key, [])
            if not values:
                unavailable.append((row, col, day.isoformat(), tenor, str(amount)))
                continue
            sheet.put(row, col, values[0][1])
            restored.append((row, col, day.isoformat(), tenor, str(amount),
                             str(values[0][1]), str(values[0][0])))
    if not restored:
        raise ValueError('No Maybank history could be restored from the supplied reports')
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    target.save(output_path)
    return {'output': str(output_path), 'restored': restored, 'unavailable': unavailable}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('target', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('sources', type=Path, nargs='+')
    args = parser.parse_args()
    result = restore(args.target, args.sources, args.output)
    print(f"Restored {len(result['restored'])} rates; "
          f"unavailable {len(result['unavailable'])}; output {result['output']}")
