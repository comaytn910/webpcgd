"""Read Excel display values, with a bounded in-memory cache only."""
import math
from datetime import date, datetime
from functools import lru_cache
from itertools import chain, islice
import unicodedata
import openpyxl
from openpyxl.utils import get_column_letter

def normalize(value):
    return ''.join(c for c in unicodedata.normalize('NFD', value.casefold().replace('đ', 'd')) if not unicodedata.combining(c))


def display(cell):
    value = cell.value
    if value is None:
        return ''
    if isinstance(value, str):
        return '' if value.strip().lower() in ('none', 'nan', '<na>') else value
    if isinstance(value, (date, datetime)):
        return value.strftime('%d/%m/%Y')
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if not math.isfinite(value):
            return ''
        if '%' in cell.number_format:
            literal_percent = '"%"' in cell.number_format or '\\%' in cell.number_format
            return f'{value if literal_percent else value * 100:.2f}%'
        return str(int(value)) if float(value).is_integer() else str(round(value, 6))
    return str(value)


@lru_cache(maxsize=2)
def read_table(path, mtime_ns, size, title, code):
    # File signature in the key invalidates cache when Excel is replaced.
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[title]
        iterator = ws.iter_rows()
        first = [tuple(display(c) for c in row) for row in islice(iterator, 12)]
        width = max((len(row) for row in first), default=0)
        header_idx = None
        if title not in ('TONG_HOP_THU', code):
            for i, row in enumerate(first):
                label = ' '.join(row).upper()
                if sum(bool(x.strip()) for x in row) >= 3 and any(k in label for k in ('STT', 'MÃ QUY TẮC', 'XÃ/PHƯỜNG', 'TÊN XÃ', 'ĐƠN VỊ')):
                    header_idx = i
                    break
        headers = tuple(v.strip() or get_column_letter(i + 1) for i, v in enumerate(first[header_idx])) if header_idx is not None else tuple(get_column_letter(i + 1) for i in range(width))
        start = first[header_idx + 1:] if header_idx is not None else first
        rows = tuple(row for row in chain(start, (tuple(display(c) for c in row) for row in iterator)) if any(v != '' for v in row))
        return headers, rows
    finally:
        wb.close()
