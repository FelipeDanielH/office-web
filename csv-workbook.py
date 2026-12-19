"""Bridge a local CSV with a single-sheet Excel workbook."""
import csv
import re
import shutil
import sys
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell

LIMIT = 50 * 1024 * 1024
csv.field_size_limit(LIMIT)


def profile(file):
    with open(file, 'rb') as stream:
        prefix = stream.read(3)
    encoding = 'utf-16' if prefix[:2] in (b'\xff\xfe', b'\xfe\xff') else 'utf-8-sig' if prefix == b'\xef\xbb\xbf' else 'utf-8'
    try:
        with open(file, encoding=encoding, newline='') as stream:
            sample = stream.read(65536)
    except UnicodeDecodeError:
        if encoding != 'utf-8':
            raise
        encoding = 'cp1252'
        with open(file, encoding=encoding, newline='') as stream:
            sample = stream.read(65536)
    if '\0' in sample:
        raise ValueError('El CSV contiene datos binarios.')
    try:
        delimiter = csv.Sniffer().sniff(sample, delimiters=',;\t').delimiter
    except csv.Error:
        delimiter = ','
    newline = '\r\n' if '\r\n' in sample else '\n' if '\n' in sample else '\r' if '\r' in sample else '\r\n'
    return encoding, delimiter, newline


def cell_value(text):
    # Only infer numbers that can be represented without dropping leading zeros
    # or Excel's 15-digit precision limit. All other CSV values stay literal.
    if re.fullmatch(r'-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?', text) and len(text.replace('-', '').replace('.', '')) <= 15:
        return float(text) if '.' in text else int(text)
    return text


def encode(source, target):
    encoding, delimiter, _ = profile(source)
    book = Workbook(write_only=True)
    sheet = book.create_sheet('CSV')
    with open(source, encoding=encoding, newline='') as stream:
        for index, row in enumerate(csv.reader(stream, delimiter=delimiter, strict=True), 1):
            if index > 1048576 or len(row) > 16384:
                raise ValueError('El CSV excede las dimensiones de Excel.')
            cells = []
            for text in row:
                if len(text) > 32767:
                    raise ValueError('Una celda del CSV supera el límite de Excel.')
                value = cell_value(text)
                cell = WriteOnlyCell(sheet, value=value)
                if isinstance(value, str):
                    cell.data_type = 's'
                cells.append(cell)
            sheet.append(cells)
    book.save(target)


def render(value, original):
    if original is not None and (value is None and original == '' or type(value) is not bool and value == cell_value(original)):
        return original
    if isinstance(value, str) and original is not None and value == original.replace('\r\n', '\n').replace('\r', '\n'):
        return original
    if value is None:
        return ''
    if isinstance(value, bool):
        return 'TRUE' if value else 'FALSE'
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    return str(value)


def decode(workbook, original, target):
    encoding, delimiter, newline = profile(original)
    with open(workbook, 'rb') as stream, open(workbook, 'rb') as raw_stream:
        book = load_workbook(stream, read_only=True, data_only=True)
        raw = load_workbook(raw_stream, read_only=True, data_only=False)
        try:
            if len(book.sheetnames) != 1 or len(book.worksheets) != 1:
                raise ValueError('El CSV admite una sola hoja; la versión de OneDrive se conserva.')
            sheet, raw_sheet = book.active, raw.active
            sheet.reset_dimensions()
            raw_sheet.reset_dimensions()
            unchanged = True
            with open(original, encoding=encoding, newline='') as old, open(target, 'w', encoding=encoding, newline='') as out:
                reader = csv.reader(old, delimiter=delimiter, strict=True)
                writer = csv.writer(out, delimiter=delimiter, lineterminator=newline)
                quote_all = csv.writer(out, delimiter=delimiter, lineterminator=newline, quoting=csv.QUOTE_ALL)
                for index, (values, raw_row) in enumerate(zip(sheet.iter_rows(values_only=True), raw_sheet.iter_rows()), 1):
                    previous = next(reader, [])
                    row = []
                    for column, value in enumerate(values):
                        if value is None and raw_row[column].data_type == 'f':
                            raise ValueError('Excel todavía no ha guardado el resultado de una fórmula.')
                        row.append(render(value, previous[column] if column < len(previous) else None))
                    while len(row) > len(previous) and row[-1] == '':
                        row.pop()
                    if len(row) < len(previous):
                        row.extend([''] * (len(previous) - len(row)))
                    if row != previous:
                        unchanged = False
                    # Quote fields containing either line-break even with a one-character newline.
                    needs_quotes = any('\r' in cell or '\n' in cell for cell in row)
                    (quote_all if needs_quotes else writer).writerow(row)
                    if index % 1024 == 0 and out.tell() > LIMIT:
                        raise ValueError('El CSV supera los 50 MB.')
                for row in reader:
                    if any(row):
                        unchanged = False
            if unchanged:
                shutil.copyfile(original, target)
        finally:
            raw.close()
            book.close()


try:
    action = sys.argv[1]
    if action == 'encode':
        encode(*sys.argv[2:])
    elif action == 'decode':
        decode(*sys.argv[2:])
    else:
        raise ValueError('Operación CSV no válida.')
    if Path(sys.argv[-1]).stat().st_size > LIMIT:
        raise ValueError('El archivo supera los 50 MB.')
except Exception as error:
    print(str(error).splitlines()[0], file=sys.stderr)
    sys.exit(1)
