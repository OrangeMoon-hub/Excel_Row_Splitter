"""One read session per source and worksheet. No GUI or output operations."""
from bisect import bisect_left
from dataclasses import dataclass, replace
from hashlib import sha256
from pathlib import Path
from time import monotonic
import csv

import openpyxl
from excel_combiner import split_core as core
from excel_combiner.errors import InputError
from openpyxl.worksheet._reader import WorkSheetParser, FORMULA_TAG

PREVIEW_ROWS = 100
TEXT_OUTPUTS = {'.csv': ('utf-8-sig', 'excel'), '.txt': ('utf-16-le', 'excel-tab')}


@dataclass(frozen=True)
class Plan:
    source: Path
    sheet: str
    header: int
    start: int
    records: tuple
    fields: tuple
    digest: bytes
    csv_data: tuple = ()
    offset: int = 0

    def resume_at(self, row):
        if type(row) is not int or row < self.start:
            raise InputError(f'接力行不能早于明细起始行（第 {self.start} 行）。')
        offset = bisect_left(self.records, row)
        if offset == len(self.records):
            raise InputError(f'第 {row} 行起没有明细。最后一条在第 {self.records[-1]} 行。')
        return replace(self, offset=offset)

    @property
    def remaining(self):
        return len(self.records) - self.offset

    def batches(self, limit, output_format=None):
        if type(limit) is not int or limit < 1:
            raise InputError("每份明细条数应为正整数。")
        suffix = output_format or self.source.suffix.lower()
        if suffix != '.xlsx' and suffix not in TEXT_OUTPUTS:
            raise InputError("保存格式请选择 Excel、CSV 或 Unicode 文本。")
        starts = range(self.offset, len(self.records), limit)
        first = self.offset // limit + 1
        digits = max(2, len(str(first + len(starts) - 1)))
        for part, i in enumerate(starts, first):
            group = self.records[i:i + limit]
            yield f"{self.source.stem}_{part:0{digits}d}_{i + 1}-{i + len(group)}{suffix}", group


def fingerprint(path, cancelled=lambda: False):
    h = sha256()
    with open(path, 'rb') as f:
        for block in iter(lambda: f.read(1024 * 1024), b''):
            check_read(cancelled)
            h.update(block)
    return h.digest()


def csv_rows(path):
    for enc in ('utf-8-sig', 'gb18030'):
        try:
            with path.open('r', encoding=enc, newline='') as f:
                return tuple(tuple(row) for row in csv.reader(f, strict=True))
        except UnicodeDecodeError:
            continue
    raise InputError('无法识别 CSV 编码，请另存为 UTF-8。')


def check_read(cancelled):
    if cancelled():
        raise InputError('已取消读取。')


def visible_sheets(wb):
    if wb.security and (wb.security.lockStructure or wb.security.lockWindows):
        raise InputError("工作簿已保护，请在有权限的副本上解除保护后再试。")
    names = [s.title for s in wb.worksheets if s.sheet_state == 'visible']
    if not names:
        raise InputError('没有可用的可见工作表。')
    return names


def filesheets(path):
    path = Path(path)
    if path.suffix.lower() == '.csv':
        return ['CSV']
    if path.suffix.lower() != '.xlsx':
        raise InputError("请选择 .xlsx 或 .csv 文件。含宏工作簿不支持拆分。")
    wb = openpyxl.load_workbook(path, read_only=True, keep_links=False)
    try:
        return visible_sheets(wb)
    finally:
        wb.close()


class IndexParser(WorkSheetParser):
    """Use the pinned openpyxl parser. Only materialize requested rows.

    Other rows need a single nonblank value. Always process formula rows
    normally to maintain shared-formula state for later previews.
    """
    def parse_row(self, row):
        raw = row.get('r')
        number = int(raw) if raw and raw.isdecimal() else None
        if (number is None or number <= PREVIEW_ROWS or number in self.requested
                or next(row.iter(FORMULA_TAG), None) is not None):
            idx, cells = super().parse_row(row)
            values = self.ws._get_row(cells, values_only=True)
            return idx, values, core._has_data(values)
        self.row_counter = number
        self.col_counter = 0
        for element in row:
            value = self.parse_cell(element)['value']
            if core._has_data((value,)):
                return number, (), True
        return number, (), False


def excel_rows(ws, requested, cancelled):
    # Never rely on the optional worksheet dimension: it can truncate valid rows.
    ws.reset_dimensions()
    wb = ws.parent
    with ws._get_source() as src:
        parser = IndexParser(src, ws._shared_strings, epoch=wb.epoch,
                             date_formats=wb._date_formats, timedelta_formats=wb._timedelta_formats)
        parser.ws, parser.requested = ws, requested
        last = 0
        for number, row, present in parser.parse():
            check_read(cancelled)
            if number <= last or number > 1048576:
                raise InputError('工作表行号异常，请用 Excel 重新保存后再试。')
            last = number
            yield number, row, present


def ensure_unchanged(path, digest, cancelled):
    if fingerprint(path, cancelled) != digest:
        raise InputError("读取期间原文件发生变化，请重新选择。")


@dataclass(frozen=True)
class SourceIndex:
    source: Path
    sheet: str
    digest: bytes
    preview: tuple
    nonempty: tuple
    last: int
    csv_data: tuple = ()

    def lookup(self, numbers, cancelled=lambda: False):
        """Read through the furthest requested Excel row, never alter the index."""
        check_read(cancelled)
        result = {}
        missing = set()
        for n in numbers:
            if n > self.last:
                result[n] = ()
            elif self.csv_data:
                result[n] = self.csv_data[n-1]
            elif n <= len(self.preview):
                result[n] = self.preview[n-1]
            else:
                result[n] = ()
                missing.add(n)
        if missing:
            result.update(lookup_excel(self.source, self.sheet, self.digest, missing, cancelled))
        return result

    def plan(self, header, start, fields=None):
        if type(header) is not int or type(start) is not int or not 1 <= header < start <= 1048576:
            raise InputError('表头行须为正整数，明细起始行须在表头之后。')
        if fields is None:
            fields = self.lookup([header])[header]
        if not core._has_data(fields):
            raise InputError(f'第 {header} 行没有表头，请核对行号。')
        records = self.nonempty[bisect_left(self.nonempty, start):]
        if not records:
            raise InputError(f'从第 {start} 行起未找到明细，请核对工作表和行号。')
        return Plan(self.source, self.sheet, header, start, records, tuple(fields),
                    self.digest, self.csv_data)


def lookup_excel(path, sheet, digest, numbers, cancelled):
    ensure_unchanged(path, digest, cancelled)
    result = dict.fromkeys(numbers, ())
    wb = openpyxl.load_workbook(path, read_only=True, keep_links=False)
    try:
        check_read(cancelled)
        end = max(numbers)
        rows = excel_rows(wb[sheet], numbers, cancelled)
        try:
            for n, row, _ in rows:
                if n in result:
                    result[n] = row
                if n >= end:
                    break
        finally:
            rows.close()
    finally:
        wb.close()
    ensure_unchanged(path, digest, cancelled)
    return result


def scan_source(path, sheet=None, *, notify=lambda *_: None, cancelled=lambda: False):
    path = Path(path).absolute()
    if path.suffix.lower() not in ('.xlsx', '.csv'):
        raise InputError("请选择 .xlsx 或 .csv 文件。含宏工作簿不支持拆分。")
    check_read(cancelled)
    digest = fingerprint(path, cancelled)
    data = ()

    def collect(rows):
        prefix, found = [], []
        last = 0
        tick = monotonic()
        for n, row, present in rows:
            check_read(cancelled)
            if last < PREVIEW_ROWS:
                prefix.extend([()] * (min(n, PREVIEW_ROWS)-last))
                if n <= PREVIEW_ROWS:
                    prefix[-1] = row
                if n >= PREVIEW_ROWS:
                    notify('preview', tuple(prefix))
            last = n
            if present:
                found.append(n)
            if monotonic()-tick >= 0.25:
                notify('progress', n)
                tick = monotonic()
        if last < PREVIEW_ROWS:
            notify('preview', tuple(prefix))
        check_read(cancelled)
        notify('progress', last)
        return tuple(prefix), tuple(found), last

    if path.suffix.lower() == '.csv':
        if sheet not in (None, 'CSV'):
            raise InputError('未找到选中的工作表，请重新选文件。')
        sheet = 'CSV'
        notify('sheets', (['CSV'], sheet))
        for enc in ('utf-8-sig', 'gb18030'):
            rows = []
            def records(stream):
                for i, values in enumerate(csv.reader(stream, strict=True), 1):
                    row = tuple(values)
                    rows.append(row)
                    yield i, row, core._has_data(row)
            try:
                with path.open('r', encoding=enc, newline='') as stream:
                    preview, found, last = collect(records(stream))
                data = tuple(rows)
                break
            except UnicodeDecodeError:
                notify('encoding', None)
        else:
            raise InputError('无法识别 CSV 编码，请另存为 UTF-8。')
    else:
        wb = openpyxl.load_workbook(path, read_only=True, keep_links=False)
        try:
            check_read(cancelled)
            names = visible_sheets(wb)
            if sheet is None:
                sheet = names[0]
            if sheet not in names:
                raise InputError('未找到选中的工作表，请重新选文件。')
            notify('sheets', (names, sheet))
            notify('identity', digest)
            preview, found, last = collect(excel_rows(wb[sheet], (), cancelled))
        finally:
            wb.close()
        check_read(cancelled)
        notify('checks', None)
        core.validate_split_source(path, cancelled=cancelled)
    check_read(cancelled)
    notify('fingerprint', None)
    ensure_unchanged(path, digest, cancelled)
    return SourceIndex(path, sheet, digest, preview, found, last, data)


def inspect_source(path, sheet, header, start):
    return scan_source(path, sheet).plan(header, start)
