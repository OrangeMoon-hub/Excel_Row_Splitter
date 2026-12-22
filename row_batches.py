"""按明细条数分批。只读取原文件，全部结果复核成功后一次性交付。"""
from dataclasses import dataclass, replace
from datetime import datetime, time
from hashlib import sha256
from pathlib import Path
import csv
import os
import shutil
import tempfile

import openpyxl
from excel_combiner import split_core as core
from excel_combiner.errors import InputError, ProcessingError

VERSION = "1.0.3"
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

    def batches(self, limit, output_format=None):
        if type(limit) is not int or limit < 1:
            raise InputError("每份明细条数应为正整数。")
        suffix = output_format or self.source.suffix.lower()
        if suffix != '.xlsx' and suffix not in TEXT_OUTPUTS:
            raise InputError("保存格式请选择 Excel、CSV 或 Unicode 文本。")
        starts = range(0, len(self.records), limit)
        digits = max(2, len(str(len(starts))))
        for part, i in enumerate(starts, 1):
            group = self.records[i:i + limit]
            yield f"{self.source.stem}_{part:0{digits}d}_{i + 1}-{i + len(group)}{suffix}", group


def fingerprint(path):
    h = sha256()
    with open(path, 'rb') as f:
        for block in iter(lambda: f.read(1024 * 1024), b''):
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


def filesheets(path):
    path = Path(path)
    if path.suffix.lower() not in ('.xlsx', '.csv'):
        raise InputError("请选择 .xlsx 或 .csv 文件。含宏工作簿不支持拆分。")
    if path.suffix.lower() == '.csv':
        return ['CSV']
    wb = openpyxl.load_workbook(path, read_only=True, keep_links=False)
    try:
        if wb.security and (wb.security.lockStructure or wb.security.lockWindows):
            raise InputError("工作簿已保护，请在有权限的副本上解除保护后再试。")
        names = [s.title for s in wb.worksheets if s.sheet_state == 'visible']
        if not names:
            raise InputError('没有可用的可见工作表。')
        return names
    finally:
        wb.close()


def inspect_source(path, sheet, header, start):
    path = Path(path).absolute()
    if type(header) is not int or type(start) is not int or not 1 <= header < start <= 1048576:
        raise InputError('表头行须为正整数，明细起始行须在表头行之后。')
    digest = fingerprint(path)
    if sheet not in filesheets(path):
        raise InputError("未找到选中的工作表，请重新选文件。")
    data = ()
    if path.suffix.lower() == '.csv':
        data = csv_rows(path)
        fields = data[header - 1] if header <= len(data) else ()
        records = tuple(i for i, row in enumerate(data, 1) if i >= start and core._has_data(row))
    else:
        core.validate_split_source(path)
        wb = openpyxl.load_workbook(path, read_only=True, keep_links=False)
        try:
            ws = wb[sheet]
            ws.reset_dimensions()
            fields = ()
            found = []
            for i, row in enumerate(ws.iter_rows(min_row=1, min_col=1, values_only=True), 1):
                if i == header:
                    fields = row
                if i >= start and core._has_data(row):
                    found.append(i)
            records = tuple(found)
        finally:
            wb.close()
    if not core._has_data(fields):
        raise InputError(f'第 {header} 行没有表头，请核对行号。')
    if not records:
        raise InputError(f'从第 {start} 行起未找到明细，请核对工作表和行号。')
    if fingerprint(path) != digest:
        raise InputError("读取期间原文件发生变化，请重新选择。")
    return Plan(path, sheet, header, start, records, tuple(fields), digest, data)


def same(a, b):
    if isinstance(a, (int, float)) and not isinstance(a, bool):
        return not isinstance(b, bool) and isinstance(b, (int, float)) and a == b
    return type(a) is type(b) and a == b


def verify(path, sheet, expected):
    core._validate_output_workbook(path)
    result = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        if result.sheetnames != [sheet]:
            raise ProcessingError('输出工作表与选择不符。')
        ws = result[sheet]
        ws.reset_dimensions()
        for r, row in enumerate(ws.iter_rows(min_row=1, min_col=1), 1):
            for c, cell in enumerate(row, 1):
                val = cell.value
                if val in ('', None):
                    continue
                want = expected.pop((r, c), None)
                if not want or not same(want[0], val) or cell.data_type != want[1]:
                    raise ProcessingError(f'{path.name} 的 {cell.coordinate} 内容或类型核对失败。')
        if expected:
            r, c = next(iter(expected))
            raise ProcessingError(f'{path.name} 第 {r} 行第 {c} 列数据缺失。')
    finally:
        result.close()


def check_sheet(wb, ws, plan):
    if ws.protection.sheet or wb.security and wb.security.lockStructure:
        raise InputError('当前工作表或工作簿已保护，请使用有权限的未保护副本。')
    if wb._external_links or ws._pivots:
        raise InputError('文件包含外部工作簿链接或数据透视表，暂不支持安全拆分。')
    selected = set(plan.records)
    for area in ws.merged_cells.ranges:
        if area.max_row >= plan.start and area.min_row != area.max_row:
            raise InputError(f'{area} 跨行合并，可能把一条记录切成两份。请先取消该合并并补全明细。')
    for (r, c), cell in ws._cells.items():
        if r >= plan.start and r not in selected and (cell.comment or cell.hyperlink):
            raise InputError(f'空行 {cell.coordinate} 含批注或链接，无法判断归属，请先整理该行。')
        if cell.hyperlink and (cell.hyperlink.location or (cell.hyperlink.target or '').startswith('#')):
            raise InputError(f'{cell.coordinate} 有内部跳转，无法确认拆分后的目标，请先移除该链接。')


def csv_text(value):
    if value is None:
        return ''
    if isinstance(value, bool):
        return 'TRUE' if value else 'FALSE'
    if isinstance(value, datetime):
        return value.date().isoformat() if value.time() == time() else value.isoformat(' ')
    return str(value)


def excel_values(source, plan):
    """Use the selected sheet's saved values, before any row relocation."""
    wb = core.load_split_workbook(source, {plan.sheet})
    try:
        ws = wb[plan.sheet]
        check_sheet(wb, ws, plan)
        formulas = {cell.coordinate for cell in ws._cells.values() if cell.data_type == 'f'}
        width = max(c for (_, c), cell in ws._cells.items() if cell.value not in (None, ''))
    finally:
        wb.close()
    del ws, wb
    wb = openpyxl.load_workbook(source, read_only=True, data_only=True, keep_links=False)
    try:
        ws = wb[plan.sheet]
        ws.reset_dimensions()
        data = []
        empty_text = None
        for row in ws.iter_rows(min_row=1, min_col=1, max_col=width, max_row=plan.records[-1]):
            values = []
            for cell in row:
                pos = getattr(cell, 'coordinate', None)
                if pos in formulas and cell.value is None:
                    if empty_text is None:
                        empty_text = core._empty_text_cache_coordinates(wb, ws)
                    if pos not in empty_text:
                        raise InputError(f'{pos} 的公式没有保存计算结果。请用 Excel 重算并保存原表后重新选择。')
                values.append(csv_text(cell.value))
            data.append(tuple(values))
        return tuple(data)
    finally:
        wb.close()


def write_text_chunk(target, expected):
    encoding, dialect = TEXT_OUTPUTS[target.suffix]
    with target.open('x', newline='', encoding=encoding) as f:
        if encoding == 'utf-16-le':
            f.write('\ufeff')
        csv.writer(f, dialect=dialect).writerows(expected)
    # Decode the actual file, including quoted tabs/newlines, without a fallback encoding.
    with target.open('r', newline='', encoding=encoding) as f:
        if encoding == 'utf-16-le' and f.read(1) != '\ufeff':
            raise ProcessingError(f'{target.name} 缺少 Unicode 编码标记。')
        actual = tuple(tuple(row) for row in csv.reader(f, dialect=dialect, strict=True))
    if actual != tuple(expected):
        raise ProcessingError(f'{target.name} 内容核对失败，未交付本批结果。')


def write_chunk(source, plan, target, rows):
    if plan.csv_data:
        expected = list(plan.csv_data[:plan.start-1]) + [plan.csv_data[i-1] for i in rows]
        if target.suffix == '.xlsx':
            if len(expected) > 1048576 or any(len(row) > 16384 for row in expected):
                raise InputError('超出 Excel 行列上限，请减小每份条数或保存为 CSV。')
            core.write_xlsx(target, {plan.sheet: expected}, literal_text=True)
            verify(target, plan.sheet, {(r, c): (value, 's')
                                        for r, row in enumerate(expected, 1)
                                        for c, value in enumerate(row, 1) if value})
            return
        write_text_chunk(target, expected)
        return
    wb = core.load_split_workbook(source, {plan.sheet})
    try:
        ws = wb[plan.sheet]
        check_sheet(wb, ws, plan)
        for other in list(wb.worksheets):
            if other is not ws:
                wb.remove(other)
        wb.active = 0
        ws.sheet_view.tabSelected = True
        preview = core.SplitSheetPreview(plan.header, plan.start, plan.fields, None, rows[0], None)
        mapping = core._SplitRows(preview, rows)
        # Capture raw values before relocation. Compare coordinates and types after reopening.
        expected = {(mapping[r], c): (cell.value, cell.data_type)
                    for (r, c), cell in ws._cells.items()
                    if r in mapping and cell.value not in (None, '')}
        core._filter_worksheet(ws, preview, rows, plan.sheet, keep_split_column=True)
        for key, (value, kind) in expected.items():
            if kind == 'f':
                moved = ws._cells[key]
                if moved.data_type != 'f':
                    raise ProcessingError(f'{moved.coordinate} 公式未保留。')
                expected[key] = (moved.value, 'f')
        if wb.calculation is None:
            wb.calculation = core.CalcProperties()
        wb.calculation.calcMode = 'auto'
        wb.calculation.fullCalcOnLoad = wb.calculation.forceFullCalc = True
        wb.save(target)
    finally:
        wb.close()
    verify(target, plan.sheet, expected)


def split(plan, limit, progress=lambda *args: None, cancelled=lambda: False, output_format=None):
    if type(limit) is not int or limit <= 0:
        raise InputError('每份条数必须是正整数。')
    path = plan.source
    total = (len(plan.records) - 1) // limit + 1
    with tempfile.TemporaryDirectory(prefix='.分批-', dir=path.parent) as stage:
        stage = Path(stage)
        source = stage / ('input' + path.suffix.lower())
        with path.open('rb') as src, source.open('xb') as dest:
            shutil.copyfileobj(src, dest)
        if fingerprint(source) != plan.digest:
            raise InputError('原文件已更新，请重新选择后再拆分。')
        work = stage / 'parts'
        work.mkdir()
        if output_format in TEXT_OUTPUTS and not plan.csv_data:
            plan = replace(plan, csv_data=excel_values(source, plan))
        for index, (name, rows) in enumerate(plan.batches(limit, output_format), 1):
            if cancelled():
                raise InputError('已取消，未生成结果。')
            progress(index, total, name)
            try:
                write_chunk(source, plan, work / name, rows)
            except InputError as exc:
                message = str(exc)
                if '跨 Sheet 公式依赖' in message:
                    message = message.split('，请将该 Sheet')[0] + '。本工具只输出选中表，请先在副本中将跨表公式粘贴为值。'
                raise InputError(f'{name} 不能安全拆分。\n{message}') from exc
        if cancelled():
            raise InputError('已取消，未生成结果。')
        if fingerprint(path) != plan.digest:
            raise InputError('拆分期间原文件发生变化，请重新选择。')
        stem = path.stem + '_按行拆分'
        i = 1
        while True:
            dest = path.with_name(stem if i == 1 else f'{stem}_{i}')
            if not os.path.lexists(dest):
                try:
                    work.rename(dest)
                    return dest
                except FileExistsError:
                    pass
            i += 1
