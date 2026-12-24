"""按明细条数分批。每份核对后独立交付，交付后不再访问。"""
from dataclasses import dataclass, replace
from datetime import datetime, time
from pathlib import Path
from time import monotonic, sleep
import csv
import errno
import os
import shutil
import tempfile

import openpyxl
from excel_combiner import split_core as core
from excel_combiner.errors import InputError, ProcessingError

from source_reader import (Plan, csv_rows, filesheets, fingerprint, inspect_source,
                           scan_source, PREVIEW_ROWS, TEXT_OUTPUTS)

VERSION = "1.0.6"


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
        missing = set(expected)
        for r, row in enumerate(ws.iter_rows(min_row=1, min_col=1), 1):
            for c, cell in enumerate(row, 1):
                val = cell.value
                if val in ('', None):
                    continue
                want = expected.get((r, c))
                if not want or not same(want[0], val) or cell.data_type != want[1]:
                    raise ProcessingError(f'{path.name} 的 {cell.coordinate} 内容或类型核对失败。')
                missing.discard((r, c))
        if missing:
            r, c = min(missing)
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
                        # Only interrupt the batch that actually needs this value.
                        values.append(InputError(f'{pos} 的公式没有保存计算结果。请用 Excel 重算并保存底表。'))
                        continue
                values.append(csv_text(cell.value))
            data.append(tuple(values))
        return tuple(data)
    finally:
        wb.close()


def verify_text(target, expected):
    encoding, dialect = TEXT_OUTPUTS[target.suffix]
    # Decode the actual file, including quoted tabs/newlines, without a fallback encoding.
    with target.open('r', newline='', encoding=encoding) as f:
        if encoding == 'utf-16-le' and f.read(1) != '\ufeff':
            raise ProcessingError(f'{target.name} 缺少 Unicode 编码标记。')
        actual = tuple(tuple(row) for row in csv.reader(f, dialect=dialect, strict=True))
    if actual != tuple(expected):
        raise ProcessingError(f'{target.name} 内容核对失败，未交付此份。')


def write_chunk(source, plan, target, rows):
    if plan.csv_data:
        expected = list(plan.csv_data[:plan.start-1]) + [plan.csv_data[i-1] for i in rows]
        if plan.source.suffix.lower() == '.xlsx':
            for row in expected:
                for field in row:
                    if isinstance(field, InputError):
                        raise field
        if target.suffix == '.xlsx':
            if len(expected) > 1048576 or any(len(row) > 16384 for row in expected):
                raise InputError('超出 Excel 行列上限，请减小每份条数或保存为 CSV。')
            core.write_xlsx(target, {plan.sheet: expected}, literal_text=True)
            return {(r, c): (value, 's') for r, row in enumerate(expected, 1)
                    for c, value in enumerate(row, 1) if value}
        encoding, dialect = TEXT_OUTPUTS[target.suffix]
        with target.open('x', newline='', encoding=encoding) as f:
            if encoding == 'utf-16-le':
                f.write('\ufeff')
            csv.writer(f, dialect=dialect).writerows(expected)
        return expected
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
    return expected


@dataclass
class Delivery:
    """Per-run receipt. Only a successful rename counts as delivery."""
    folder: Path | None = None
    count: int = 0
    parts: int = 0
    next_row: int | None = None
    cleanup_warning: str = ''


def check_cancelled(cancelled):
    if cancelled():
        raise InputError('已取消拆分。')


def retry_io(fn, cancelled, notify, step):
    """Retry only sharing/lock errors on our own recently written files."""
    delay = 0.1
    deadline = monotonic() + 10
    while True:
        check_cancelled(cancelled)
        try:
            return fn()
        except OSError as exc:
            code = getattr(exc, 'winerror', None)
            # A Windows sharing violation can also surface as plain errno 13.
            if code not in (5, 32, 33) and not (code is None and exc.errno == errno.EACCES):
                raise
            left = deadline - monotonic()
            if left <= 0:
                raise
            notify('retry', step)
            until = monotonic() + min(left, delay)
            while (wait := until - monotonic()) > 0:
                sleep(min(wait, 0.1))
                check_cancelled(cancelled)
            delay = min(1, delay * 2)


def new_folder(path):
    base = path.stem + '_按行拆分'
    i = 1
    while True:
        folder = path.with_name(base if i == 1 else f'{base}_{i}')
        try:
            folder.mkdir()
            return folder
        except FileExistsError:
            i += 1


def publish(source, target):
    # Windows rename is same-volume, atomic and refuses an existing destination.
    if os.path.lexists(target):
        raise FileExistsError(f'结果目录已有同名文件，未覆盖 {target.name}。')
    source.rename(target)


def split(plan, limit, progress=lambda *args: None, cancelled=lambda: False,
          output_format=None, *, delivery=None, notify=lambda *args: None, relay_folder=None):
    if type(limit) is not int or limit <= 0:
        raise InputError('每份条数必须是正整数。')
    path = plan.source
    total = (plan.remaining - 1) // limit + 1
    receipt = delivery if delivery is not None else Delivery()
    if receipt.next_row is not None or receipt.folder is not None:
        raise ValueError('每次任务需使用独立的交付记录。')
    receipt.next_row = plan.records[plan.offset]
    check_cancelled(cancelled)
    if relay_folder is not None:
        relay_folder = Path(relay_folder)
        if not relay_folder.is_dir():
            raise InputError('找不到接力文件夹，请重新选择原结果文件夹。')
    stage = Path(tempfile.mkdtemp(prefix='.分批-', dir=path.parent))
    work = stage
    try:
        source = stage / ('input' + path.suffix.lower())
        with path.open('rb') as src, source.open('xb') as dest:
            shutil.copyfileobj(src, dest)
        if fingerprint(source) != plan.digest:
            raise InputError('原文件已更新，请重新选择后再拆分。')
        receipt.folder = new_folder(path) if relay_folder is None else relay_folder
        # Keep the input copy beside the source. Publish by rename even across drives.
        if relay_folder is not None and stage.stat().st_dev != relay_folder.stat().st_dev:
            work = Path(tempfile.mkdtemp(prefix='.分批-', dir=relay_folder))
        notify('folder', receipt.folder)
        if output_format in TEXT_OUTPUTS and not plan.csv_data:
            notify('values', None)
            plan = replace(plan, csv_data=excel_values(source, plan))
        for index, (name, rows) in enumerate(plan.batches(limit, output_format), 1):
            check_cancelled(cancelled)
            progress(index, total, name)
            check_cancelled(cancelled)
            temp = work / ('正在写入_' + name)
            try:
                expected = write_chunk(source, plan, temp, rows)
            except InputError as exc:
                message = str(exc)
                if '跨 Sheet 公式依赖' in message:
                    message = message.split('，请将该 Sheet')[0] + '。本工具只输出选中表，请先在副本中将跨表公式粘贴为值。'
                raise InputError(f'{name} 不能安全拆分。\n{message}') from exc

            def validate():
                before = fingerprint(temp)
                if temp.suffix == '.xlsx':
                    verify(temp, plan.sheet, expected)
                else:
                    verify_text(temp, expected)
                return before

            notify('verify', (index, total, name))
            verified = retry_io(validate, cancelled, notify, '读取核对')
            del expected

            def deliver():
                if fingerprint(path) != plan.digest:
                    raise InputError('拆分期间原文件发生变化。已交付文件来自原版本，请核对后再接力。')
                if fingerprint(temp) != verified:
                    raise ProcessingError(f'{name} 核对后发生变化，未交付此份。')
                check_cancelled(cancelled)
                publish(temp, receipt.folder / name)

            retry_io(deliver, cancelled, notify, '交付文件')
            receipt.count += len(rows)
            receipt.parts += 1
            pos = plan.offset + receipt.count
            receipt.next_row = plan.records[pos] if pos < len(plan.records) else None
        return receipt.folder
    finally:
        # Never roll back published files or mask the original error during cleanup.
        for directory in {work, stage}:
            try:
                shutil.rmtree(directory)
            except OSError:
                receipt.cleanup_warning += f'临时目录未清理，可能含数据，请关闭占用后清理 {directory}。'
        if relay_folder is None and receipt.folder is not None and not receipt.parts:
            try:
                receipt.folder.rmdir()
            except OSError:
                pass
