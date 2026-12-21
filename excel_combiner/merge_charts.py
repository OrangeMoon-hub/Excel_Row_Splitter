"""Preserve chart backgrounds and manage linked data in merge and split outputs."""

from copy import deepcopy

from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
from openpyxl.packaging.relationship import get_dependents, get_rels_path
from openpyxl.reader.excel import ExcelReader
from openpyxl.worksheet._reader import WorkSheetParser
from openpyxl.xml.constants import CHART_NS, DRAWING_NS, REL_NS
from openpyxl.xml.functions import fromstring

from .errors import InputError
from .merge_forms import close_template, read_buttons


_C = '{%s}' % CHART_NS
_A = '{%s}' % DRAWING_NS
_FILLS = {_A + tag for tag in ('noFill', 'solidFill', 'gradFill', 'pattFill', 'blipFill', 'grpFill')}


class _ChartStyle(GraphicalProperties):
    """Round-tripping through ColorChoice loses RGB alpha and can add a border."""

    def __init__(self, node):
        self.node = deepcopy(node)

    def to_tree(self, tagname=None, idx=None, namespace=None):
        return deepcopy(self.node)


def _style(node, area):
    if node is None:
        return None
    # Only immediate children select the fill. Extension history and line colours
    # can contain their own solidFill even when the background is transparent.
    fills = [child.tag for child in node if child.tag in _FILLS]
    if len(fills) > 1 or any(tag not in (_A + 'noFill', _A + 'solidFill') for tag in fills):
        raise ValueError('%s有多种或不支持的填充' % area)
    if any(key.startswith('{%s}' % REL_NS) for child in node.iter() for key in child.attrib):
        raise ValueError('%s样式包含关联资源' % area)
    return _ChartStyle(node)


def _sheet_charts(archive, sheet_path):
    rels_path = get_rels_path(sheet_path)
    if rels_path not in archive.NameToInfo:
        return
    sheet_rels = get_dependents(archive, rels_path)
    for drawing in sheet_rels.find(SpreadsheetDrawing._rel_type):
        if drawing.TargetMode == 'External':
            raise ValueError('绘图部件在文件外')
        tree = fromstring(archive.read(drawing.target))
        chart_nodes = tree.findall('.//' + _C + 'chart')
        if not chart_nodes:
            continue
        # Use the reader's anchor ordering (absolute / one-cell / two-cell),
        # independent of filenames, chart titles and XML relationship order.
        refs = SpreadsheetDrawing.from_tree(tree)._chart_rels
        deps = get_dependents(archive, get_rels_path(drawing.target))
        if len(refs) != len(chart_nodes) or len(deps.to_dict()) != len(deps):
            raise ValueError('图表锚点或关系无法唯一对应')
        for ref in refs:
            part = deps.get(ref.id)
            if part.Type != REL_NS + '/chart' or part.TargetMode == 'External':
                raise ValueError('图表关系未指向工作簿内的图表')
            yield ref.anchor, fromstring(archive.read(part.target))


def _chart_error(name, reason):
    return InputError('Sheet「%s」无法安全保留图表背景，%s。'
                      '请在文件副本中修复图表或改用无填充、纯色填充后重试。' % (name, reason))


def _chart_sources(chart):
    yield getattr(chart.title, 'tx', None)
    # The first component owns the title. Components can share both axes.
    for component in chart._charts:
        for axis in component._axes.values():
            yield getattr(axis.title, 'tx', None)
            units = getattr(axis, 'dispUnits', None)
            yield getattr(getattr(units, 'dispUnitsLbl', None), 'tx', None)
        for series in component.series:
            yield from (series.tx, series.cat, series.val, series.xVal, series.yVal, series.bubbleSize)
            if series.errBars:
                yield from (series.errBars.plus, series.errBars.minus)
            if series.trendline:
                yield getattr(series.trendline.trendlineLbl, 'tx', None)


def refresh_chart_references(chart, sheet_name, translate=None):
    """Discard cached points only on references. Literal series are actual data."""
    seen = set()
    for source in _chart_sources(chart):
        for kind in ('num', 'str', 'multiLvlStr'):
            ref = getattr(source, kind + 'Ref', None)
            if ref is None or id(ref) in seen:
                continue
            seen.add(id(ref))
            if not ref.f:
                raise InputError('Sheet「%s」的图表缺少数据引用，请在文件副本中修复图表后重试。'
                                 % sheet_name)
            if translate is not None:
                ref.f = translate(ref.f)
            setattr(ref, kind + 'Cache', None)


def _restore_empty_link_cells(sheet, archive, path, strings):
    """Undo only text synthesized by openpyxl while attaching a hyperlink."""
    candidates = {(c.row, c.column): c for c in sheet._cells.values()
                  if c.hyperlink and c.value in (c.hyperlink.target, c.hyperlink.location)}
    if not candidates:
        return
    # Parse before hyperlink binding, using the actual worksheet relationship.
    # An explicit string identical to the target is legitimate stored data.
    with archive.open(path) as stream:
        for _, cells in WorkSheetParser(stream, strings).parse():
            for cell in cells:
                if cell['value'] not in (None, ''):
                    candidates.pop((cell['row'], cell['column']), None)
            if not candidates:
                return
    for cell in candidates.values():
        # None omits a styleless cell from the writer, losing the relationship.
        cell.value = ''


class _TemplateReader(ExcelReader):
    def __init__(self, path, keep_vba, check_references, split_chart_sheets=None):
        super().__init__(path, keep_vba=keep_vba)
        self.check_references = check_references
        self.chart_references = []
        self.split_chart_sheets = split_chart_sheets

    def read_worksheets(self):
        if self.split_chart_sheets is None:
            self.wb._form_buttons = read_buttons(self.archive, self.parser, self.keep_vba)
        # Check relationships before the normal reader can skip a chart or fail
        # with a bare relationship ID. Only this workbook receives the styles.
        styles = {}
        paths = {}
        for sheet, relation in self.parser.find_sheets():
            if self.split_chart_sheets is not None:
                if relation.Type == REL_NS + '/chartsheet':
                    raise InputError('Sheet「%s」是独立图表页，拆分后可能显示其他组的数据。'
                                     '请另存副本，移除独立图表页后再拆分。' % sheet.name)
                if sheet.name not in self.split_chart_sheets:
                    continue
            embedded = relation.Type == REL_NS + '/worksheet'
            if embedded:
                paths[sheet.name] = relation.target
            if not embedded and not (self.check_references and relation.Type == REL_NS + '/chartsheet'):
                continue
            try:
                for anchor, root in _sheet_charts(self.archive, relation.target):
                    if self.check_references:
                        self.chart_references.extend((sheet.name, f.text or '') for f in root.iter(_C + 'f'))
                    if embedded:
                        outer = _style(root.find(_C + 'spPr'), '图表区')
                        inner = _style(root.find(_C + 'chart/' + _C + 'plotArea/' + _C + 'spPr'), '绘图区')
                        styles.setdefault(sheet.name, []).append((anchor, outer, inner))
            except (KeyError, TypeError, ValueError, AttributeError) as exc:
                if not embedded:
                    # A chartsheet's style is outside this fix. A missing range
                    # matters only if a target actually needs a new column.
                    self.chart_references.append((sheet.name, ''))
                    continue
                reason = str(exc) if isinstance(exc, ValueError) else '绘图关系缺失或无效'
                raise _chart_error(sheet.name, reason) from exc

        super().read_worksheets()
        for sheet in self.wb.worksheets:
            if self.split_chart_sheets is not None and sheet.title not in self.split_chart_sheets:
                continue
            if sheet.title in paths:
                _restore_empty_link_cells(sheet, self.archive, paths[sheet.title], self.shared_strings)
            expected = styles.get(sheet.title, [])
            if len(sheet._charts) != len(expected):
                raise _chart_error(sheet.title, '图表数量不匹配')
            for chart, (anchor, outer, inner) in zip(sheet._charts, expected):
                if chart.anchor != anchor:
                    raise _chart_error(sheet.title, '图表位置不匹配')
                chart.graphical_properties = outer
                chart.plot_area.spPr = inner

        if self.split_chart_sheets is None:
            for sheet in self.wb.worksheets + self.wb.chartsheets:
                for chart in sheet._charts:
                    refresh_chart_references(chart, sheet.title)


def load_split_workbook(path, chart_sheets):
    reader = _TemplateReader(path, keep_vba=False, check_references=False,
                             split_chart_sheets=chart_sheets)
    try:
        reader.read()
        return reader.wb
    finally:
        reader.archive.close()


def load_merge_template(path, keep_vba, check_references):
    reader = _TemplateReader(path, keep_vba, check_references)
    try:
        reader.read()
        return reader.wb, reader.chart_references
    except Exception:
        close_template(getattr(reader, 'wb', None))
        raise
    finally:
        reader.archive.close()
