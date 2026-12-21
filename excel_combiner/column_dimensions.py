"""Column display settings are stored as intervals, keyed by their first letter."""

from copy import copy

from openpyxl.utils import get_column_letter

from .errors import InputError


def column_spans(worksheet):
    dimensions = list(worksheet.column_dimensions.values())
    for dimension in dimensions:
        dimension.reindex()
    dimensions.sort(key=lambda dimension: dimension.min)
    previous = 0
    for dimension in dimensions:
        if dimension.min <= previous or dimension.max < dimension.min:
            raise InputError('Sheet「%s」的 %s 列显示范围重叠或无效，无法确定列设置。'
                             '请先在 Excel 中整理这些列的宽度和分组后重试。'
                             % (worksheet.title, dimension.index))
        previous = dimension.max
    return dimensions


def set_column_span(worksheet, dimension, first, last):
    moved = copy(dimension)
    moved.min, moved.max = first, last
    moved.index = get_column_letter(first)
    worksheet.column_dimensions[moved.index] = moved
