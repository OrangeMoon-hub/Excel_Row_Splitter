"""Public errors used by the core and command-line interface."""


import errno


class ExcelCombinerError(Exception):
    """Base class for expected application errors."""


class InputError(ExcelCombinerError):
    """An input path or explicit configuration is invalid."""


class DecisionRequired(InputError):
    """The input needs an explicit choice that a headless run cannot guess."""


class ProcessingError(ExcelCombinerError):
    """Processing failed after inputs and configuration were accepted."""


def file_failure(step, path, error):
    if isinstance(error, PermissionError):
        action = '文件可能被占用或权限不足。请关闭占用文件的程序，并检查文件和所在文件夹的访问权限。'
    elif isinstance(error, (FileExistsError, NotADirectoryError, IsADirectoryError)):
        action = '文件和文件夹的路径冲突。请更换路径，选择可用的文件夹。'
    elif error.errno == errno.ENOSPC or getattr(error, 'winerror', None) == 112:
        action = '磁盘空间不足。请清理磁盘空间或选择其他磁盘上的文件夹。'
    else:
        action = '文件访问失败。请检查文件路径、权限和可用空间后重试。'
    return '%s「%s」失败。%s（%s）' % (step, path, action, error)
