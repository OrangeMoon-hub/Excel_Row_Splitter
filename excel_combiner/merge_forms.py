"""Keep standalone Excel Forms buttons without treating .xlsx files as VBA containers."""

from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl.packaging.relationship import get_dependents, get_rels_path
from openpyxl.writer.excel import ExcelWriter
from openpyxl.xml.constants import ARC_WORKBOOK_RELS, REL_NS, SHEET_MAIN_NS
from openpyxl.xml.functions import fromstring, tostring

from .errors import InputError


_CLIENT = '{urn:schemas-microsoft-com:office:excel}'
_PROJECT = 'xl/vbaProject.bin'


def _unsafe(sheet, reason):
    action = ('请在模板副本中移除不支持的控件，或将表单按钮移至无批注的工作表。'
              if '批注' in reason else '请在模板副本中重新插入表单按钮并核对宏绑定。')
    raise InputError('模板 Sheet「%s」%s，无法可靠保留按钮或控件。本次未生成结果。%s'
                     % (sheet, reason, action))


def read_buttons(archive, parser, keep_vba):
    """Bind by sheet relationship, never by the order of drawings in the zip."""
    names = {key.lower() for key in archive.namelist()}
    if any(key.startswith(('xl/activex/', '_xmlsignatures/', 'xl/vbaprojectsignature'))
           for key in names):
        raise InputError('模板包含 ActiveX 或数字签名，无法安全保留。请改用不含这些对象的模板副本。')
    if not keep_vba and 'xl/vbaproject.bin' in names:
        raise InputError('普通模板包含 VBA 项目，请先在 Excel 中另存为 .xlsm 模板。')
    drawings = {}
    for sheet, relation in parser.find_sheets():
        path = get_rels_path(relation.target)
        if relation.Type != REL_NS + '/worksheet' or path not in archive.NameToInfo:
            continue
        rels = get_dependents(archive, path)
        legacy = list(rels.find(REL_NS + '/vmlDrawing'))
        controls = list(rels.find(REL_NS + '/ctrlProp'))
        if not legacy and not controls:
            continue
        if len(legacy) != 1 or legacy[0].TargetMode == 'External':
            _unsafe(sheet.name, '缺少唯一的内嵌按钮绘图')
        part = legacy[0].target
        if part not in archive.NameToInfo or not part.startswith('xl/drawings/') or not part.endswith('.vml'):
            _unsafe(sheet.name, '的按钮绘图文件缺失或路径异常')
        root = fromstring(archive.read(part))
        shapes = root.findall('.//{urn:schemas-microsoft-com:vml}shape')
        types = [node.get('ObjectType') for node in root.iter(_CLIENT + 'ClientData')]
        if not controls and all(kind == 'Note' for kind in types) and len(shapes) == len(types):
            continue  # Ordinary comments are rebuilt by the worksheet writer.
        if (not types or len(shapes) != len(types) or set(types) != {'Button'}
                or get_rels_path(part) in archive.NameToInfo
                or any(rel.Type == REL_NS + '/comments' for rel in rels)):
            _unsafe(sheet.name, '含混合绘图、批注或不支持的控件')
        # Native Excel also stores a modern representation. Validate its
        # correspondence before relying on the self-contained VML fallback.
        ws = fromstring(archive.read(relation.target))
        link = ws.find('{%s}legacyDrawing' % SHEET_MAIN_NS)
        if link is None or link.get('{%s}id' % REL_NS) != legacy[0].Id or part in drawings:
            _unsafe(sheet.name, '的绘图归属不明确')
        control_nodes = ws.findall('.//{%s}control' % SHEET_MAIN_NS)
        if controls or control_nodes:
            if (len(controls) != len(types) or len(control_nodes) != len(types)
                    or {r.Id for r in controls} != {n.get('{%s}id' % REL_NS) for n in control_nodes}):
                _unsafe(sheet.name, '的控件数量或关系与按钮不一致')
            by_id = {shape.get('id'): shape for shape in shapes}
            for node in control_nodes:
                shape = by_id.get('_x0000_s' + node.get('shapeId', ''))
                props = node.find('{%s}controlPr' % SHEET_MAIN_NS)
                binding = props.get('macro', '') if props is not None else ''
                if shape is None or binding != shape.findtext('.//' + _CLIENT + 'FmlaMacro', ''):
                    _unsafe(sheet.name, '的按钮标识或宏绑定不一致')
            for rel in controls:
                if (rel.TargetMode == 'External' or rel.target not in archive.NameToInfo
                        or fromstring(archive.read(rel.target)).get('objectType') != 'Button'):
                    _unsafe(sheet.name, '含无法识别的控件属性')
        drawings[part] = (sheet.name, archive.read(part))
    return drawings


class _NoProjectArchive(ZipFile):
    # Excel permits .xlsm without an embedded project. openpyxl emits a
    # vbaProject relationship even when there is no binary to link to.
    def writestr(self, name, data, *args, **kwargs):
        if name == ARC_WORKBOOK_RELS:
            root = fromstring(data)
            for link in list(root):
                if link.get('Type', '').endswith('/vbaProject'):
                    root.remove(link)
            data = tostring(root)
        return super().writestr(name, data, *args, **kwargs)


class _ButtonWriter(ExcelWriter):
    def _merge_vba(self):
        # The stock writer copies VML only for VBA, and only for single-digit
        # drawing ids. Add missing button parts before it builds the manifest.
        if self.workbook.vba_archive:
            # The writer emits legacyDrawing only, never modern control tags.
            self.vba_modified.update(k for k in self.workbook.vba_archive.namelist()
                                     if k.startswith('xl/ctrlProps/'))
        super()._merge_vba()
        for part, (_, data) in self.workbook._form_buttons.items():
            if part not in self._archive.NameToInfo:
                self._archive.writestr(part, data)


def save_template(workbook, output):
    buttons = getattr(workbook, '_form_buttons', {})
    vba = workbook.vba_archive
    if not buttons and vba is None:
        workbook.save(output)
        return
    for part, (sheet, _) in buttons.items():
        workbook[sheet].legacy_drawing = part
    empty_project = vba is not None and _PROJECT not in vba.NameToInfo
    archive_type = _NoProjectArchive if empty_project else ZipFile
    with archive_type(output, 'w', ZIP_DEFLATED) as archive:
        _ButtonWriter(workbook, archive).write_data()
    with ZipFile(output) as archive:
        for part, (sheet, data) in buttons.items():
            ws = workbook[sheet]
            link = fromstring(archive.read(ws.path[1:])).find('{%s}legacyDrawing' % SHEET_MAIN_NS)
            rels = get_dependents(archive, get_rels_path(ws.path[1:]))
            if (link is None or rels.get(link.get('{%s}id' % REL_NS)).target != part
                    or part not in archive.NameToInfo or archive.read(part) != data):
                _unsafe(sheet, '的按钮写出校验失败')
        if vba is not None and not empty_project:
            if _PROJECT not in archive.NameToInfo or archive.read(_PROJECT) != vba.read(_PROJECT):
                raise InputError('模板 VBA 项目写出校验失败，已停止合并。请检查宏模板。')


def close_template(workbook):
    if workbook is not None:
        workbook.close()
        # Workbook.close() only handles read-only archives. keep_vba creates
        # a second, writable ZipFile whose BytesIO may otherwise close first.
        if workbook.vba_archive is not None:
            workbook.vba_archive.close()
