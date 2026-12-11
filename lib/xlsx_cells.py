#!/usr/bin/env python3
"""Surgical cell reader/writer for .xlsx workbooks.

The plugin edits cell values only. This module deliberately does not use
openpyxl for writing: it opens the OPC package as a zip, parses the workbook,
worksheet, shared-string and style parts, and rewrites only the affected
worksheet XML. Every other package part is copied byte for byte.

Commands (JSON on stdout):

    read   <path>
    save   <path>        stdin: {"edits": [{"sheet", "ref", "text", "kind"}]}
    save-as <path>       stdin: {"target", "edits", "overwrite"}

A refusal is a JSON object with ``ok: false`` and a stable ``error.code``;
the Host maps that code to an HTTP status.
"""

from __future__ import annotations

import datetime as _datetime
import json
import os
import posixpath
import re
import sys
import tempfile
import zipfile
from xml.etree import ElementTree as ET

MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
XML = 'http://www.w3.org/XML/1998/namespace'

NS = {'m': MAIN, 'r': REL, 'pr': PKG_REL}
ET.register_namespace('', MAIN)
ET.register_namespace('r', REL)
ET.register_namespace('pr', PKG_REL)

MAX_PARTS = 5000
MAX_UNCOMPRESSED = 256 * 1024 * 1024
MAX_RATIO = 250
MAX_READ_ROWS = 400
MAX_READ_COLS = 50
MAX_READ_CELLS = 16000
MAX_TEXT_LENGTH = 32767

DATE_FORMAT_IDS = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))
CONTROL_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')
REF_RE = re.compile(r'^([A-Za-z]{1,3})([1-9][0-9]{0,6})$')


class EditError(Exception):
    """A stable, client-visible refusal."""

    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code = code


def _qn(tag: str) -> str:
    return '{%s}%s' % (MAIN, tag)


def _rel_qn(tag: str) -> str:
    return '{%s}%s' % (REL, tag)


def _text_of(element) -> str:
    if element is None:
        return ''
    return ''.join(part.text or '' for part in element.iter(_qn('t')))


def _parse_ref(ref: str):
    match = REF_RE.match(ref or '')
    if match is None:
        raise EditError('bad-ref', 'cell reference "%s" is not A1 notation' % (ref or ''))
    letters = match.group(1).upper()
    row = int(match.group(2)) - 1
    column = 0
    for letter in letters:
        column = column * 26 + (ord(letter) - 64)
    return row, column - 1


def _ref_of(row: int, column: int) -> str:
    letters = ''
    value = column + 1
    while value > 0:
        value, remainder = divmod(value - 1, 26)
        letters = chr(65 + remainder) + letters
    return '%s%d' % (letters, row + 1)


def _column_letters(column: int) -> str:
    return _ref_of(0, column).rstrip('0123456789')


def _open_zip(path: str) -> zipfile.ZipFile:
    try:
        archive = zipfile.ZipFile(path, 'r')
    except zipfile.BadZipFile:
        raise EditError('not-xlsx', 'the file is not a readable .xlsx package')
    except OSError as error:
        raise EditError('file-locked', 'the file could not be opened: %s' % error)
    try:
        infos = archive.infolist()
        if len(infos) > MAX_PARTS:
            raise EditError('too-many-parts', 'the workbook has more than %d package parts' % MAX_PARTS)
        total = 0
        for info in infos:
            name = info.filename.replace('\\', '/')
            if name.startswith('/') or '..' in name.split('/'):
                raise EditError('bad-package', 'the workbook contains an unsafe part name')
            total += info.file_size
            if total > MAX_UNCOMPRESSED:
                raise EditError('too-large', 'the workbook expands beyond %d bytes' % MAX_UNCOMPRESSED)
            if info.file_size > 1024 * 1024 and info.compress_size > 0:
                if info.file_size / info.compress_size > MAX_RATIO:
                    raise EditError('bad-package', 'the workbook contains a suspiciously compressed part')
    except Exception:
        archive.close()
        raise
    return archive


def _read_rels(archive: zipfile.ZipFile, path: str):
    if path not in archive.namelist():
        return {}
    try:
        root = ET.fromstring(archive.read(path))
    except ET.ParseError:
        raise EditError('bad-package', 'the workbook relationships are not valid XML')
    result = {}
    for relationship in root.findall('pr:Relationship', NS):
        identifier = relationship.get('Id')
        target = relationship.get('Target')
        if identifier and target:
            result[identifier] = target
    return result


def _workbook_sheets(archive: zipfile.ZipFile):
    if 'xl/workbook.xml' not in archive.namelist():
        raise EditError('not-xlsx', 'the workbook has no xl/workbook.xml')
    try:
        root = ET.fromstring(archive.read('xl/workbook.xml'))
    except ET.ParseError:
        raise EditError('bad-package', 'the workbook XML is not valid')
    rels = _read_rels(archive, 'xl/_rels/workbook.xml.rels')
    sheets = []
    sheets_element = root.find('m:sheets', NS)
    if sheets_element is not None:
        for index, sheet in enumerate(sheets_element.findall('m:sheet', NS)):
            name = sheet.get('name') or 'Sheet%d' % (index + 1)
            identifier = sheet.get(_rel_qn('id'))
            target = rels.get(identifier or '')
            if not target:
                continue
            normalized = target.replace('\\', '/')
            if normalized.startswith('/'):
                normalized = normalized.lstrip('/')
            else:
                normalized = posixpath.normpath(posixpath.join('xl', normalized))
            sheets.append({
                'name': name,
                'index': index,
                'state': sheet.get('state') or 'visible',
                'path': normalized,
                'chartsheet': '/chartsheets/' in normalized,
            })
    active = 0
    view = root.find('m:bookViews/m:workbookView', NS)
    if view is not None:
        try:
            active = max(0, int(view.get('activeTab', '0')))
        except (TypeError, ValueError):
            active = 0
    return sheets, active


def _load_shared_strings(archive: zipfile.ZipFile):
    if 'xl/sharedStrings.xml' not in archive.namelist():
        return []
    try:
        root = ET.fromstring(archive.read('xl/sharedStrings.xml'))
    except ET.ParseError:
        raise EditError('bad-package', 'the shared strings are not valid XML')
    strings = []
    for item in root.findall('m:si', NS):
        rich = item.find('m:r', NS) is not None
        strings.append({'text': _text_of(item), 'rich': rich})
    return strings


def _strip_alpha(color: str):
    if not color:
        return None
    value = color.strip().upper()
    if value in ('', 'AUTO'):
        return None
    if len(value) == 8:
        value = value[2:]
    if len(value) != 6 or any(ch not in '0123456789ABCDEF' for ch in value):
        return None
    return '#%s' % value


def _is_date_format(num_fmt_id, code: str) -> bool:
    if num_fmt_id in DATE_FORMAT_IDS:
        return True
    if not code:
        return False
    cleaned = re.sub(r'"[^"]*"', '', code)
    cleaned = re.sub(r'\[[^\]]*\]', '', cleaned)
    return re.search(r'(?i)(yy|mm|dd|hh|ss|am/pm)', cleaned) is not None


def _load_styles(archive: zipfile.ZipFile):
    default = {'bold': False, 'italic': False, 'color': None, 'fill': None,
               'align': None, 'numFmt': None, 'date': False}
    if 'xl/styles.xml' not in archive.namelist():
        return [default]
    try:
        root = ET.fromstring(archive.read('xl/styles.xml'))
    except ET.ParseError:
        raise EditError('bad-package', 'the styles are not valid XML')
    custom = {}
    num_fmts = root.find('m:numFmts', NS)
    if num_fmts is not None:
        for item in num_fmts.findall('m:numFmt', NS):
            try:
                custom[int(item.get('numFmtId', '0'))] = item.get('formatCode') or ''
            except (TypeError, ValueError):
                continue
    fonts = []
    fonts_element = root.find('m:fonts', NS)
    if fonts_element is not None:
        for font in fonts_element.findall('m:font', NS):
            bold = font.find('m:b', NS)
            italic = font.find('m:i', NS)
            color = font.find('m:color', NS)
            fonts.append({
                'bold': bold is not None and bold.get('val') not in ('0', 'false'),
                'italic': italic is not None and italic.get('val') not in ('0', 'false'),
                'color': _strip_alpha(color.get('rgb', '') if color is not None else ''),
            })
    fills = []
    fills_element = root.find('m:fills', NS)
    if fills_element is not None:
        for fill in fills_element.findall('m:fill', NS):
            pattern = fill.find('m:patternFill', NS)
            color = pattern.find('m:fgColor', NS) if pattern is not None else None
            fills.append(_strip_alpha(color.get('rgb', '') if color is not None else ''))
    result = []
    xfs = root.find('m:cellXfs', NS)
    if xfs is not None:
        for xf in xfs.findall('m:xf', NS):
            try:
                num_fmt_id = int(xf.get('numFmtId', '0'))
            except (TypeError, ValueError):
                num_fmt_id = 0
            try:
                font_id = int(xf.get('fontId', '0'))
            except (TypeError, ValueError):
                font_id = 0
            try:
                fill_id = int(xf.get('fillId', '0'))
            except (TypeError, ValueError):
                fill_id = 0
            alignment = xf.find('m:alignment', NS)
            font = fonts[font_id] if 0 <= font_id < len(fonts) else {}
            code = custom.get(num_fmt_id)
            result.append({
                'bold': bool(font.get('bold')),
                'italic': bool(font.get('italic')),
                'color': font.get('color'),
                'fill': fills[fill_id] if 0 <= fill_id < len(fills) else None,
                'align': alignment.get('horizontal') if alignment is not None else None,
                'numFmt': code,
                'date': _is_date_format(num_fmt_id, code or ''),
            })
    return result or [default]


def _serial_to_iso(value: str):
    try:
        serial = float(value)
    except (TypeError, ValueError):
        return value
    base = _datetime.datetime(1899, 12, 30)
    try:
        result = base + _datetime.timedelta(days=serial)
    except OverflowError:
        return value
    if result.hour or result.minute or result.second:
        return result.strftime('%Y-%m-%d %H:%M:%S')
    return result.strftime('%Y-%m-%d')


def _cell_from_element(cell, shared, styles, merged_anchor: bool):
    ref = cell.get('r') or ''
    try:
        row, column = _parse_ref(ref)
    except EditError:
        return None
    formula_element = cell.find('m:f', NS)
    value_element = cell.find('m:v', NS)
    inline_element = cell.find('m:is', NS)
    type_name = cell.get('t')
    raw = value_element.text if value_element is not None else None
    formula = formula_element.text if formula_element is not None else None
    shared_formula = formula_element is not None and formula_element.get('t') in ('shared', 'array')
    rich = False
    value_type = 'text'
    text = ''
    edit_text = ''
    if formula_element is not None:
        value_type = 'formula'
        formula_text = formula or ''
        text = raw if raw is not None else ('=' + formula_text)
        edit_text = '=' + formula_text
    elif type_name == 's':
        try:
            shared_item = shared[int(raw)]
        except (TypeError, ValueError, IndexError):
            shared_item = {'text': '', 'rich': False}
        text = shared_item['text']
        rich = shared_item['rich']
        value_type = 'text'
        edit_text = text
    elif type_name == 'inlineStr':
        rich = inline_element is not None and inline_element.find('m:r', NS) is not None
        text = _text_of(inline_element) if inline_element is not None else ''
        value_type = 'text'
        edit_text = text
    elif type_name == 'str':
        text = raw or ''
        value_type = 'text'
        edit_text = text
    elif type_name == 'b':
        text = 'TRUE' if raw == '1' else 'FALSE'
        value_type = 'boolean'
        edit_text = text
    elif type_name == 'e':
        text = raw or ''
        value_type = 'error'
        edit_text = text
    elif type_name == 'd':
        text = raw or ''
        value_type = 'date'
        edit_text = text
    else:
        text = raw or ''
        value_type = 'number' if raw is not None else 'blank'
        edit_text = text
    try:
        style = styles[int(cell.get('s', '0'))]
    except (TypeError, ValueError, IndexError):
        style = styles[0]
    display = text
    if value_type == 'number' and style.get('date'):
        value_type = 'date'
        display = _serial_to_iso(text)
        edit_text = display
    reason = None
    editable = True
    if formula_element is not None:
        editable = False
        reason = 'shared-formula' if shared_formula else 'formula'
    elif rich:
        editable = False
        reason = 'rich-text'
    elif value_type == 'date':
        editable = False
        reason = 'date-cell'
    elif value_type in ('boolean', 'error'):
        editable = False
        reason = 'unsupported-type'
    elif not merged_anchor:
        editable = False
        reason = 'merged-cell'
    unrestricted = (
        merged_anchor
        and not shared_formula
        and not editable
        and value_type in ('formula', 'date', 'boolean', 'error')
    ) or (merged_anchor and rich)
    return {
        'ref': ref.upper(),
        'row': row,
        'col': column,
        'text': display,
        'raw': text,
        'kind': 'number' if value_type == 'number' else 'text',
        'type': value_type,
        'editText': edit_text,
        'editable': editable,
        'unrestricted': bool(unrestricted),
        'reason': reason,
        'formula': formula,
        'sharedFormula': shared_formula,
        'style': style,
        'merged': False,
    }


def _merge_map(root):
    merges = []
    element = root.find('m:mergeCells', NS)
    if element is not None:
        for merge in element.findall('m:mergeCell', NS):
            ref = merge.get('ref') or ''
            if ':' not in ref:
                continue
            first, last = ref.split(':', 1)
            try:
                top, left = _parse_ref(first)
                bottom, right = _parse_ref(last)
            except EditError:
                continue
            merges.append({'ref': ref.upper(), 'top': top, 'left': left,
                           'bottom': bottom, 'right': right})
    return merges


def _merge_for(merges, row: int, column: int):
    for merge in merges:
        if merge['top'] <= row <= merge['bottom'] and merge['left'] <= column <= merge['right']:
            return merge
    return None


def _column_widths(root):
    widths = {}
    cols = root.find('m:cols', NS)
    if cols is not None:
        for col in cols.findall('m:col', NS):
            try:
                start = int(col.get('min', '1')) - 1
                end = int(col.get('max', '1')) - 1
                width = float(col.get('width', '0'))
            except (TypeError, ValueError):
                continue
            if width <= 0:
                continue
            for index in range(start, end + 1):
                widths[index] = round(width, 2)
    return widths


def _read_sheet(archive, sheet, shared, styles):
    try:
        root = ET.fromstring(archive.read(sheet['path']))
    except ET.ParseError:
        raise EditError('bad-package', 'worksheet "%s" is not valid XML' % sheet['name'])
    merges = _merge_map(root)
    protection = root.find('m:sheetProtection', NS)
    protected = protection is not None and protection.get('sheet') in ('1', 'true')
    cells = {}
    hidden_rows = set()
    max_row = -1
    max_col = -1
    sheet_data = root.find('m:sheetData', NS)
    if sheet_data is not None:
        for row_element in sheet_data.findall('m:row', NS):
            try:
                row_index = int(row_element.get('r', '0')) - 1
            except (TypeError, ValueError):
                continue
            if row_index < 0:
                continue
            if row_element.get('hidden') in ('1', 'true'):
                hidden_rows.add(row_index)
            for cell in row_element.findall('m:c', NS):
                ref = cell.get('r') or ''
                try:
                    row, column = _parse_ref(ref)
                except EditError:
                    continue
                merge = _merge_for(merges, row, column)
                anchor = merge is None or (merge['top'] == row and merge['left'] == column)
                described = _cell_from_element(cell, shared, styles, anchor)
                if described is None:
                    continue
                if protected:
                    described['editable'] = False
                    described['unrestricted'] = False
                    described['reason'] = 'sheet-protected'
                if merge is not None:
                    described['merge'] = merge['ref']
                    described['merged'] = True
                cells[(row, column)] = described
                max_row = max(max_row, row)
                max_col = max(max_col, column)
    total_rows = max_row + 1
    total_cols = max_col + 1
    display_rows = min(total_rows, MAX_READ_ROWS)
    display_cols = min(total_cols, MAX_READ_COLS)
    if display_rows * display_cols > MAX_READ_CELLS:
        display_rows = max(1, MAX_READ_CELLS // max(1, display_cols))
    rows = []
    for row in range(display_rows):
        line = []
        for column in range(display_cols):
            line.append(cells.get((row, column)))
        rows.append(line)
    hidden_cols = []
    cols = root.find('m:cols', NS)
    if cols is not None:
        for col in cols.findall('m:col', NS):
            if col.get('hidden') in ('1', 'true'):
                try:
                    hidden_cols.extend(range(int(col.get('min', '1')) - 1, int(col.get('max', '1'))))
                except (TypeError, ValueError):
                    continue
    return {
        'name': sheet['name'],
        'index': sheet['index'],
        'state': sheet['state'],
        'rowCount': display_rows,
        'colCount': display_cols,
        'totalRows': total_rows,
        'totalCols': total_cols,
        'rows': rows,
        'merges': merges,
        'widths': _column_widths(root),
        'hiddenRows': sorted(hidden_rows),
        'hiddenCols': hidden_cols,
        'protected': protected,
        'truncated': display_rows < total_rows or display_cols < total_cols,
    }


def read_workbook(path: str):
    archive = _open_zip(path)
    try:
        sheets, active = _workbook_sheets(archive)
        shared = _load_shared_strings(archive)
        styles = _load_styles(archive)
        result_sheets = []
        total = 0
        editable = 0
        locked = 0
        for sheet in sheets:
            if sheet['chartsheet']:
                result_sheets.append({
                    'name': sheet['name'], 'index': sheet['index'], 'state': sheet['state'],
                    'rowCount': 0, 'colCount': 0, 'totalRows': 0, 'totalCols': 0,
                    'rows': [], 'merges': [], 'widths': {}, 'hiddenRows': [], 'hiddenCols': [],
                    'truncated': False, 'chartsheet': True,
                })
                continue
            parsed = _read_sheet(archive, sheet, shared, styles)
            result_sheets.append(parsed)
            for line in parsed['rows']:
                for cell in line:
                    if cell is None:
                        continue
                    total += 1
                    if cell['editable']:
                        editable += 1
                    else:
                        locked += 1
        has_formula = any(
            cell and cell.get('formula') is not None
            for sheet in result_sheets for line in sheet['rows'] for cell in line
        )
        return {
            'workbook': {'sheets': result_sheets, 'active': min(active, max(0, len(result_sheets) - 1))},
            'stats': {'cells': total, 'editable': editable, 'locked': locked,
                      'sheets': len(result_sheets), 'hasFormula': has_formula},
            'limits': {'rows': MAX_READ_ROWS, 'cols': MAX_READ_COLS, 'cells': MAX_READ_CELLS},
        }
    finally:
        archive.close()


def _sheet_root(archive, sheet):
    try:
        return ET.fromstring(archive.read(sheet['path']))
    except ET.ParseError:
        raise EditError('bad-package', 'worksheet "%s" is not valid XML' % sheet['name'])


def _find_cell(root, row: int, column: int):
    sheet_data = root.find('m:sheetData', NS)
    if sheet_data is None:
        return None, None
    for row_element in sheet_data.findall('m:row', NS):
        try:
            row_index = int(row_element.get('r', '0')) - 1
        except (TypeError, ValueError):
            continue
        if row_index != row:
            continue
        for cell in row_element.findall('m:c', NS):
            ref = cell.get('r') or ''
            try:
                cell_row, cell_column = _parse_ref(ref)
            except EditError:
                continue
            if cell_row == row and cell_column == column:
                return cell, row_element
    return None, None


def _validate_text(text: str):
    if len(text) > MAX_TEXT_LENGTH:
        raise EditError('text-too-long', 'cell text is longer than %d characters' % MAX_TEXT_LENGTH)
    if CONTROL_RE.search(text):
        raise EditError('control-character', 'cell text contains a control character')


def _iso_to_serial(text: str) -> str:
    value = text.strip()
    if value == '':
        raise EditError('invalid-date', 'a date cell needs a YYYY-MM-DD value')
    try:
        moment = _datetime.datetime.fromisoformat(value)
    except ValueError:
        raise EditError('invalid-date', 'date "%s" is not YYYY-MM-DD or YYYY-MM-DD HH:MM:SS' % text)
    base = _datetime.datetime(1899, 12, 30)
    delta = moment - base
    serial = delta.days + delta.seconds / 86400
    return format(serial, '.15g')


ERROR_VALUES = ('#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A',
                '#GETTING_DATA', '#SPILL!', '#CALC!', '#BLOCKED!', '#CONNECT!')


def _set_cell_value(cell, kind: str, text: str, mode: str):
    for tag in ('f', 'v', 'is'):
        child = cell.find('m:%s' % tag, NS)
        if child is not None:
            cell.remove(child)
    cell.attrib.pop('t', None)
    value = text.strip() if kind in ('formula', 'date', 'boolean', 'error') else text
    if value == '':
        return
    if kind == 'number':
        try:
            number = float(text)
        except (TypeError, ValueError):
            raise EditError('invalid-number', 'cell "%s" is numeric; enter a number' % (cell.get('r') or ''))
        if number != number or number in (float('inf'), float('-inf')):
            raise EditError('invalid-number', 'cell "%s" is numeric; enter a finite number' % (cell.get('r') or ''))
        value_element = ET.SubElement(cell, _qn('v'))
        value_element.text = format(number, '.15g')
        return
    if kind == 'formula':
        if mode != 'unrestricted':
            raise EditError('unrestricted-only', 'formula editing needs unlimited mode')
        formula = value[1:] if value.startswith('=') else value
        if formula.strip() == '':
            raise EditError('invalid-formula', 'a formula cell needs a formula')
        if CONTROL_RE.search(formula):
            raise EditError('control-character', 'formula contains a control character')
        formula_element = ET.SubElement(cell, _qn('f'))
        formula_element.text = formula
        return
    if kind == 'date':
        if mode != 'unrestricted':
            raise EditError('unrestricted-only', 'date editing needs unlimited mode')
        value_element = ET.SubElement(cell, _qn('v'))
        value_element.text = _iso_to_serial(value)
        return
    if kind == 'boolean':
        if mode != 'unrestricted':
            raise EditError('unrestricted-only', 'boolean editing needs unlimited mode')
        lowered = value.lower()
        if lowered in ('true', '1'):
            boolean = '1'
        elif lowered in ('false', '0'):
            boolean = '0'
        else:
            raise EditError('invalid-boolean', 'boolean cells accept TRUE/FALSE or 1/0')
        cell.set('t', 'b')
        value_element = ET.SubElement(cell, _qn('v'))
        value_element.text = boolean
        return
    if kind == 'error':
        if mode != 'unrestricted':
            raise EditError('unrestricted-only', 'error editing needs unlimited mode')
        if value not in ERROR_VALUES:
            raise EditError('invalid-error', 'error cells accept an Excel error such as #DIV/0!')
        cell.set('t', 'e')
        value_element = ET.SubElement(cell, _qn('v'))
        value_element.text = value
        return
    _validate_text(text)
    cell.set('t', 'inlineStr')
    inline = ET.SubElement(cell, _qn('is'))
    text_element = ET.SubElement(inline, _qn('t'))
    if text != text.strip() or '\n' in text or '\t' in text:
        text_element.set('{%s}space' % XML, 'preserve')
    text_element.text = text


def _apply_to_root(root, edits, shared, styles, sheet_name, mode):
    protection = root.find('m:sheetProtection', NS)
    if protection is not None and protection.get('sheet') in ('1', 'true'):
        raise EditError('sheet-protected', 'worksheet "%s" is protected; unprotect it in Excel first' % sheet_name)
    sheet_data = root.find('m:sheetData', NS)
    if sheet_data is None:
        raise EditError('structural-change', 'worksheet "%s" has no cell table' % sheet_name)
    merges = _merge_map(root)
    changed = []
    for edit in edits:
        ref = edit.get('ref') or ''
        row, column = _parse_ref(ref)
        if row >= MAX_READ_ROWS or column >= MAX_READ_COLS:
            raise EditError('outside-view', 'cell %s is outside the rows/columns this editor shows' % ref)
        cell, row_element = _find_cell(root, row, column)
        if cell is None:
            raise EditError('empty-cell', 'cell %s is empty; this editor only changes existing cells' % ref)
        described = _cell_from_element(cell, shared, styles, True)
        if described is None:
            raise EditError('bad-cell', 'cell %s could not be read' % ref)
        merge = _merge_for(merges, row, column)
        if merge is not None and (merge['top'] != row or merge['left'] != column):
            raise EditError('merged-cell', 'cell %s is inside merged range %s' % (ref, merge['ref']))
        allowed = described['editable'] or (mode == 'unrestricted' and described.get('unrestricted'))
        if not allowed:
            reason = described['reason'] or 'locked'
            raise EditError(reason, 'cell %s is read-only (%s)' % (ref, reason))
        kind = edit.get('kind')
        if kind not in ('text', 'number', 'formula', 'date', 'boolean', 'error'):
            kind = described['type']
        if kind in ('formula', 'date', 'boolean', 'error') and described['type'] != kind:
            raise EditError('unsupported-type', 'cell %s cannot become a %s cell' % (ref, kind))
        if kind in ('formula', 'date', 'boolean', 'error') and mode != 'unrestricted':
            raise EditError('unrestricted-only', 'this cell type needs unlimited mode')
        text = edit.get('text')
        if not isinstance(text, str):
            raise EditError('bad-request', 'cell %s needs a text value' % ref)
        before = described['text']
        _set_cell_value(cell, kind, text, mode)
        after = text
        changed.append({'sheet': sheet_name, 'ref': described['ref'], 'before': before, 'after': after})
    return changed


def _rewrite_zip(source: str, changes: dict, target: str):
    directory = os.path.dirname(os.path.abspath(target)) or '.'
    if not os.path.isdir(directory):
        raise EditError('target-missing', 'the target directory does not exist')
    handle, temporary = tempfile.mkstemp(prefix='.excel-edit-', suffix='.tmp', dir=directory)
    os.close(handle)
    try:
        with zipfile.ZipFile(source, 'r') as archive, zipfile.ZipFile(temporary, 'w') as output:
            for info in archive.infolist():
                data = changes.get(info.filename)
                if data is None:
                    data = archive.read(info.filename)
                output.writestr(info, data)
        with open(temporary, 'rb+') as stream:
            os.fsync(stream.fileno())
        os.replace(temporary, target)
    except PermissionError:
        raise EditError('file-locked', 'the file is open in another program')
    except OSError as error:
        if getattr(error, 'winerror', None) in (5, 32, 33):
            raise EditError('file-locked', 'the file is open in another program')
        raise EditError('write-denied', 'the workbook could not be written: %s' % error)
    finally:
        if os.path.exists(temporary):
            try:
                os.remove(temporary)
            except OSError:
                pass


def _mark_full_calc(archive):
    if 'xl/workbook.xml' not in archive.namelist():
        return None
    try:
        root = ET.fromstring(archive.read('xl/workbook.xml'))
    except ET.ParseError:
        return None
    calc = root.find('m:calcPr', NS)
    if calc is None:
        calc = ET.SubElement(root, _qn('calcPr'))
    calc.set('fullCalcOnLoad', '1')
    return ET.tostring(root, encoding='UTF-8', xml_declaration=True)


def _apply_edits(archive, edits, mode):
    sheets, _active = _workbook_sheets(archive)
    shared = _load_shared_strings(archive)
    styles = _load_styles(archive)
    by_sheet = {}
    formula_edit = False
    for edit in edits:
        if not isinstance(edit, dict):
            continue
        sheet_name = edit.get('sheet')
        if not isinstance(sheet_name, str) or sheet_name == '':
            raise EditError('bad-request', 'every edit needs a sheet name')
        if edit.get('kind') == 'formula' and (edit.get('text') or '').strip() != '':
            formula_edit = True
        by_sheet.setdefault(sheet_name, []).append(edit)
    changes = {}
    changed = []
    for sheet_name, sheet_edits in by_sheet.items():
        sheet = next((item for item in sheets if item['name'] == sheet_name), None)
        if sheet is None:
            raise EditError('unknown-sheet', 'no worksheet named "%s"' % sheet_name)
        if sheet['chartsheet']:
            raise EditError('unsupported-type', 'chart sheets are read-only')
        root = _sheet_root(archive, sheet)
        changed.extend(_apply_to_root(root, sheet_edits, shared, styles, sheet_name, mode))
        changes[sheet['path']] = ET.tostring(root, encoding='UTF-8', xml_declaration=True)
    if formula_edit:
        workbook = _mark_full_calc(archive)
        if workbook is not None:
            changes['xl/workbook.xml'] = workbook
    return changes, changed


def save_workbook(path: str, edits, mode='restricted'):
    if not isinstance(edits, list) or not edits:
        raise EditError('bad-request', 'no edits were provided')
    if mode not in ('restricted', 'unrestricted'):
        mode = 'restricted'
    archive = _open_zip(path)
    try:
        changes, changed = _apply_edits(archive, edits, mode)
    finally:
        archive.close()
    _rewrite_zip(path, changes, path)
    return {'applied': [item['ref'] for item in changed], 'changed': changed}


def save_as_workbook(path: str, target: str, edits, overwrite: bool, mode='restricted'):
    if not isinstance(target, str) or target == '':
        raise EditError('bad-request', 'a target path is required')
    if os.path.exists(target) and not overwrite:
        raise EditError('target-exists', 'the target file already exists')
    if os.path.abspath(target) == os.path.abspath(path):
        raise EditError('same-path', 'the target must differ from the source workbook')
    if mode not in ('restricted', 'unrestricted'):
        mode = 'restricted'
    archive = _open_zip(path)
    try:
        changes, changed = _apply_edits(archive, edits, mode)
    finally:
        archive.close()
    _rewrite_zip(path, changes, target)
    return {'target': target, 'applied': [item['ref'] for item in changed], 'changed': changed}


def _error(code: str, message: str):
    print(json.dumps({'ok': False, 'error': {'code': code, 'message': message}}, ensure_ascii=False))
    sys.exit(2)


def main(argv):
    if len(argv) < 3:
        _error('bad-request', 'usage: xlsx_cells.py read|save|save-as <path>')
    command = argv[1]
    path = argv[2]
    try:
        payload = {}
        if command != 'read':
            raw = sys.stdin.read()
            if raw.strip() != '':
                payload = json.loads(raw)
        if command == 'read':
            result = read_workbook(path)
        elif command == 'save':
            result = save_workbook(path, payload.get('edits', []), payload.get('mode', 'restricted'))
        elif command == 'save-as':
            result = save_as_workbook(path, payload.get('target', ''), payload.get('edits', []),
                                      payload.get('overwrite') is True, payload.get('mode', 'restricted'))
        else:
            raise EditError('bad-request', 'unknown command: %s' % command)
    except EditError as error:
        _error(error.code, str(error))
    except FileNotFoundError:
        _error('not-found', 'the workbook does not exist')
    except PermissionError:
        _error('file-locked', 'the workbook is open in another program')
    except Exception as error:  # pragma: no cover - last-resort report
        _error('internal', 'the workbook operation failed: %s' % error)
    print(json.dumps({'ok': True, **result}, ensure_ascii=False))


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    main(sys.argv)
