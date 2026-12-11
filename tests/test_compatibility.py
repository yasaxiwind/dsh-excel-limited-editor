"""Compatibility checks for workbooks produced by XlsxWriter and openpyxl.

These fixtures carry features a real report tends to have: shared strings,
formulas, merged headers, freeze panes, autofilters, data validation,
conditional formatting, tables, comments, hyperlinks, charts, images, hidden
rows/columns, sheet protection and truncation.
"""

import io
import zipfile
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image as PILImage

from conftest import cell_by_ref, run_cli, save_edits


def zip_entries(path):
    with zipfile.ZipFile(path) as archive:
        return {info.filename: archive.read(info.filename) for info in archive.infolist()}


def sheet_part_name(path):
    with zipfile.ZipFile(path) as archive:
        for info in archive.infolist():
            if info.filename.startswith('xl/worksheets/sheet'):
                return info.filename
    raise AssertionError('no worksheet part')


def test_xlsxwriter_report_preserves_sheet_features(tmp_path):
    xlsxwriter = __import__('xlsxwriter')
    path = tmp_path / 'report.xlsx'
    workbook = xlsxwriter.Workbook(str(path))
    sheet = workbook.add_worksheet('Report')
    title = workbook.add_format({'bold': True, 'font_size': 16, 'align': 'center', 'bg_color': '#D9EAD3'})
    header = workbook.add_format({'bold': True, 'font_color': '#FFFFFF', 'bg_color': '#217346'})
    money = workbook.add_format({'num_format': '$#,##0.00'})
    percent = workbook.add_format({'num_format': '0.0%'})
    date_format = workbook.add_format({'num_format': 'yyyy-mm-dd'})
    sheet.merge_range('A1:D1', 'Weekly report', title)
    sheet.write_row('A2', ['Product', 'Qty', 'Price', 'Amount'], header)
    sheet.write_string(2, 0, 'A')
    sheet.write_number(2, 1, 12)
    sheet.write_number(2, 2, 39.9, money)
    sheet.write_formula(2, 3, '=B3*C3', money)
    sheet.write_string(3, 0, 'B')
    sheet.write_number(3, 1, 8)
    sheet.write_number(3, 2, 0.25, percent)
    sheet.write_formula(3, 3, '=B4*C4', money)
    sheet.write_datetime(4, 0, datetime(2026, 12, 11), date_format)
    sheet.write_boolean(4, 1, True)
    sheet.freeze_panes(2, 0)
    sheet.autofilter('A2:D5')
    sheet.conditional_format('B3:B5', {
        'type': 'cell', 'criteria': '>', 'value': 10,
        'format': workbook.add_format({'bg_color': '#FFF2CC'}),
    })
    sheet.data_validation('B3:B5', {
        'validate': 'integer', 'criteria': 'between', 'minimum': 1, 'maximum': 100,
    })
    sheet.set_column('E:E', None, None, {'hidden': True})
    chart = workbook.add_chart({'type': 'column'})
    chart.add_series({'name': 'Qty', 'categories': ['Report', 2, 0, 3, 0], 'values': ['Report', 2, 1, 3, 1]})
    sheet.insert_chart('F2', chart)
    workbook.close()

    code, payload = run_cli('read', path)
    assert code == 0
    assert cell_by_ref(payload, 'Report', 'A1')['merged'] is True
    assert cell_by_ref(payload, 'Report', 'D3')['reason'] == 'formula'
    assert cell_by_ref(payload, 'Report', 'A5')['reason'] == 'date-cell'
    assert cell_by_ref(payload, 'Report', 'B5')['reason'] == 'unsupported-type'
    assert cell_by_ref(payload, 'Report', 'C4')['kind'] == 'number'
    assert cell_by_ref(payload, 'Report', 'C4')['editable'] is True

    before = zip_entries(path)
    code, saved = save_edits(path, [
        {'sheet': 'Report', 'ref': 'B3', 'text': '15', 'kind': 'number'},
        {'sheet': 'Report', 'ref': 'C3', 'text': '40.5', 'kind': 'number'},
    ])
    assert code == 0, saved
    after = zip_entries(path)
    changed_sheet = sheet_part_name(path)
    for name, data in before.items():
        if name == changed_sheet:
            continue
        assert after[name] == data, f'{name} changed unexpectedly'
    assert any(name.startswith('xl/charts/') for name in before)
    assert any(name.startswith('xl/drawings/') for name in before)

    workbook = load_workbook(path)
    sheet = workbook['Report']
    assert sheet['B3'].value == 15
    assert sheet['C3'].value == 40.5
    assert sheet['D3'].value == '=B3*C3'
    assert str(list(sheet.merged_cells.ranges)[0]) == 'A1:D1'
    assert sheet.freeze_panes == 'A3'
    assert sheet.auto_filter.ref == 'A2:D5'
    assert len(sheet.data_validations.dataValidation) == 1
    assert len(sheet.conditional_formatting) == 1
    assert sheet.column_dimensions['E'].hidden is True


def test_openpyxl_features_survive_a_cell_edit(tmp_path):
    path = tmp_path / 'features.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Data'
    sheet.append(['Name', 'Score', 'Note'])
    sheet.append(['A', 10, 'keep'])
    sheet.append(['B', 20, 'keep'])
    table = Table(displayName='DataTable', ref='A1:C3')
    table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
    sheet.add_table(table)
    sheet['B2'].comment = Comment('check this', 'pytest')
    sheet['A2'].hyperlink = 'https://example.com/'
    sheet.row_dimensions[3].hidden = True
    sheet.column_dimensions['D'].hidden = True
    sheet.freeze_panes = 'A2'
    sheet.auto_filter.ref = 'A1:C3'
    validation = DataValidation(type='whole', operator='between', formula1='0', formula2='100')
    sheet.add_data_validation(validation)
    validation.add('B2:B3')
    sheet.conditional_formatting.add('B2:B3', CellIsRule(operator='greaterThan', formula=['15'],
                                                        fill=PatternFill('solid', fgColor='FFF2CC')))
    workbook.save(path)

    before = zip_entries(path)
    code, payload = run_cli('read', path)
    assert code == 0
    assert cell_by_ref(payload, 'Data', 'A2')['editable'] is True

    code, saved = save_edits(path, [
        {'sheet': 'Data', 'ref': 'A2', 'text': 'A edited', 'kind': 'text'},
    ])
    assert code == 0, saved
    after = zip_entries(path)
    changed_sheet = sheet_part_name(path)
    for name, data in before.items():
        if name == changed_sheet:
            continue
        assert after[name] == data, f'{name} changed unexpectedly'

    workbook = load_workbook(path)
    sheet = workbook['Data']
    assert sheet['A2'].value == 'A edited'
    assert sheet['A2'].hyperlink.target == 'https://example.com/'
    assert sheet['B2'].comment.text == 'check this'
    assert list(sheet.tables.keys()) == ['DataTable']
    assert sheet.freeze_panes == 'A2'
    assert sheet.auto_filter.ref == 'A1:C3'
    assert len(sheet.data_validations.dataValidation) == 1
    assert len(sheet.conditional_formatting) == 1
    assert sheet.row_dimensions[3].hidden is True
    assert sheet.column_dimensions['D'].hidden is True


def test_chart_and_image_parts_survive(tmp_path):
    path = tmp_path / 'chart.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Data'
    sheet.append(['Category', 'Value'])
    sheet.append(['A', 3])
    sheet.append(['B', 7])
    chart = BarChart()
    chart.add_data(Reference(sheet, min_col=2, min_row=1, max_row=3), titles_from_data=True)
    chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=3))
    sheet.add_chart(chart, 'D2')
    image = PILImage.new('RGB', (10, 10), 'white')
    buffer = io.BytesIO()
    image.save(buffer, format='PNG')
    buffer.seek(0)
    picture = XLImage(buffer)
    sheet.add_image(picture, 'D20')
    workbook.save(path)

    before = zip_entries(path)
    code, saved = save_edits(path, [
        {'sheet': 'Data', 'ref': 'B2', 'text': '4', 'kind': 'number'},
    ])
    assert code == 0, saved
    after = zip_entries(path)
    for name, data in before.items():
        if name.startswith('xl/worksheets/'):
            continue
        assert after[name] == data, f'{name} changed unexpectedly'
    assert any(name.startswith('xl/charts/') for name in after)
    assert any(name.startswith('xl/media/') for name in after)
    assert load_workbook(path)['Data']['B2'].value == 4


def test_large_sheet_truncates_and_edits_visible_rows(tmp_path):
    path = tmp_path / 'large.xlsx'
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet('Data')
    for index in range(600):
        sheet.append(['row-%d' % index, index, index * 2])
    workbook.save(path)

    code, payload = run_cli('read', path)
    assert code == 0
    data = next(sheet for sheet in payload['workbook']['sheets'] if sheet['name'] == 'Data')
    assert data['truncated'] is True
    assert data['rowCount'] == 400
    assert data['totalRows'] == 600
    assert cell_by_ref(payload, 'Data', 'A1')['text'] == 'row-0'

    code, saved = save_edits(path, [
        {'sheet': 'Data', 'ref': 'B1', 'text': '99', 'kind': 'number'},
    ])
    assert code == 0, saved
    assert load_workbook(path)['Data']['B1'].value == 99
    assert load_workbook(path)['Data']['B600'].value == 599

    code, refused = save_edits(path, [
        {'sheet': 'Data', 'ref': 'B500', 'text': '1', 'kind': 'number'},
    ])
    assert code == 2
    assert refused['error']['code'] == 'outside-view'


def test_protected_sheet_is_read_only(tmp_path):
    path = tmp_path / 'protected.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Data'
    sheet['A1'] = 'locked'
    sheet.protection.sheet = True
    workbook.save(path)

    code, payload = run_cli('read', path)
    assert code == 0
    cell = cell_by_ref(payload, 'Data', 'A1')
    assert cell['editable'] is False
    assert cell['reason'] == 'sheet-protected'
    data = next(sheet for sheet in payload['workbook']['sheets'] if sheet['name'] == 'Data')
    assert data['protected'] is True

    code, refused = save_edits(path, [
        {'sheet': 'Data', 'ref': 'A1', 'text': 'changed', 'kind': 'text'},
    ])
    assert code == 2
    assert refused['error']['code'] == 'sheet-protected'


def test_numeric_formats_are_editable_and_date_boolean_are_not(tmp_path):
    xlsxwriter = __import__('xlsxwriter')
    path = tmp_path / 'formats.xlsx'
    workbook = xlsxwriter.Workbook(str(path))
    sheet = workbook.add_worksheet('Data')
    sheet.write_number(0, 0, 0.25, workbook.add_format({'num_format': '0.0%'}))
    sheet.write_number(0, 1, 1234.5, workbook.add_format({'num_format': '$#,##0.00'}))
    sheet.write_datetime(0, 2, datetime(2026, 12, 11), workbook.add_format({'num_format': 'yyyy-mm-dd'}))
    sheet.write_boolean(0, 3, True)
    sheet.write_string(0, 4, 'plain')
    workbook.close()

    code, payload = run_cli('read', path)
    assert code == 0
    assert cell_by_ref(payload, 'Data', 'A1')['editable'] is True
    assert cell_by_ref(payload, 'Data', 'A1')['kind'] == 'number'
    assert cell_by_ref(payload, 'Data', 'B1')['editable'] is True
    assert cell_by_ref(payload, 'Data', 'C1')['reason'] == 'date-cell'
    assert cell_by_ref(payload, 'Data', 'D1')['reason'] == 'unsupported-type'
    assert cell_by_ref(payload, 'Data', 'E1')['editable'] is True
