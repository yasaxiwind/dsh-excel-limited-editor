"""Unlimited-mode cell edits: formulas, dates, booleans and rich text."""

import zipfile

from openpyxl import load_workbook

from conftest import cell_by_ref, run_cli, save_edits_mode, sample_workbook


def test_unrestricted_formula_edit_marks_full_calc(sample_workbook):
    code, payload = save_edits_mode(sample_workbook, [
        {'sheet': 'Data', 'ref': 'C1', 'text': '=B1*3', 'kind': 'formula'},
    ], 'unrestricted')
    assert code == 0, payload

    workbook = load_workbook(sample_workbook)
    assert workbook['Data']['C1'].value == '=B1*3'
    with zipfile.ZipFile(sample_workbook) as archive:
        workbook_xml = archive.read('xl/workbook.xml').decode('utf-8')
    assert 'fullCalcOnLoad="1"' in workbook_xml

    code, read = run_cli('read', sample_workbook)
    assert code == 0
    cell = cell_by_ref(read, 'Data', 'C1')
    assert cell['type'] == 'formula'
    assert cell['unrestricted'] is True
    assert cell['editText'] == '=B1*3'


def test_restricted_mode_still_refuses_formula(sample_workbook):
    code, payload = save_edits_mode(sample_workbook, [
        {'sheet': 'Data', 'ref': 'C1', 'text': '=B1*3', 'kind': 'formula'},
    ], 'restricted')
    assert code == 2
    assert payload['error']['code'] == 'formula'


def test_unrestricted_edits_date_and_boolean(sample_workbook):
    code, payload = save_edits_mode(sample_workbook, [
        {'sheet': 'Data', 'ref': 'A3', 'text': '2026-12-12', 'kind': 'date'},
    ], 'unrestricted')
    assert code == 0, payload
    workbook = load_workbook(sample_workbook)
    assert workbook['Data']['A3'].value.date().isoformat() == '2026-12-12'
    assert workbook['Data']['A3'].number_format == 'yyyy-mm-dd'

    xlsxwriter = __import__('xlsxwriter')
    path = sample_workbook.parent / 'boolean.xlsx'
    writer = xlsxwriter.Workbook(str(path))
    sheet = writer.add_worksheet('Data')
    sheet.write_boolean(0, 0, True)
    writer.close()
    code, payload = save_edits_mode(path, [
        {'sheet': 'Data', 'ref': 'A1', 'text': 'FALSE', 'kind': 'boolean'},
    ], 'unrestricted')
    assert code == 0, payload
    assert load_workbook(path)['Data']['A1'].value is False


def test_unrestricted_flattens_rich_text(sample_workbook):
    code, payload = save_edits_mode(sample_workbook, [
        {'sheet': 'Data', 'ref': 'A5', 'text': 'plain now', 'kind': 'text'},
    ], 'unrestricted')
    assert code == 0, payload
    assert load_workbook(sample_workbook)['Data']['A5'].value == 'plain now'


def test_unrestricted_still_refuses_merged_non_anchor(sample_workbook):
    code, payload = save_edits_mode(sample_workbook, [
        {'sheet': 'Data', 'ref': 'B2', 'text': 'x', 'kind': 'text'},
    ], 'unrestricted')
    assert code == 2
    assert payload['error']['code'] == 'empty-cell'


def test_unrestricted_still_refuses_protected_sheet(tmp_path):
    from openpyxl import Workbook

    path = tmp_path / 'protected.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Data'
    sheet['A1'] = 'locked'
    sheet.protection.sheet = True
    workbook.save(path)
    code, payload = save_edits_mode(path, [
        {'sheet': 'Data', 'ref': 'A1', 'text': 'changed', 'kind': 'text'},
    ], 'unrestricted')
    assert code == 2
    assert payload['error']['code'] == 'sheet-protected'
