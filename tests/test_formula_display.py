"""Display-only formula evaluation when a workbook has no cached results."""

from openpyxl import Workbook, load_workbook

from conftest import cell_by_ref, run_cli, save_edits_mode


def make_formula_sheet(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Data'
    sheet['A1'] = 2
    sheet['B1'] = 3
    sheet['C1'] = '=A1*B1'
    sheet['D1'] = '=SUM(A1:B1)'
    sheet['E1'] = '=ROUND(A1/B1,2)'
    sheet['F1'] = '=IF(A1<B1,"yes","no")'
    sheet['G1'] = '=1/0'
    sheet['H1'] = '=DATE(2026,12,11)'
    sheet['H1'].number_format = 'yyyy-mm-dd'
    workbook.save(path)


def test_formula_without_cache_shows_value_but_keeps_formula(tmp_path):
    path = tmp_path / 'formulas.xlsx'
    make_formula_sheet(path)
    code, payload = run_cli('read', path)
    assert code == 0
    values = {
        'C1': ('6', '=A1*B1'),
        'D1': ('5', '=SUM(A1:B1)'),
        'E1': ('0.67', '=ROUND(A1/B1,2)'),
        'F1': ('yes', '=IF(A1<B1,"yes","no")'),
        'G1': ('#DIV/0!', '=1/0'),
        'H1': ('2026-12-11', '=DATE(2026,12,11)'),
    }
    for ref, (display, formula) in values.items():
        cell = cell_by_ref(payload, 'Data', ref)
        assert cell['text'] == display, (ref, cell)
        assert cell['editText'] == formula
        assert cell['formula'] == formula[1:]
        assert cell['type'] == 'formula'
        assert cell['unrestricted'] is True
        assert cell['computed'] is True


def test_formula_save_returns_display_value(tmp_path):
    path = tmp_path / 'formulas.xlsx'
    make_formula_sheet(path)
    code, payload = save_edits_mode(path, [
        {'sheet': 'Data', 'ref': 'C1', 'text': '=A1*B1+10', 'kind': 'formula'},
    ], 'unrestricted')
    assert code == 0, payload
    changed = payload['changed'][0]
    assert changed['after'] == '=A1*B1+10'
    assert changed['afterDisplay'] == '16'
    assert load_workbook(path)['Data']['C1'].value == '=A1*B1+10'


def test_cross_sheet_formula_and_missing_sheet(tmp_path):
    path = tmp_path / 'cross.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Data'
    sheet['A1'] = 1
    sheet['B1'] = "='Other'!A1"
    sheet['C1'] = "='Missing'!A1"
    other = workbook.create_sheet('Other')
    other['A1'] = 5
    workbook.save(path)
    code, payload = run_cli('read', path)
    assert code == 0
    assert cell_by_ref(payload, 'Data', 'B1')['text'] == '5'
    assert cell_by_ref(payload, 'Data', 'B1')['editText'] == "='Other'!A1"
    missing = cell_by_ref(payload, 'Data', 'C1')
    assert missing['text'] == '#REF!'
    assert missing['editText'] == "='Missing'!A1"
