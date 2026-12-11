"""Contract tests for the surgical XLSX cell sidecar."""

import zipfile

from openpyxl import load_workbook

from conftest import cell_by_ref, run_cli, save_as, save_edits


def test_read_reports_cells_and_limits(sample_workbook):
    code, payload = run_cli('read', sample_workbook)
    assert code == 0
    assert [sheet['name'] for sheet in payload['workbook']['sheets']] == ['Data', 'Second']
    assert payload['workbook']['active'] == 0
    assert payload['stats']['hasFormula'] is True

    a1 = cell_by_ref(payload, 'Data', 'A1')
    assert a1['text'] == 'Hello'
    assert a1['editable'] is True
    assert a1['style']['bold'] is True
    assert a1['style']['color'] == '#C0392B'
    assert a1['style']['fill'] == '#FFF2CC'

    assert cell_by_ref(payload, 'Data', 'B1')['kind'] == 'number'
    formula = cell_by_ref(payload, 'Data', 'C1')
    assert formula['reason'] == 'formula'
    assert formula['editable'] is False
    assert formula['formula'] == 'B1*2'

    merged = cell_by_ref(payload, 'Data', 'A2')
    assert merged['merged'] is True
    assert merged['editable'] is True

    date_cell = cell_by_ref(payload, 'Data', 'A3')
    assert date_cell['reason'] == 'date-cell'
    assert date_cell['text'] == '2026-12-11'

    rich = cell_by_ref(payload, 'Data', 'A5')
    assert rich['reason'] == 'rich-text'
    assert rich['editable'] is False

    aligned = cell_by_ref(payload, 'Data', 'A6')
    assert aligned['style']['align'] == 'center'

    data = next(sheet for sheet in payload['workbook']['sheets'] if sheet['name'] == 'Data')
    assert data['hiddenRows'] == [6]
    assert data['widths']['1'] == 22


def test_save_edits_preserves_everything_else(sample_workbook):
    with zipfile.ZipFile(sample_workbook) as archive:
        before = {info.filename: archive.read(info.filename) for info in archive.infolist()}

    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'A1', 'text': 'Hello edited', 'kind': 'text'},
        {'sheet': 'Data', 'ref': 'B1', 'text': '43.5', 'kind': 'number'},
    ])
    assert code == 0, payload
    assert payload['applied'] == ['A1', 'B1']
    assert payload['changed'][0]['before'] == 'Hello'
    assert payload['changed'][0]['after'] == 'Hello edited'

    workbook = load_workbook(sample_workbook)
    sheet = workbook['Data']
    assert sheet['A1'].value == 'Hello edited'
    assert sheet['A1'].font.bold is True
    assert sheet['A1'].font.color.rgb == '00C0392B'
    assert sheet['A1'].fill.fgColor.rgb == '00FFF2CC'
    assert sheet['B1'].value == 43.5
    assert sheet['C1'].value == '=B1*2'
    assert str(list(sheet.merged_cells.ranges)[0]) == 'A2:B2'
    assert sheet['A3'].value.date().isoformat() == '2026-12-11'
    assert sheet['A4'].value == 'tail'
    assert workbook['Second']['A1'].value == 'other sheet'

    with zipfile.ZipFile(sample_workbook) as archive:
        after = {info.filename: archive.read(info.filename) for info in archive.infolist()}
    changed_sheet = next(name for name in after if name.startswith('xl/worksheets/sheet'))
    for name in before:
        if name == changed_sheet:
            continue
        assert before[name] == after[name], f'{name} changed unexpectedly'
    if 'xl/sharedStrings.xml' in before:
        assert before['xl/sharedStrings.xml'] == after['xl/sharedStrings.xml']


def test_clearing_a_cell_keeps_its_style(sample_workbook):
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'A6', 'text': '', 'kind': 'text'},
    ])
    assert code == 0, payload
    sheet = load_workbook(sample_workbook)['Data']
    assert sheet['A6'].value is None
    assert sheet['A6'].alignment.horizontal == 'center'


def test_save_as_writes_a_copy(sample_workbook, tmp_path):
    target = tmp_path / 'copy.xlsx'
    code, payload = save_as(sample_workbook, target, [
        {'sheet': 'Second', 'ref': 'A1', 'text': 'copied', 'kind': 'text'},
    ])
    assert code == 0, payload
    assert payload['target'] == str(target)
    assert load_workbook(target)['Second']['A1'].value == 'copied'
    assert load_workbook(sample_workbook)['Second']['A1'].value == 'other sheet'


def test_save_as_refuses_an_existing_target(sample_workbook, tmp_path):
    target = tmp_path / 'exists.xlsx'
    target.write_bytes(b'not overwritten')
    code, payload = save_as(sample_workbook, target, [
        {'sheet': 'Data', 'ref': 'A1', 'text': 'x', 'kind': 'text'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'target-exists'
    assert target.read_bytes() == b'not overwritten'


def test_formula_cells_are_refused(sample_workbook):
    before = sample_workbook.read_bytes()
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'C1', 'text': '5', 'kind': 'number'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'formula'
    assert sample_workbook.read_bytes() == before


def test_date_cells_are_refused(sample_workbook):
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'A3', 'text': '2026-12-12', 'kind': 'text'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'date-cell'


def test_rich_text_cells_are_refused(sample_workbook):
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'A5', 'text': 'plain', 'kind': 'text'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'rich-text'


def test_empty_cells_are_refused(sample_workbook):
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'D1', 'text': 'new', 'kind': 'text'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'empty-cell'


def test_invalid_number_is_refused(sample_workbook):
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'B1', 'text': 'not-a-number', 'kind': 'number'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'invalid-number'


def test_control_character_is_refused(sample_workbook):
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'A4', 'text': 'bad\u0001text', 'kind': 'text'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'control-character'


def test_unknown_sheet_is_refused(sample_workbook):
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Missing', 'ref': 'A1', 'text': 'x', 'kind': 'text'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'unknown-sheet'


def test_outside_view_is_refused(sample_workbook):
    code, payload = save_edits(sample_workbook, [
        {'sheet': 'Data', 'ref': 'ZZ999', 'text': 'x', 'kind': 'text'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'outside-view'


def test_shared_strings_are_rewritten_as_inline_strings(tmp_path):
    xlsxwriter = __import__('xlsxwriter')
    path = tmp_path / 'shared.xlsx'
    workbook = xlsxwriter.Workbook(str(path))
    sheet = workbook.add_worksheet('Data')
    sheet.write_string(0, 0, 'Shared text')
    sheet.write_number(0, 1, 5)
    sheet.write_formula(0, 2, '=B1*2')
    workbook.close()

    with zipfile.ZipFile(path) as archive:
        shared_before = archive.read('xl/sharedStrings.xml')
    code, payload = run_cli('read', path)
    assert code == 0
    assert cell_by_ref(payload, 'Data', 'A1')['text'] == 'Shared text'
    assert cell_by_ref(payload, 'Data', 'A1')['editable'] is True

    code, payload = save_edits(path, [
        {'sheet': 'Data', 'ref': 'A1', 'text': 'Inline now', 'kind': 'text'},
    ])
    assert code == 0, payload
    with zipfile.ZipFile(path) as archive:
        assert archive.read('xl/sharedStrings.xml') == shared_before
    assert load_workbook(path)['Data']['A1'].value == 'Inline now'


def test_xlsxwriter_rich_text_is_refused(tmp_path):
    xlsxwriter = __import__('xlsxwriter')
    path = tmp_path / 'rich.xlsx'
    workbook = xlsxwriter.Workbook(str(path))
    sheet = workbook.add_worksheet('Data')
    bold = workbook.add_format({'bold': True})
    sheet.write_rich_string(0, 0, 'bold', bold, ' plain')
    workbook.close()
    code, payload = save_edits(path, [
        {'sheet': 'Data', 'ref': 'A1', 'text': 'plain', 'kind': 'text'},
    ])
    assert code == 2
    assert payload['error']['code'] == 'rich-text'
