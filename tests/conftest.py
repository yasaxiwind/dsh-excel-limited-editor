"""Shared fixtures for the xlsx_cells CLI tests."""

import json
import os
import subprocess
import sys
from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Font, PatternFill

PLUGIN_ROOT = Path(__file__).resolve().parents[1]
SCRIPT = PLUGIN_ROOT / 'lib' / 'xlsx_cells.py'


def run_cli(command, path, stdin=None):
    """Run the CLI and return (exit code, parsed stdout JSON)."""
    env = dict(os.environ, PYTHONUTF8='1', PYTHONIOENCODING='utf-8')
    payload = None if stdin is None else stdin.encode('utf-8')
    completed = subprocess.run(
        [sys.executable, str(SCRIPT), command, str(path)],
        input=payload,
        capture_output=True,
        env=env,
        check=False,
    )
    stdout = completed.stdout.decode('utf-8').strip()
    assert stdout, f'no JSON on stdout (stderr: {completed.stderr.decode("utf-8", "replace")})'
    return completed.returncode, json.loads(stdout)


def save_edits(path, edits):
    return run_cli('save', path, json.dumps({'edits': edits}))


def save_edits_mode(path, edits, mode):
    return run_cli('save', path, json.dumps({'edits': edits, 'mode': mode}))


def save_as(path, target, edits, overwrite=False):
    return run_cli('save-as', path, json.dumps({
        'target': str(target),
        'edits': edits,
        'overwrite': overwrite,
    }))


def cell_by_ref(payload, sheet_name, ref):
    for sheet in payload['workbook']['sheets']:
        if sheet['name'] != sheet_name:
            continue
        for row in sheet['rows']:
            for cell in row:
                if cell and cell['ref'] == ref:
                    return cell
    raise AssertionError(f'{sheet_name}!{ref} not in payload')


@pytest.fixture
def sample_workbook(tmp_path):
    """A workbook with formatting, a formula, a merge, a date, rich text and two sheets."""
    path = tmp_path / 'sample.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Data'
    sheet['A1'] = 'Hello'
    sheet['A1'].font = Font(bold=True, color='C0392B')
    sheet['A1'].fill = PatternFill('solid', fgColor='FFF2CC')
    sheet['B1'] = 42
    sheet['C1'] = '=B1*2'
    sheet['A2'] = 'Merged title'
    sheet.merge_cells('A2:B2')
    sheet['A3'] = date(2026, 12, 11)
    sheet['A3'].number_format = 'yyyy-mm-dd'
    sheet['A4'] = 'tail'
    sheet['A5'] = CellRichText([TextBlock(InlineFont(b=True), 'bold'), TextBlock(InlineFont(), ' plain')])
    sheet['A6'] = 'aligned'
    sheet['A6'].alignment = Alignment(horizontal='center')
    sheet.column_dimensions['B'].width = 22
    sheet.row_dimensions[7].hidden = True
    sheet['A7'] = 'hidden row'
    second = workbook.create_sheet('Second')
    second['A1'] = 'other sheet'
    second['B2'] = 7
    workbook.save(path)
    return path


def reload_workbook(path):
    return load_workbook(path)
