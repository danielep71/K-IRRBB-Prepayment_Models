"""Generate the macro-free workbook template of docs/WORKBOOK_CONTRACT.md.

The template is generated at build time and never committed (decision of
2026-10-21, #43). It holds the sheets, CodeNames, tables, settings and
defined names of the contract and no VBA; tools/Build-Workbook.ps1 imports
the components of one commit into it through Excel.

Usage: python tools/build_template.py --build test --commit FULL_SHA --output build/template.xlsx
Requires XlsxWriter, pinned in tools/requirements-build.txt.
"""
from __future__ import annotations

import argparse
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell
from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

sys.path.insert(0, str(Path(__file__).resolve().parent))
import workbook_layout as layout  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
IGNORED_OUTPUT_DIRS = ('build', 'out')
PRODUCT = 'K-IRRBB-Prepayment_Models'

# Visual identity of the K-SACCR template, used as a visual reference only (#19, #281); see docs/provenance.json.
BLACK, BAND, NAVY, BLUE, GOLD = '#000000', '#265A99', '#1F3864', '#2E75B6', '#FFC000'
YELLOW, GRID, GREY, AMBER = '#FFF2CC', '#BFBFBF', '#595959', '#7F6000'
NAV_FILL, NAV_TEXT, LINK = '#262626', '#D9D9D9', '#0563C1'
FONT = 'Aptos'
FIRST_COL = 2           # column C; column A holds the navigation bar, column B is a spacer
NOTE_ROW = 2            # row 3
STATUS_ROW = 3          # row 4
FIRST_TABLE_ROW = 5     # row 6
LAST_BAND_COL = 27      # column AB
INPUT_ROWS = 20
ROW_HEIGHTS = {0: 24, 1: 26.1, NOTE_ROW: 30}
HEADER_HEIGHT = 30

# Navigation bar: sections in tab order, each with its tab colour and the colour of its marks.
NAV_SECTIONS = (
    ('START', NAVY, '#8FAADC', ('README',)),
    ('INPUTS', '#BF9000', '#BF9000', ('Settings', 'Assumptions', 'Scenarios', 'Controls')),
    ('STAGING', '#7030A0', '#7030A0', ('Import',)),
    ('CHECKS', BLUE, BLUE, ('Findings', 'Reconciliation')),
    ('MODEL', BLUE, BLUE, ('Parameters', 'Calibration', 'Backtest')),
    ('OUTPUTS', BLUE, BLUE, ('CashFlows', 'EVE', 'Gap', 'Measures')),
    ('RUN', BLUE, BLUE, ('Log',)),
    ('TESTS', '#548235', '#548235', ('Tests',)),
)
NAV_X, NAV_TOP, NAV_WIDTH, NAV_MARK = 6, 6, 118, 3      # pixels
NAV_LABEL, NAV_ITEM, NAV_STEP, NAV_GAP = 17, 21, 23, 7   # pixels

# Row 3 of each sheet: what it holds.
NOTES = {
    'README': 'Start here: what this workbook holds, where its rules are written and which commit it was built from.',
    'Settings': 'Run and optimiser settings, read through the cfg_ names. Type each value as text in the format the '
                'contract gives; dropdowns list the allowed codes.',
    'Assumptions': 'Behavioural assumptions per segment: margin, ramp, burnout and seasonality, with a note on '
                   'their source.',
    'Scenarios': 'Shock sizes per currency and user-defined shocks.',
    'Controls': 'Optional control totals, compared with the imported data on Reconciliation.',
    'Import': 'Lineage of the accepted dataset and the outcome of the last import. Written by the toolkit.',
    'Findings': 'Errors and warnings of the last import or run. Written by the toolkit.',
    'Reconciliation': 'Totals per month end, segment and currency, and their comparison with the control totals. '
                      'Written by the toolkit.',
    'Parameters': 'Immutable parameter sets: each calibration appends, nothing is overwritten.',
    'Calibration': 'PM0 and PM1 fit diagnostics: optimiser outcome, buckets and residuals.',
    'Backtest': 'Out-of-time scores and the V3 outcome per segment and currency.',
    'CashFlows': 'Projected cash flows, SMM and CPR by month.',
    'EVE': 'PV and \u0394EVE per scenario, the worst case, the Tier 1 ratio and its indicator.',
    'Gap': 'Repricing gap in the 19 buckets.',
    'Measures': 'Weighted average repricing time, effective duration and projected CPR.',
    'Log': 'One row per operation; the Run_ cells show the last one.',
    'Tests': 'Harness case table of the test build; absent from the production build.',
}

README_SECTIONS = (
    ('About this workbook', (
        ('Purpose', 'Loan prepayment workbook built from the exported VBA source of one commit.'),
        ('Layout', 'docs/WORKBOOK_CONTRACT.md. Data and models: docs/methodology/.'),
        ('Input files', 'Input files are read from CSV and never stored on worksheets.'),
        ('Validation', 'Nothing in this workbook is validated unless an Excel evidence record for its build '
                       'commit says so.'),
    )),
)


class Styles:
    def __init__(self, wb: Workbook) -> None:
        base = {'font_name': FONT, 'font_size': 9, 'valign': 'vcenter'}
        self.nav_column = wb.add_format({'bg_color': BLACK})
        self.band1 = wb.add_format({**base, 'font_size': 14, 'font_color': GOLD, 'bg_color': BLACK})
        self.band2 = wb.add_format({**base, 'bold': True, 'font_size': 18, 'font_color': 'white',
                                    'bg_color': BAND})
        self.text = wb.add_format(base)
        self.note = wb.add_format({**base, 'font_color': GREY})
        self.sheet_note = wb.add_format({**base, 'italic': True, 'font_size': 10, 'font_color': GREY})
        self.section = wb.add_format({**base, 'bold': True, 'font_size': 12, 'font_color': NAVY})
        self.readme_section = wb.add_format({**base, 'bold': True, 'font_size': 14, 'font_color': NAVY,
                                             'bottom': 2, 'bottom_color': NAVY})
        self.status = wb.add_format({**base, 'italic': True, 'font_size': 10, 'font_color': AMBER})
        self.label = wb.add_format({**base, 'bold': True, 'font_size': 10})
        border = {'border': 1, 'border_color': GRID}
        self.header = wb.add_format({**base, **border, 'bold': True, 'font_size': 11, 'font_color': 'white',
                                     'bg_color': NAVY, 'text_wrap': True})
        # Input cells are Text, so a typed date or amount stays the exact text of the file format (W11).
        self.input = wb.add_format({**base, **border, 'bg_color': YELLOW, 'locked': False, 'num_format': '@'})
        self.cell = wb.add_format({**base, **border})
        # README rows: thin outer and dashed inner borders, as the K-SACCR README.
        # A label that links to a sheet is blue and underlined.
        self.readme: dict[tuple[str, bool, bool], Any] = {}
        kinds: dict[str, dict[str, Any]] = {'label': {'bold': True, 'font_size': 10, 'left': 1},
                 'link': {'bold': True, 'font_size': 10, 'left': 1, 'font_color': LINK, 'underline': 1},
                 'text': {'left': 3, 'right': 1}}
        for kind, extra in kinds.items():
            for first in (True, False):
                for last in (True, False):
                    self.readme[kind, first, last] = wb.add_format({
                        **base, 'text_wrap': True, 'border_color': GRID, **extra,
                        'top': 1 if first else 3, 'bottom': 1 if last else 3})


def check_output(path: Path, force: bool) -> Path:
    """Refuse an output inside the checkout unless it is in an ignored build folder."""
    path = path.resolve()
    if path.suffix != '.xlsx':
        raise SystemExit(f'output must end in .xlsx: {path}')
    if path.is_relative_to(ROOT):
        top = path.relative_to(ROOT).parts[0]
        if top not in IGNORED_OUTPUT_DIRS:
            raise SystemExit(f'output inside the checkout must be under {IGNORED_OUTPUT_DIRS}: {path}')
    if path.exists() and not force:
        raise SystemExit(f'{path} exists; pass --force to replace it')
    return path


def section_of(tab: str) -> tuple[str, str, str]:
    """Navigation section of a tab: its label, tab colour and mark colour."""
    for label, colour, mark, tabs in NAV_SECTIONS:
        if tab in tabs:
            return label, colour, mark
    raise ValueError(f'{tab} is in no navigation section')


def nav_bar(ws: Worksheet, current: str, tabs: list[str]) -> None:
    """Draw the navigation bar in column A: one linked text box per sheet of the build, under its section."""
    plain = {'none': True}
    y = NAV_TOP
    for label, _, mark, section_tabs in NAV_SECTIONS:
        present = [tab for tab in section_tabs if tab in tabs]
        if not present:
            continue
        if y > NAV_TOP:
            y += NAV_GAP
        ws.insert_textbox(0, 0, label, {
            'x_offset': NAV_X, 'y_offset': y, 'width': NAV_WIDTH, 'height': NAV_LABEL, 'object_position': 3,
            'fill': plain, 'line': plain, 'align': {'vertical': 'middle'}, 'decorative': True,
            'font': {'name': FONT, 'size': 7, 'bold': True, 'color': GOLD}})
        y += NAV_LABEL
        for tab in present:
            is_current = tab == current
            item = {
                'x_offset': NAV_X, 'y_offset': y, 'width': NAV_WIDTH, 'height': NAV_ITEM, 'object_position': 3,
                'fill': {'color': BAND if is_current else NAV_FILL}, 'line': plain,
                'align': {'vertical': 'middle'},
                'font': {'name': FONT, 'size': 9, 'bold': is_current, 'color': 'white' if is_current else NAV_TEXT}}
            if is_current:
                item['decorative'] = True
            else:
                item.update({'url': f"internal:'{tab}'!A1", 'tip': f'Go to {tab}', 'description': f'Go to {tab}'})
            ws.insert_textbox(0, 0, f'  {tab}', item)
            ws.insert_textbox(0, 0, '', {
                'x_offset': NAV_X, 'y_offset': y, 'width': NAV_MARK, 'height': NAV_ITEM, 'object_position': 3,
                'fill': {'color': GOLD if is_current else mark}, 'line': plain, 'decorative': True})
            y += NAV_STEP


def scaffold(wb: Workbook, st: Styles, sheet: layout.Sheet, tabs: list[str]) -> Worksheet:
    ws = wb.add_worksheet(sheet.tab)
    ws.set_vba_name(sheet.code_name)
    ws.set_tab_color(section_of(sheet.tab)[1])
    ws.hide_gridlines(2)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)
    # Column formats, not cell formats, so the used range the VBA reads does not grow.
    ws.set_column(0, 0, 18, st.nav_column)
    ws.set_column(1, 1, 2)
    ws.set_column(FIRST_COL, LAST_BAND_COL, 16)
    for row, height in ROW_HEIGHTS.items():
        ws.set_row(row, height)
    for col in range(1, LAST_BAND_COL + 1):
        ws.write_blank(0, col, None, st.band1)
        ws.write_blank(1, col, None, st.band2)
    ws.write(0, FIRST_COL, PRODUCT, st.band1)
    ws.write(1, FIRST_COL, sheet.tab, st.band2)
    ws.write(NOTE_ROW, FIRST_COL, NOTES[sheet.tab], st.sheet_note)
    if sheet.has_status:
        ws.write(STATUS_ROW, FIRST_COL, 'STALE: no run yet', st.status)
        wb.define_name(f'{sheet.tab}_Status', f"='{sheet.tab}'!{xl_rowcol_to_cell(STATUS_ROW, FIRST_COL, True, True)}")
    nav_bar(ws, sheet.tab, tabs)
    return ws


def write_table(wb: Workbook, st: Styles, ws: Worksheet, sheet: layout.Sheet, table: layout.Table,
                row: int, col: int) -> int:
    """Write a table's title and headers at (row, col); return the first column after its gap."""
    ws.write(row, col, table.name, st.section)
    row += 1
    ws.set_row(row, HEADER_HEIGHT)
    for i, header in enumerate(table.headers):
        ws.write(row, col + i, header, st.header)
    wb.define_name(table.name, f"='{sheet.tab}'!{xl_rowcol_to_cell(row, col, True, True)}")
    body = list(table.rows)
    if sheet.role == 'Input':
        body += [()] * max(INPUT_ROWS - len(body), 0)
    for offset, values in enumerate(body, start=1):
        for i in range(len(table.headers)):
            value = values[i] if i < len(values) else None
            ws.write(row + offset, col + i, value, st.cell if i < len(values) else st.input)
    return col + len(table.headers) + 1


def write_settings(wb: Workbook, st: Styles, ws: Worksheet, name: str,
                   settings: tuple[layout.Setting, ...], row: int, col: int) -> int:
    """Write a settings table at (row, col); return the first column after its gap."""
    ws.write(row, col, name, st.section)
    row += 1
    ws.set_row(row, HEADER_HEIGHT)
    for i, header in enumerate(layout.SETTING_HEADERS):
        ws.write(row, col + i, header, st.header)
    ws.set_column(col, col, 26)
    ws.set_column(col + 1, col + 1, 64)
    ws.set_column(col + 4, col + 4, 28)
    wb.define_name(name, f"='Settings'!{xl_rowcol_to_cell(row, col, True, True)}")
    for setting in settings:
        row += 1
        ws.write(row, col, setting.code, st.label)
        ws.write(row, col + 1, setting.description, st.text)
        ws.write_string(row, col + 2, setting.default, st.input)
        ws.write(row, col + 3, setting.unit, st.text)
        ws.write(row, col + 4, setting.contract, st.note)
        wb.define_name(f'cfg_{setting.code}', f"='Settings'!{xl_rowcol_to_cell(row, col + 2, True, True)}")
        if setting.choices:
            ws.data_validation(row, col + 2, row, col + 2, {'validate': 'list', 'source': list(setting.choices)})
    return col + len(layout.SETTING_HEADERS) + 1


def write_run_state(wb: Workbook, st: Styles, ws: Worksheet, row: int) -> int:
    for name in layout.RUN_NAMES:
        ws.write(row, FIRST_COL, name, st.label)
        ws.write_blank(row, FIRST_COL + 1, None, st.cell)
        wb.define_name(name, f"='Log'!{xl_rowcol_to_cell(row, FIRST_COL + 1, True, True)}")
        row += 1
    return row + 1


def write_readme_rows(ws: Worksheet, st: Styles, row: int, title: str,
                      rows: tuple[tuple[str, str], ...], links: bool = False) -> int:
    """Write a README section: a title, then label and description rows; return the row after a gap.

    With links, each label is a sheet name and links to that sheet.
    """
    ws.write(row, FIRST_COL, title, st.readme_section)
    ws.write_blank(row, FIRST_COL + 1, None, st.readme_section)
    for i, (label, text) in enumerate(rows):
        first, last = i == 0, i == len(rows) - 1
        if links:
            ws.write_url(row + 1 + i, FIRST_COL, f"internal:'{label}'!A1", st.readme['link', first, last],
                         string=label, tip=f'Go to {label}')
        else:
            ws.write_string(row + 1 + i, FIRST_COL, label, st.readme['label', first, last])
        ws.write_string(row + 1 + i, FIRST_COL + 1, text, st.readme['text', first, last])
    return row + len(rows) + 2


def write_readme(wb: Workbook, st: Styles, ws: Worksheet, build: str, commit: str, tabs: list[str]) -> None:
    ws.set_column(FIRST_COL, FIRST_COL, 24)
    ws.set_column(FIRST_COL + 1, FIRST_COL + 1, 100)
    row = FIRST_TABLE_ROW
    for title, rows in README_SECTIONS:
        row = write_readme_rows(ws, st, row, title, rows)
    row = write_readme_rows(ws, st, row, 'Sheets', tuple((tab, NOTES[tab]) for tab in tabs[1:]), links=True)
    write_readme_rows(ws, st, row, 'Build', (('Build commit', commit), ('Build', build)))
    wb.define_name('Build_Commit', f"='README'!{xl_rowcol_to_cell(row + 1, FIRST_COL + 1, True, True)}")


def build(build: str, commit: str, output: Path) -> None:
    wb = xlsxwriter.Workbook(str(output))
    wb.set_vba_name('ThisWorkbook')
    wb.set_properties({'title': PRODUCT, 'comments': f'{build} build template for commit {commit}',
                       'created': datetime(2000, 1, 1)})
    st = Styles(wb)
    tabs = [s.tab for s in layout.sheets_for(build)]
    for sheet in layout.sheets_for(build):
        ws = scaffold(wb, st, sheet, tabs)
        row = FIRST_TABLE_ROW
        if sheet.tab == 'README':
            write_readme(wb, st, ws, build, commit, tabs)
            ws.freeze_panes(NOTE_ROW + 1, FIRST_COL)
            continue
        # Tables of a sheet share a top row and sit side by side, so each can grow downward.
        col = FIRST_COL
        if sheet.tab == 'Settings':
            col = write_settings(wb, st, ws, 'Settings_Run', layout.RUN_SETTINGS, row, col)
            write_settings(wb, st, ws, 'Settings_Optimiser', layout.OPTIMISER_SETTINGS, row, col)
        else:
            if sheet.tab == 'Log':
                row = write_run_state(wb, st, ws, row)
            for table in sheet.tables:
                col = write_table(wb, st, ws, sheet, table, row, col)
        # Freeze the navigation columns and every row down to the table headers.
        ws.freeze_panes(row + 2, FIRST_COL)
    wb.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument('--build', choices=layout.BUILDS, required=True)
    parser.add_argument('--commit', required=True, help='full 40-character commit SHA of the build')
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--force', action='store_true')
    args = parser.parse_args(argv)
    if not re.fullmatch(r'[0-9a-f]{40}', args.commit):
        raise SystemExit('--commit must be a full 40-character lower-case SHA')
    output = check_output(args.output, args.force)
    output.parent.mkdir(parents=True, exist_ok=True)
    build(args.build, args.commit, output)
    print(f'Template written: {output} ({args.build}, {args.commit})')
    return 0


if __name__ == '__main__':
    sys.exit(main())
