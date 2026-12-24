"""Template generator tests; need XlsxWriter from tools/requirements-build.txt."""
import html
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_template  # noqa: E402
import workbook_layout as layout  # noqa: E402
from check_config import logical_lines  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
COMMIT = 'a' * 40


def parts(path: Path) -> dict[str, str]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode('utf-8') for n in z.namelist() if n.endswith(('.xml', '.rels'))}


class Template(unittest.TestCase):
    def build(self, build: str) -> dict[str, str]:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / f'{build}.xlsx'
            self.assertEqual(build_template.main(['--build', build, '--commit', COMMIT, '--output', str(out)]), 0)
            return parts(out)

    def test_sheets_code_names_and_names(self) -> None:
        for build in layout.BUILDS:
            xml = self.build(build)
            book = xml['xl/workbook.xml']
            self.assertEqual(re.findall(r'<sheet name="([^"]+)"', book), [s.tab for s in layout.sheets_for(build)])
            self.assertIn('codeName="ThisWorkbook"', book)
            code_names = [re.search(r'codeName="([^"]+)"', xml[f'xl/worksheets/sheet{i}.xml']).group(1)  # type: ignore[union-attr]
                          for i in range(1, len(layout.sheets_for(build)) + 1)]
            self.assertEqual(code_names, [s.code_name for s in layout.sheets_for(build)])
            names = re.findall(r'<definedName name="([^"]+)"', book)
            self.assertEqual(sorted(names), sorted(layout.defined_names(build)))
            self.assertNotIn('hidden=', book)
            self.assertFalse([p for p in xml if 'vbaProject' in p or 'externalLink' in p])
            self.assertIn(COMMIT, xml['xl/sharedStrings.xml'])

    def test_tables_share_a_row_and_do_not_overlap(self) -> None:
        book = self.build(layout.TEST)['xl/workbook.xml']
        cells = dict(re.findall(r'<definedName name="([^"]+)">([^<]+)<', book))
        for sheet in layout.SHEETS:
            refs = [cells[t.name] for t in sheet.tables]
            self.assertEqual(len({re.sub(r'\$[A-Z]+\$', '', r) for r in refs}), min(len(refs), 1))

    def test_input_cells_are_text(self) -> None:
        # W11: a setting or control-total cell keeps what is typed, in the file format.
        xml = self.build(layout.TEST)
        book = xml['xl/workbook.xml']
        cells = dict(re.findall(r'<definedName name="([^"]+)">([^<]+)<', book))
        styles = xml['xl/styles.xml']
        codes = {'49': '@', **dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))}
        formats = [codes.get(i, i) for i in re.findall(r'<xf numFmtId="(\d+)"', styles.split('<cellXfs')[1])]
        tabs = [s.tab for s in layout.sheets_for(layout.TEST)]

        def number_format(ref: str, row_offset: int = 0) -> str:
            sheet, col, row = re.fullmatch(r"'?([^'!]+)'?!\$([A-Z]+)\$(\d+)", ref).groups()  # type: ignore[union-attr]
            cell = f'{col}{int(row) + row_offset}'
            part = xml[f'xl/worksheets/sheet{tabs.index(sheet) + 1}.xml']
            style = re.search(rf'<c r="{cell}" s="(\d+)"', part).group(1)  # type: ignore[union-attr]
            return str(formats[int(style)])

        self.assertEqual(number_format(cells['cfg_data_window_start']), '@')
        self.assertEqual(number_format(cells['cfg_currency_allowlist']), '@')
        self.assertEqual(number_format(cells['Controls_Totals'], 1), '@')

    def test_every_sheet_has_a_note_and_a_navigation_section(self) -> None:
        tabs = [s.tab for s in layout.SHEETS]
        self.assertEqual([tab for *_, section in build_template.NAV_SECTIONS for tab in section], tabs)
        self.assertEqual(sorted(build_template.NOTES), sorted(tabs))
        xml = self.build(layout.TEST)
        strings = re.findall(r'<t[^>]*>([^<]*)</t>', xml['xl/sharedStrings.xml'])
        for i, tab in enumerate(tabs, start=1):
            note = re.search(r'<c r="C3" s="\d+" t="s"><v>(\d+)</v>', xml[f'xl/worksheets/sheet{i}.xml'])
            self.assertIsNotNone(note, tab)
            self.assertEqual(html.unescape(strings[int(note.group(1))]), build_template.NOTES[tab])  # type: ignore[union-attr]

    def test_navigation_bar_links_every_other_sheet_of_the_build(self) -> None:
        for build in layout.BUILDS:
            xml = self.build(build)
            tabs = [s.tab for s in layout.sheets_for(build)]
            for i, tab in enumerate(tabs, start=1):
                drawing = re.search(r'Target="\.\./drawings/(drawing\d+\.xml)"', xml[f'xl/worksheets/_rels/sheet{i}.xml.rels'])
                rels = xml[f'xl/drawings/_rels/{drawing.group(1)}.rels']  # type: ignore[union-attr]
                targets = re.findall(r'Target="#\'([^\']+)\'!A1"', rels)
                self.assertEqual(targets, [t for t in tabs if t != tab], (build, tab))
                # The current sheet is drawn but not linked.
                self.assertIn(f'>  {tab}<', xml[f'xl/drawings/{drawing.group(1)}'])  # type: ignore[union-attr]
            readme = re.findall(r'<hyperlink ref="C\d+" location="\'([^\']+)\'!A1"', xml['xl/worksheets/sheet1.xml'])
            self.assertEqual(readme, tabs[1:], build)

    def test_panes_are_frozen_down_to_the_table_headers(self) -> None:
        xml = self.build(layout.TEST)
        cells = dict(re.findall(r'<definedName name="([^"]+)">([^<]+)<', xml['xl/workbook.xml']))
        for i, sheet in enumerate(layout.SHEETS, start=1):
            pane = re.search(r'<pane xSplit="(\d+)" ySplit="(\d+)"[^>]*state="frozen"', xml[f'xl/worksheets/sheet{i}.xml'])
            self.assertIsNotNone(pane, sheet.tab)
            header = int(cells[sheet.tables[0].name].rsplit('$', 1)[1]) if sheet.tables else 3
            self.assertEqual(pane.groups(), ('2', str(header)), sheet.tab)  # type: ignore[union-attr]

    def test_output_location_is_checked(self) -> None:
        with self.assertRaises(SystemExit):
            build_template.check_output(ROOT / 'template.xlsx', False)
        with self.assertRaises(SystemExit):
            build_template.check_output(ROOT / 'build' / 'template.xlsm', False)
        self.assertEqual(build_template.check_output(ROOT / 'build' / 't.xlsx', False), ROOT / 'build' / 't.xlsx')
        with self.assertRaises(SystemExit):
            build_template.main(['--build', 'test', '--commit', 'HEAD', '--output', '/tmp/x.xlsx'])

    def test_build_requirement_is_pinned_in_both_files(self) -> None:
        # Each requirement is one logical line: the exact pin and its hashes.
        build = logical_lines((ROOT / 'tools/requirements-build.txt').read_text(encoding='utf-8'))
        quality = logical_lines((ROOT / 'tools/requirements-quality-ci.txt').read_text(encoding='utf-8'))
        self.assertTrue(build and all('==' in line and '--hash=sha256:' in line for line in build))
        self.assertTrue(set(build) <= set(quality))


if __name__ == '__main__':
    unittest.main()
