"""Offline tests of the workbook layout and component tools; no Excel is used."""
import json
import re
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent))
import components  # noqa: E402
import vba_fixtures  # noqa: E402
import workbook_layout as layout  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
CONTRACT = (ROOT / 'docs/WORKBOOK_CONTRACT.md').read_text(encoding='utf-8')


def module(name: str, body: str = "Option Explicit\n") -> str:
    return f'Attribute VB_Name = "{name}"\n{body}'


VALID = {
    'src/core/CORE_Math.bas': module('CORE_Math'),
    'src/modules/PREPAY_Api.bas': module('PREPAY_Api'),
    'src/workbook/WB_Main.bas': module('WB_Main'),
    'tests/modules/TEST_Harness.bas': module('TEST_Harness'),
    'src/README.md': 'guide\n',
}


class LayoutMatchesContract(unittest.TestCase):
    def test_sheet_order_names_and_code_names(self) -> None:
        rows = re.findall(r'^\| (\d+) \| `([A-Za-z]+)` \| `(sh[A-Za-z]+)` \|', CONTRACT, re.M)
        self.assertEqual([(t, c) for _, t, c in rows], [(s.tab, s.code_name) for s in layout.SHEETS])
        self.assertEqual([int(n) for n, _, _ in rows], list(range(1, len(layout.SHEETS) + 1)))

    def test_every_table_and_setting_is_named_in_the_contract(self) -> None:
        for sheet in layout.SHEETS:
            for table in sheet.tables:
                self.assertIn(f'`{table.name}`', CONTRACT)
        settings_section = CONTRACT.split('### Settings', 1)[1].split('### Assumptions', 1)[0]
        for setting in layout.RUN_SETTINGS:
            self.assertIn(f'`{setting.code}`', settings_section)
        for name in layout.RUN_NAMES + ('Build_Commit',):
            self.assertIn(f'`{name}`', CONTRACT)

    def test_builds(self) -> None:
        self.assertNotIn('shTests', layout.document_modules(layout.PRODUCTION))
        self.assertIn('shTests', layout.document_modules(layout.TEST))
        self.assertEqual(layout.document_modules(layout.TEST)[0], 'ThisWorkbook')
        names = layout.defined_names(layout.TEST)
        self.assertEqual(len(names), len(set(names)), 'duplicate defined names')
        self.assertFalse([n for n in names if n.endswith('_Status') and n not in
                          {f'{s.tab}_Status' for s in layout.SHEETS} | {'Run_Status'}])
        with self.assertRaises(ValueError):
            layout.sheets_for('release')


class Collect(unittest.TestCase):
    def test_valid_builds(self) -> None:
        prod, errors = components.collect(layout.PRODUCTION, VALID)
        self.assertEqual(errors, [])
        self.assertEqual([c.name for c in prod], ['CORE_Math', 'PREPAY_Api', 'WB_Main'])
        test, errors = components.collect(layout.TEST, VALID)
        self.assertEqual(errors, [])
        self.assertIn('TEST_Harness', [c.name for c in test])

    def test_examples_are_in_the_test_build_only(self) -> None:
        files = {**VALID, 'examples/EXAMPLE_Demo.bas': module('EXAMPLE_Demo'), 'examples/README.md': 'guide\n'}
        prod, errors = components.collect(layout.PRODUCTION, files)
        self.assertEqual(errors, [])
        self.assertNotIn('EXAMPLE_Demo', [c.name for c in prod])
        test, errors = components.collect(layout.TEST, files)
        self.assertEqual(errors, [])
        self.assertIn('EXAMPLE_Demo', [c.name for c in test])
        self.assertIn('| `examples/` (`EXAMPLE_`) | | ✅ |', CONTRACT)

    def assert_error(self, files: dict[str, str], fragment: str) -> None:
        _, errors = components.collect(layout.TEST, {**VALID, **files})
        self.assertTrue(any(fragment in e for e in errors), errors)

    def test_rejections(self) -> None:
        self.assert_error({'src/core/Math.bas': module('Math')}, 'must start with CORE_')
        self.assert_error({'examples/Rates.bas': module('Rates')}, 'must start with EXAMPLE_')
        self.assert_error({'src/core/CORE_X.bas': module('CORE_Y')}, 'Attribute VB_Name')
        self.assert_error({'src/core/CORE_X.bas': 'Option Explicit\n'}, 'Attribute VB_Name')
        self.assert_error({'src/core/CORE_X.bas': module('CORE_X', "' café\n")}, 'ASCII')
        self.assert_error({'src/core/CORE_X.cls': module('CORE_X')}, 'only .bas')
        self.assert_error({'src/forms/F.frm': 'x\n'}, '.frx')
        self.assert_error({'src/classes/shReadme.cls': module('shReadme')}, 'already used')
        self.assert_error({'src/workbook/WB_Main2.bas': module('WB_Main2'),
                           'src/core/CORE_main.bas': module('CORE_main'),
                           'src/modules/PREPAY_x.bas': module('PREPAY_x'),
                           'src/classes/core_math.cls': module('core_math')}, 'already used')


class Compare(unittest.TestCase):
    def setUp(self) -> None:
        comps, _ = components.collect(layout.TEST, VALID)
        self.manifest: dict[str, Any] = {
            'schema': 1, 'build': layout.TEST, 'commit': '0' * 40,
            'components': [c.__dict__ for c in comps],
            'document_modules': list(layout.document_modules(layout.TEST)),
            'references': sorted(components.DEFAULT_REFERENCES),
        }
        self.export = {Path(c.path).name: VALID[c.path].replace('\n', '\r\n') + '\r\n' for c in comps}
        for name in self.manifest['document_modules']:
            self.export[f'{name}.cls'] = ('VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  \'True\r\nEND\r\n'
                                          f'Attribute VB_Name = "{name}"\r\nAttribute VB_Base = "0{{x}}"\r\n')
        self.refs = sorted(components.DEFAULT_REFERENCES)

    def errors(self) -> list[str]:
        return components.compare(self.manifest, self.export, self.refs)

    def test_match(self) -> None:
        self.assertEqual(self.errors(), [])

    def test_missing_extra_changed(self) -> None:
        del self.export['WB_Main.bas']
        self.export['CORE_Extra.bas'] = module('CORE_Extra')
        self.export['PREPAY_Api.bas'] = module('PREPAY_Api', 'Option Explicit\nPublic X As Long\n')
        del self.export['shGap.cls']
        errors = self.errors()
        self.assertIn('missing component: WB_Main', errors)
        self.assertIn('extra component: CORE_Extra.bas', errors)
        self.assertTrue(any(e.startswith('changed component: PREPAY_Api') for e in errors))
        self.assertIn('missing document module: shGap', errors)

    def test_document_code_type_and_references(self) -> None:
        self.export['ThisWorkbook.cls'] += 'Option Explicit\r\nPrivate Sub Workbook_Open()\r\nEnd Sub\r\n'
        self.export['CORE_Math.cls'] = self.export.pop('CORE_Math.bas')
        self.refs = self.refs + ['Scripting']
        self.refs.remove('Office')
        errors = self.errors()
        self.assertTrue(any(e.startswith('document module ThisWorkbook contains code') for e in errors))
        self.assertTrue(any(e.startswith('wrong component type: CORE_Math.cls') for e in errors))
        self.assertIn('non-default reference: Scripting', errors)
        self.assertIn('missing default reference: Office', errors)

    def types(self) -> dict[str, int]:
        kinds = {c['name']: components.VBA_TYPES[c['kind']] for c in self.manifest['components']}
        return {**kinds, **{n: 100 for n in self.manifest['document_modules']}}

    def test_vba_types(self) -> None:
        types = self.types()
        self.assertEqual(components.compare(self.manifest, self.export, self.refs, types), [])
        types['shGap'] = 1
        types['CORE_Math'] = 2
        errors = components.compare(self.manifest, self.export, self.refs, types)
        self.assertIn('wrong VBA type for shGap: 1, expected 100', errors)
        self.assertIn('wrong VBA type for CORE_Math: 2, expected 1', errors)
        del types['WB_Main']
        self.assertIn('component list and exported files differ: WB_Main',
                      components.compare(self.manifest, self.export, self.refs, types))

    def test_document_module_replaced_by_standard_module(self) -> None:
        # Review of #87: a deleted sheet whose CodeName is reused by an empty standard module.
        self.export['shGap.bas'] = 'Attribute VB_Name = "shGap"\r\nOption Explicit\r\n'
        del self.export['shGap.cls']
        self.assertIn('not a document module: shGap.bas', self.errors())
        types = self.types()
        types['shGap'] = 1
        self.assertIn('wrong VBA type for shGap: 1, expected 100',
                      components.compare(self.manifest, self.export, self.refs, types))

    def test_line_endings_and_trailing_space_are_not_changes(self) -> None:
        self.export['CORE_Math.bas'] = 'Attribute VB_Name = "CORE_Math"   \r\nOption Explicit\r\n\r\n\r\n'
        self.assertEqual(self.errors(), [])


class Fixtures(unittest.TestCase):
    def test_flatten(self) -> None:
        rows = vba_fixtures.flatten({'a': [1, None, True, 'x'], 'b': {'c': 2.5}})
        self.assertEqual(rows, [('', 'o', '2'), ('/~0', 's', 'a'), ('/a', 'a', '4'), ('/a/0', 'n', '1'),
                                ('/a/1', 'z', ''), ('/a/2', 'b', '1'), ('/a/3', 's', 'x'), ('/~1', 's', 'b'),
                                ('/b', 'o', '1'), ('/b/~0', 's', 'c'), ('/b/c', 'n', '2.5')])

    def test_generate(self) -> None:
        files = {'tests/fixtures/C/v/f.csv': b'ab\xe9\n', 'tests/fixtures/C/v/empty.csv': b'',
                 'tests/expected/C.json': b'{"provenance": {"tool": "hand"}, "k": 1}'}
        modules = vba_fixtures.generate(files, '0' * 40)
        self.assertEqual(list(modules), ['TEST_Fixtures', 'TEST_FixtureData1'])
        main, data = modules['TEST_Fixtures'], modules['TEST_FixtureData1']
        self.assertTrue(all(t.isascii() for t in modules.values()))
        self.assertIn('Case "C/v/f.csv": TEST_FixtureBytes = Decode(TEST_FixtureData1.F0001(), Length)', main)
        self.assertIn('Case "C": TEST_ExpectedBytes = Decode(TEST_FixtureData1.X0000(), Length)', main)
        self.assertIn('"6162e90a"', data)
        self.assertIn('Case "C/v/empty.csv": TEST_HasFixture = True', main)
        self.assertIn(b'\tn\t1\n'.hex(), data)
        self.assertNotIn('hand'.encode().hex(), data)    # provenance is left out
        for name, text in modules.items():
            self.assertEqual(components.collect(layout.TEST, {f'tests/modules/{name}.bas': text})[1], [])

    def test_data_modules_stay_small(self) -> None:
        files = {f'tests/fixtures/C/v/f{i:03d}.csv': bytes(range(256)) * 20 for i in range(60)}
        modules = vba_fixtures.generate(files, '0' * 40)
        self.assertGreater(len(modules), 3)
        for name, text in modules.items():
            self.assertLess(len(text), vba_fixtures.MODULE_LIMIT + 11_000, name)
            self.assertTrue(all(len(line) < 1023 for line in text.splitlines()), name)

    def test_generated_names_are_reserved(self) -> None:
        committed, _ = components.collect(layout.TEST, {**VALID, 'tests/modules/TEST_FixtureData1.bas':
                                                        module('TEST_FixtureData1')})
        errors = components.add_generated(committed, {}, {'TEST_Fixtures': module('TEST_Fixtures')})
        self.assertTrue(any('TEST_FixtureData1 is generated' in e for e in errors), errors)
        self.assertIn('TEST_Fixtures', [c.name for c in committed])


class NameCasing(unittest.TestCase):
    """The VBE keeps one casing per name, so a build may spell each name only one way."""

    def test_two_spellings_are_rejected(self) -> None:
        errors = components.case_errors({'src/core/CORE_A.bas': 'Private Const CONTROLS As String = "x"\n',
                                         'src/core/CORE_B.bas': 'Dim Controls As Collection\n'})
        self.assertEqual(len(errors), 1, errors)
        self.assertIn('CONTROLS (CORE_A) and Controls (CORE_B)', errors[0])
        self.assertTrue(components.case_errors({'a.bas': 'x = Err.Source\ny = SOURCE\n'}))

    def test_strings_comments_and_literals_are_ignored(self) -> None:
        text = ('Attribute VB_Name = "CORE_A"\nDim Controls As Long\nx = "controls ""CONTROLS"""  \'CONTROLS\n'
                'Rem controls\ny = &HFF + &hff + 1E5 + 1e5\nControls = 1 \' Controls\n')
        self.assertEqual(components.case_errors({'src/core/CORE_A.bas': text}), [])

    def test_every_build_spells_each_name_one_way(self) -> None:
        files = {path.relative_to(ROOT).as_posix(): path.read_text(encoding='ascii')
                 for folder, (ext, _, _) in components.SOURCES.items() for path in (ROOT / folder).glob(f'*{ext}')}
        data = {path.relative_to(ROOT).as_posix(): path.read_bytes()
                for folder in (vba_fixtures.FIXTURES, vba_fixtures.EXPECTED)
                for path in (ROOT / folder).rglob('*') if path.is_file()}
        for build in layout.BUILDS:
            found, errors = components.collect(build, files)
            self.assertEqual(errors, [], build)
            texts = {c.path: files[c.path] for c in found}
            if build == layout.TEST:
                texts.update({f'generated/{name}.bas': text
                              for name, text in vba_fixtures.generate(data, '0' * 40).items()})
            self.assertEqual(components.case_errors(texts), [], build)


class Stage(unittest.TestCase):
    def test_stage_test_build_adds_fixture_modules(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / 'stage'
            self.assertEqual(components.stage(layout.TEST, 'HEAD', out), 0)
            manifest = json.loads((out / 'manifest.json').read_text(encoding='utf-8'))
            generated = [c for c in manifest['components'] if c['path'].startswith('generated/')]
            self.assertEqual(generated[0]['name'], 'TEST_Fixtures')
            for c in generated:
                self.assertTrue((out / 'components' / f'{c["name"]}.bas').read_bytes().isascii())

    def test_stage_head(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / 'stage'
            self.assertEqual(components.stage(layout.PRODUCTION, 'HEAD', out), 0)
            manifest = (out / 'manifest.json').read_text(encoding='utf-8')
            self.assertIn('"build": "production"', manifest)
            self.assertNotIn('shTests', manifest)
            with self.assertRaises(SystemExit):
                components.stage(layout.PRODUCTION, 'HEAD', out)


class ImportSourceOrder(unittest.TestCase):
    """WB_Import checks the workbook before any file access (workbook contract, defined names; W10)."""

    SOURCE = (ROOT / 'src/workbook/WB_ImportAdapter.bas').read_text(encoding='ascii')

    def body(self, signature: str) -> str:
        start = self.SOURCE.index(signature)
        return self.SOURCE[start:self.SOURCE.index('\nEnd ', start)]

    @staticmethod
    def code(body: str) -> str:
        return '\n'.join(line for line in body.splitlines() if not line.lstrip().startswith("'"))

    def test_preflight_comes_before_dialogs_and_reads(self) -> None:
        code = self.code(self.body('Public Sub WB_Import()'))
        preflight = code.index('WB_ImportPreflight()')
        for access in ('GetOpenFilename', 'ReadFile '):
            self.assertLess(preflight, code.index(access), access)
        self.assertRegex(code[preflight:code.index('GetOpenFilename')], r'If Len\(Setup\) > 0 Then[^\n]*\n[^\n]*\n\s*Exit Sub')

    def test_preflight_checks_every_name(self) -> None:
        self.assertIn('CheckNames', self.code(self.body('Public Function WB_ImportPreflight()')))

    def test_capacity_is_checked_before_the_commit_and_the_writes(self) -> None:
        code = self.code(self.body('Public Function WB_ImportBytes('))
        capacity = code.index('Stage = "capacity"')
        self.assertLess(code.index('PREPAY_ValidateImport('), capacity)
        self.assertNotIn('PREPAY_Import(', code)
        for later in ('PREPAY_CommitImport', 'WriteTable'):
            self.assertLess(capacity, code.index(later), later)


class PreparedDatasetDiscard(unittest.TestCase):
    """An argument error must not leave an earlier prepared dataset to commit."""

    SOURCE = (ROOT / 'src/modules/PREPAY_Dataset.bas').read_text(encoding='ascii')

    def code(self, signature: str) -> str:
        start = self.SOURCE.index(signature)
        body = self.SOURCE[start:self.SOURCE.index('\nEnd ', start)]
        return '\n'.join(line for line in body.splitlines() if not line.lstrip().startswith("'"))

    def test_discard_comes_before_every_argument_check(self) -> None:
        for signature, first_check in (
                ('Public Function PREPAY_Import(', 'Fail '),
                ('Private Function ValidateAndStage(', 'CheckBytes ')):
            code = self.code(signature)
            self.assertLess(code.index('CORE_DatasetDiscard'), code.index(first_check), signature)



class ClearAdapterTables(unittest.TestCase):
    """The clear empties every table of the result sheets and Findings, and names each."""

    RESULT_SHEETS = ('Calibration', 'Backtest', 'CashFlows', 'EVE', 'Gap', 'Measures')
    CLEAR = (ROOT / 'src/workbook/WB_ClearAdapter.bas').read_text(encoding='ascii')
    COMMON = (ROOT / 'src/workbook/WB_Common.bas').read_text(encoding='ascii')

    @staticmethod
    def quoted(source: str, signature: str) -> list[str]:
        start = source.index(signature)
        body = source[start:source.index('\nEnd ', start)]
        code = '\n'.join(line for line in body.splitlines() if not line.lstrip().startswith("'"))
        return re.findall(r'"([^"]+)"', code)

    def layout_tables(self) -> list[str]:
        by_tab = {sheet.tab: sheet for sheet in layout.SHEETS}
        return [table.name for tab in self.RESULT_SHEETS for table in by_tab[tab].tables]

    def test_result_sheets_match_the_contract(self) -> None:
        self.assertEqual(self.quoted(self.COMMON, 'Public Function ResultSheets()'), list(self.RESULT_SHEETS))

    def test_clear_lists_every_result_table(self) -> None:
        self.assertEqual(self.quoted(self.CLEAR, 'Private Function ResultTables()'), self.layout_tables())

    def test_clear_checks_every_name_it_writes(self) -> None:
        names = ' '.join(self.quoted(self.CLEAR, 'Private Sub CheckNames()')).split()
        for name in self.layout_tables() + ['Findings_Rows', 'Findings_Summary', 'Findings_Status', 'Log_Runs',
                                            *layout.RUN_NAMES, 'Build_Commit']:
            self.assertIn(name, names)
        for tab in self.RESULT_SHEETS:
            self.assertIn(f'{tab}_Status', names)

    def test_clear_keeps_the_dataset_and_append_only_areas(self) -> None:
        code = '\n'.join(line for line in self.CLEAR.splitlines() if not line.lstrip().startswith("'"))
        for kept in ('Import_', 'Reconciliation_', 'Parameters_', 'PREPAY_'):
            self.assertNotIn(kept, code)


class Launchers(unittest.TestCase):
    """The double-click launchers call their scripts with parameters the scripts declare."""

    LAUNCHERS = {'Build-Workbook.cmd': 'Build-Workbook.ps1', 'Certify-Workbook.cmd': 'Certify-Workbook.ps1',
                 'Compare-Workbook.cmd': 'Export-Workbook.ps1'}

    @staticmethod
    def parameters(script: str) -> set[str]:
        text = (ROOT / 'tools' / script).read_text(encoding='utf-8')
        block = text[text.index('param('):text.index('\n)', text.index('param('))]
        return set(re.findall(r'\]\$([A-Za-z]+)', block))

    def test_every_launcher_is_listed(self) -> None:
        self.assertEqual(sorted(path.name for path in (ROOT / 'tools').glob('*.cmd')), sorted(self.LAUNCHERS))

    def test_launchers_are_ascii_and_pause_before_every_exit(self) -> None:
        for name in self.LAUNCHERS:
            lines = (ROOT / 'tools' / name).read_text(encoding='ascii').splitlines()
            self.assertEqual(lines[:2], ['@echo off', 'setlocal EnableExtensions'], name)
            self.assertEqual(lines[-1], 'exit /b %RC%', name)
            for number, line in enumerate(lines):
                if line.strip().startswith('exit /b'):
                    self.assertEqual(lines[number - 1].strip(), 'pause', f'{name}:{number + 1}')

    def test_launchers_pass_only_declared_parameters(self) -> None:
        for name, script in self.LAUNCHERS.items():
            text = (ROOT / 'tools' / name).read_text(encoding='ascii')
            self.assertIn(f'set "SCRIPT=%~dp0{script}"', text, name)
            calls = [line for line in text.splitlines() if '-File "%SCRIPT%"' in line]
            self.assertEqual(len(calls), 1, name)
            passed = set(re.findall(r' -([A-Z][A-Za-z]+)', calls[0].split('-File "%SCRIPT%"')[1]))
            self.assertTrue(passed, name)
            self.assertLessEqual(passed, self.parameters(script), name)

    def test_outputs_stay_in_the_ignored_build_folder(self) -> None:
        ignored = (ROOT / '.gitignore').read_text(encoding='utf-8').splitlines()
        self.assertIn('/build/', ignored)
        for name in self.LAUNCHERS:
            text = (ROOT / 'tools' / name).read_text(encoding='ascii')
            targets = re.findall(r'set "(?:OUTPUT|OUT)=([^"]+)"', text)
            if name != 'Certify-Workbook.cmd':    # its script chooses the record folder
                self.assertTrue(targets, name)
            for target in targets:
                self.assertTrue(target.startswith('%CD%\\build\\'), f'{name}: {target}')
                self.assertNotIn('..', target, name)

    def test_conditional_assignments_are_grouped(self) -> None:
        for name in self.LAUNCHERS:
            for line in (ROOT / 'tools' / name).read_text(encoding='ascii').splitlines():
                if line.startswith('if ') and '&&' in line:
                    self.fail(f'{name}: group the command after the if in a block: {line}')

    def test_echoed_values_are_quoted(self) -> None:
        # A path holding ")" would end an enclosing block, and "&" would end the command.
        for name in self.LAUNCHERS:
            for line in (ROOT / 'tools' / name).read_text(encoding='ascii').splitlines():
                if 'echo ' in line:
                    shown = re.sub(r'"[^"]*"', '', line.split('echo ', 1)[1])
                    for variable in re.findall(r'%([A-Z_]+)%', shown):
                        self.assertEqual(variable, 'RC', f'{name}: quote %{variable}% in: {line}')

    def test_python_is_the_probed_interpreter(self) -> None:
        # The path of the interpreter that passed the version check, quoted at every use.
        for name in self.LAUNCHERS:
            text = (ROOT / 'tools' / name).read_text(encoding='ascii')
            self.assertEqual(text.count('set "PY=%%b"'), 2, name)
            self.assertNotRegex(text, r'set "PY=[a-z]', name)
            self.assertEqual(text.count('%PY%'), text.count('"%PY%"'), name)

    def test_pip_installs_verify_hashes(self) -> None:
        for name in self.LAUNCHERS:
            for line in (ROOT / 'tools' / name).read_text(encoding='ascii').splitlines():
                if 'pip install' in line:
                    self.assertIn('--require-hashes --only-binary=:all:', line, name)


class CertifyRunner(unittest.TestCase):
    """The evidence runner calls what the test build has and changes no security setting."""

    RUNNER = (ROOT / 'tools/Certify-Workbook.ps1').read_text(encoding='utf-8')
    HARNESS = (ROOT / 'tests/modules/TEST_Harness.bas').read_text(encoding='ascii')

    def test_macros_it_runs_exist(self) -> None:
        sources = {path.stem: path.read_text(encoding='ascii') for folder in ('src', 'tests/modules')
                   for path in (ROOT / folder).rglob('*.bas')}
        called = set(re.findall(r"\$Macro \+ '([A-Za-z_.]+)'", self.RUNNER))
        self.assertEqual(called, {'PREPAY_DatasetRunId', 'TEST_Harness.TEST_Run'})
        self.assertIn('Public Function PREPAY_DatasetRunId() As String', sources['PREPAY_Dataset'])
        self.assertIn('Public Function TEST_Run(Optional ByVal InjectCase As String = "") As String',
                      sources['TEST_Harness'])

    def test_injected_case_and_summary_match_the_harness(self) -> None:
        injected = re.search(r'Public Const INJECTED_CASE As String = "([^"]+)"', self.HARNESS)
        assert injected is not None
        self.assertIn(f"$InjectedCase = '{injected.group(1)}'", self.RUNNER)
        self.assertIn('SummaryLine = Passed & " of " & Total & " PASS"', self.HARNESS)
        self.assertIn('" (injected failure in " & InjectCase & ")"', self.HARNESS)
        self.assertIn('"$Total of $Total PASS"', self.RUNNER)
        self.assertIn('"$($Total - 1) of $Total PASS (injected failure in $InjectedCase)"', self.RUNNER)

    def test_tests_table_columns_match_the_layout(self) -> None:
        tables = {table.name: table for sheet in layout.SHEETS for table in sheet.tables}
        self.assertEqual(tables['Tests_Cases'].headers, ('case_id', 'outcome', 'injected', 'message'))
        self.assertIn("Names.Item('Tests_Status')", self.RUNNER)

    def test_every_required_stage_is_recorded(self) -> None:
        required = re.search(r'\$Required = @\((.*?)\)\n', self.RUNNER, re.S)
        assert required is not None
        self.assertEqual(re.findall(r"'([^']+)'", required.group(1)), [
            '1 Clean build (Test)', '2 Compile (Test)', '3 Smoke run', '4 Failure path', '5 Cleanup',
            '6 Source round trip (Test)', '1 Clean build (Production)', '2 Compile (Production)',
            '6 Source round trip (Production)'])

    def test_only_64_bit_excel_certifies(self) -> None:
        self.assertIn("$Certified = $AllPass -and $Bitness -eq '64-bit'", self.RUNNER)
        success = self.RUNNER[self.RUNNER.index('if ($Certified) {\n'):]
        self.assertIn('exit 0', success[:success.index('}')])
        self.assertEqual(self.RUNNER.count('exit 0'), 1)

    def test_it_never_changes_security_settings(self) -> None:
        code = '\n'.join(line for line in self.RUNNER.splitlines() if not line.lstrip().startswith('#'))
        for forbidden in ('Set-ItemProperty', 'New-ItemProperty', 'Remove-ItemProperty', 'reg add', 'reg.exe'):
            self.assertNotIn(forbidden, code)
        self.assertNotIn('AutomationSecurity = 1', code)

    def test_compile_stage_reaches_the_vbe_by_name(self) -> None:
        # Windows PowerShell under strict mode did not expose the members of $Excel.VBE (#42).
        stage = self.RUNNER[self.RUNNER.index('function Invoke-Compile'):]
        stage = stage[:stage.index('\n}\n')]
        self.assertIn("$Vbe = Get-ComValue $Project 'VBE'", stage)
        self.assertNotIn('$Excel.VBE', self.RUNNER)
        self.assertEqual(re.findall(r'\$(?:Vbe|Bars|Control)\.\w', stage), [])
        # A collection returned without the unary comma is enumerated into its items.
        for helper in ('Get-ComValue', 'Invoke-ComMethod'):
            body = self.RUNNER[self.RUNNER.index(f'function {helper}('):]
            self.assertIn('return ,([System.__ComObject].InvokeMember(', body[:body.index('\n}\n')])

    def test_example_it_runs_exists_and_matches_its_summary(self) -> None:
        example = (ROOT / 'examples/EXAMPLE_Rates.bas').read_text(encoding='ascii')
        self.assertIn("$ExampleMacro = 'EXAMPLE_Rates.EXAMPLE_Rates_Run'", self.RUNNER)
        self.assertIn('Public Function EXAMPLE_Rates_Run() As String', example)
        self.assertIn("$ExampleExpected = 'EXAMPLE_Rates_Run: 4 of 4 as expected'", self.RUNNER)
        self.assertIn('Private Const STEP_COUNT    As Long = 4 ', example)
        self.assertIn('"EXAMPLE_Rates_Run: " & CStr(Passed) & " of " & CStr(STEP_COUNT) & " as expected"', example)
        # The example has its own section; it is not a stage and does not change the result.
        required = re.search(r'\$Required = @\((.*?)\)\n', self.RUNNER, re.S)
        assert required is not None
        self.assertNotIn('Example', required.group(1))
        self.assertNotIn('Example', self.RUNNER[self.RUNNER.index('$AllPass ='):].split('\n', 1)[0])

    def test_scripts_it_calls_exist(self) -> None:
        for script in re.findall(r"Join-Path \$PSScriptRoot '([^']+)'", self.RUNNER):
            self.assertTrue((ROOT / 'tools' / script).is_file(), script)


class Examples(unittest.TestCase):
    """Examples call only the facade entry points of docs/PUBLIC_API.txt (#44)."""

    REGISTER = (ROOT / 'docs/PUBLIC_API.txt').read_text(encoding='utf-8')

    @staticmethod
    def code(text: str) -> str:
        """The code of a module without comments and string literals."""
        lines = []
        for line in text.splitlines():
            line = re.sub(r'"[^"]*"', '""', line)
            lines.append(line.split("'", 1)[0])
        return '\n'.join(lines)

    def test_examples_call_only_registered_entry_points(self) -> None:
        registered = set(re.findall(r'^(?:Function|Sub) (PREPAY_\w+)\(', self.REGISTER, re.M))
        self.assertIn('PREPAY_CprFromSmm', registered)
        examples = sorted((ROOT / 'examples').glob('*.bas'))
        self.assertTrue(examples)
        for path in examples:
            code = self.code(path.read_text(encoding='ascii'))
            used = set(re.findall(r'\b((?:CORE|WB|TEST|PREPAY)_\w+)', code))
            self.assertTrue(used, path.name)
            self.assertEqual(used - registered, set(), path.name)

    def test_comments_and_strings_are_not_calls(self) -> None:
        self.assertEqual(self.code('x = "CORE_A" \' WB_B\nPREPAY_C 1'), 'x = "" \nPREPAY_C 1')


if __name__ == '__main__':
    unittest.main()
