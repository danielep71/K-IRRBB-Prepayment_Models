"""The synthetic imports of tools/make_perf_import.py (#255): accepted, reproducible and synthetic."""
from __future__ import annotations

import io
import sys
import tempfile
import unittest
from collections import Counter
from contextlib import redirect_stderr
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tests' / 'reference'))
import data_reader as reader  # noqa: E402
import make_perf_import as perf  # noqa: E402


class MakePerfImportTest(unittest.TestCase):
    def write(self, out: Path, loans: int = 60, months: int = 24, seed: int = 255) -> Path:
        self.assertEqual(perf.main(['--out', str(out), '--loans', str(loans), '--months', str(months),
                                    '--seed', str(seed)]), 0)
        return out / f'n{loans:05d}'

    def test_import_is_accepted_by_the_reference_reader(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            folder = self.write(Path(temp), loans=120, months=36)
            manifest = dict(line.split('=', 1) for line in (folder / perf.MANIFEST).read_text().splitlines())
            result = reader.read_import(folder, date.fromisoformat(manifest['window_start']),
                                        date.fromisoformat(manifest['window_end']),
                                        set(manifest['allowlist'].split(',')))
            self.assertEqual(result.errors, [])
            self.assertEqual(result.warnings, [])
            rows = (folder / perf.PANEL).read_text().count('\n') - 1
            self.assertEqual(int(manifest['panel_rows']), rows)
            # Every outcome the staging tables hold appears, so the timing covers them all.
            self.assertTrue({'NONE', 'PARTIAL', 'FULL', 'MATURITY', 'END_OF_WINDOW'}
                            <= set(Counter(result.outcomes.values())))

    def test_same_arguments_write_the_same_bytes(self) -> None:
        with tempfile.TemporaryDirectory() as first, tempfile.TemporaryDirectory() as second:
            a, b = self.write(Path(first)), self.write(Path(second))
            for name in (perf.LOANS, perf.PANEL, perf.RATES, perf.MANIFEST):
                self.assertEqual((a / name).read_bytes(), (b / name).read_bytes(), name)
            c = self.write(Path(second) / 'other', seed=256)
            self.assertNotEqual((a / perf.PANEL).read_bytes(), (c / perf.PANEL).read_bytes())

    def test_files_follow_the_csv_subset(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            folder = self.write(Path(temp))
            for name, header in ((perf.LOANS, perf.LOANS_HEADER), (perf.PANEL, perf.PANEL_HEADER),
                                 (perf.RATES, perf.RATES_HEADER)):
                data = (folder / name).read_bytes()
                data.decode('ascii')
                self.assertTrue(data.startswith(header.encode() + b'\r\n'), name)
                self.assertNotIn(b'"', data)
            # Loan IDs are synthetic counters, never taken from a portfolio.
            ids = [line.split(',')[0] for line in (folder / perf.LOANS).read_text().splitlines()[1:]]
            self.assertEqual(ids, [f'L{n:07d}' for n in range(1, 61)])

    def test_rejects_bad_arguments(self) -> None:
        with tempfile.TemporaryDirectory() as temp, redirect_stderr(io.StringIO()) as err, \
                self.assertRaises(SystemExit):
            perf.main(['--out', temp, '--loans', '0'])
        self.assertIn('loans must be positive', err.getvalue())


if __name__ == '__main__':
    unittest.main()
