"""Built (Python) PM0 and PM1 cases: run the reference models on each fixture and compare with its expected file."""
from __future__ import annotations

import csv
import hashlib
import json
import math
import sys
import unittest
from collections.abc import Callable
from decimal import Decimal
from fractions import Fraction
from functools import lru_cache
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tests' / 'reference'))
import derive_models  # noqa: E402
import models  # noqa: E402
import rates  # noqa: E402
import report_dgp  # noqa: E402

FIXTURES = ROOT / 'tests' / 'fixtures'
NAMES = ('c_min', 'c_max', 'k', 'x0')


def expected(case: str) -> dict[str, Any]:
    data: dict[str, Any] = json.loads((ROOT / 'tests' / 'expected' / f'{case}.json').read_text(encoding='utf-8'))
    return data


@lru_cache(maxsize=None)
def derived() -> dict[str, Any]:
    return derive_models.derive()


def within(value: float | Decimal | Fraction, reference: str, tolerance: str) -> bool:
    """The register's tolerance rule: ``abs e`` or ``rel e`` against a decimal."""
    kind, size = tolerance.split()
    ref, bound = Fraction(reference), Fraction(size)
    if kind == 'rel':
        bound *= max(Fraction(1), abs(ref))
    return math.isfinite(value) and abs(Fraction(value) - ref) <= bound


def curve(spec: dict[str, str]) -> models.Curve:
    return models.Curve(*(float(spec[name]) for name in NAMES))


def assumptions(spec: dict[str, Any]) -> models.Assumptions:
    return models.Assumptions(float(spec['a_ramp']), float(spec['b']), tuple(float(s) for s in spec['season']))


def settings(start: dict[str, str], spec: dict[str, Any]) -> models.Settings:
    return models.Settings(curve(start), tuple(float(s) for s in spec['steps']), float(spec['ftol']),
                           float(spec['xtol']), spec['max_iterations'], spec['restarts'], float(spec['eps']),
                           float(spec['k_max']), tuple(curve(s) for s in spec.get('more_starts', ())))


def fit_case() -> tuple[list[rates.LoanMonth], list[models.FitRow], dict[str, Any]]:
    months, rows = models.read_fit_rows(FIXTURES / 'PM1-FIT-01' / 'loan_months.csv')
    spec: dict[str, Any] = json.loads((FIXTURES / 'PM1-FIT-01' / 'settings.json').read_text(encoding='utf-8'))
    return months, rows, spec


class Checks(unittest.TestCase):
    def assert_near(self, value: float | Decimal | Fraction, reference: str, tolerance: str, label: str) -> None:
        self.assertTrue(within(value, reference, tolerance), f'{label}: {value!r} against {reference}')


class PM0Cases(Checks):
    def test_pm0_calc_01(self) -> None:
        spec = expected('PM0-CALC-01')
        tol, window = spec['tolerance'], spec['window']
        months = rates.read_loan_months(FIXTURES / 'PM0-CALC-01' / 'loan_months.csv')
        got = {'|'.join(key): value for key, value in
               models.pm0(months, window['start'], window['end'], spec['include_reneg']).items()}
        self.assertEqual(sorted(got), sorted(spec['pools']))
        pools = rates.pool_rates(models.in_window(months, window['start'], window['end']), spec['include_reneg'])
        for key, want in spec['pools'].items():
            segment, currency = key.split('|')
            sums = {t: {'prepaid': str(p.prepaid), 'available': str(p.available)}
                    for (s, c, t), p in sorted(pools.items()) if (s, c) == (segment, currency)}
            self.assertEqual({t: {k: Decimal(v) for k, v in m.items()} for t, m in sums.items()},
                             {t: {k: Decimal(v) for k, v in m.items()} for t, m in want['months'].items()}, key)
            self.assert_near(got[key], want['pm0'], tol, f'{key} PM0')
            for wrong in ('average_of_monthly_cprs', 'cpr_of_window_pooled_smm', 'cpr_of_mean_monthly_smm'):
                self.assertFalse(within(got[key], want[wrong], tol), f'{key}: PM0 is not the {wrong}')

    def test_a_month_without_loan_months_is_refused(self) -> None:
        """Reference choice: the contract does not say whether such a month counts in n."""
        months = rates.read_loan_months(FIXTURES / 'PM0-CALC-01' / 'loan_months.csv')
        with self.assertRaises(ValueError):
            models.pm0(months, '2024-01-31', '2024-07-31')    # USD has no loan-month in January

    def test_expected_values_equal_their_derivation(self) -> None:
        for key, want in expected('PM0-CALC-01')['pools'].items():
            self.assertEqual({k: v for k, v in want.items() if k != 'months'}, derived()['PM0-CALC-01'][key])
        table = {'MTG_FIX|EUR': derive_models.PM0_WINDOW, 'MTG_FIX|USD': derive_models.PM0_USD}
        for key, want in expected('PM0-CALC-01')['pools'].items():
            self.assertEqual({t: (int(m['prepaid']), int(m['available'])) for t, m in want['months'].items()},
                             table[key])


class PM1FormCases(Checks):
    def test_pm1_form_01(self) -> None:
        spec = expected('PM1-FORM-01')
        tol = spec['tolerance']
        folder = FIXTURES / 'PM1-FORM-01'
        sets = {}
        with (folder / 'parameters.csv').open(encoding='utf-8', newline='') as handle:
            for row in csv.DictReader(handle):
                sets[row['set']] = (curve(row), assumptions({**row, 'season': [row[f'season_{m}']
                                                                               for m in range(1, 13)]}))
        with (folder / 'points.csv').open(encoding='utf-8', newline='') as handle:
            points = list(csv.DictReader(handle))
        self.assertEqual([p['point'] for p in points], list(spec['points']))
        for point in points:
            want = spec['points'][point['point']]
            args = (*sets[point['set']], float(point['incentive']), int(point['age']),
                    models.calendar_month(point['as_of_date']), float(point['pool_factor']))
            self.assert_near(models.pm1_raw(*args), want['raw'], tol, f'{point["point"]} raw')
            self.assert_near(models.pm1_cpr(*args), want['cpr'], tol, f'{point["point"]} CPR')
            self.assert_near(models.pm1_smm(*args), want['smm'], tol, f'{point["point"]} SMM')

    def test_inputs_outside_the_contract_are_refused(self) -> None:
        with self.assertRaises(ValueError):
            models.Assumptions(12.0, 1.0, (1.1,) * 12)    # Season factors with mean 1.1
        with self.assertRaises(ValueError):
            models.Assumptions(12.0, 1.0, (1.0,) * 11)
        for bad in ((0.3, 0.2, 100.0, 0.0), (-0.01, 0.2, 100.0, 0.0), (0.1, 1.01, 100.0, 0.0), (0.1, 0.2, 0.0, 0.0)):
            with self.assertRaises(ValueError):
                models.Curve(*bad)

    def test_expected_values_equal_their_derivation(self) -> None:
        self.assertEqual(expected('PM1-FORM-01')['points'], derived()['PM1-FORM-01']['points'])


class PM1FitCases(Checks):
    def test_pm1_fit_01(self) -> None:
        spec = expected('PM1-FIT-01')
        tol = spec['tolerance']
        _, rows, fixture = fit_case()
        for start in fixture['starts']:
            with self.subTest(start=start):
                result = models.fit(rows, assumptions(fixture['assumptions']), settings(start, fixture['optimiser']))
                self.assertTrue(result.estimated, result.reason)
                assert result.curve is not None and result.objective is not None
                for name in NAMES:
                    self.assert_near(getattr(result.curve, name), spec['parameters'][name], tol['parameters'], name)
                self.assert_near(result.objective, spec['objective'], tol['objective'], 'objective')

    def test_objective_at_the_expected_parameters(self) -> None:
        spec = expected('PM1-FIT-01')
        months, rows, fixture = fit_case()
        groups = models.groups(rows)
        self.assertEqual(len(groups), spec['bucket_months'])
        self.assertEqual(sum((m.available for m in months), Decimal(0)), Decimal(spec['total_weight']))
        value = models.objective(curve(spec['parameters']), assumptions(fixture['assumptions']), groups)
        self.assert_near(value, spec['objective'], spec['tolerance']['objective'], 'objective')

    def test_parametrisation_enforces_the_constraints(self) -> None:
        """c_min = logistic(p1), c_max = c_min + (1 - c_min) logistic(p2), k = exp(p3), x0 = p4."""
        got = models.curve_from_p([0.0, 0.0, 0.0, 0.001])
        self.assertEqual((got.c_min, got.c_max, got.k, got.x0), (0.5, 0.75, 1.0, 0.001))
        got = models.curve_from_p([math.log(3), math.log(3), math.log(300), -0.002])
        for value, want in zip((got.c_min, got.c_max, got.k, got.x0), ('0.75', '0.9375', '300', '-0.002')):
            self.assert_near(value, want, 'rel 1e-12', 'curve from p')
        for p1 in (-30.0, -2.0, 0.0, 2.0, 30.0):
            for p2 in (-30.0, -2.0, 0.0, 2.0, 30.0):
                got = models.curve_from_p([p1, p2, -5.0, 0.0])    # Curve refuses values outside the constraints
                self.assertTrue(0.0 <= got.c_min <= got.c_max <= 1.0 and got.k > 0.0)

    def test_grouping_does_not_depend_on_the_bucket_anchor(self) -> None:
        """Bucket edges at multiples of 25 bp, or shifted by 12.5 bp, group the fixture's loan-months alike."""
        _, rows, _ = fit_case()
        partitions = [sorted(sorted(map(id, g.rows)) for g in models.groups(rows, offset).values())
                      for offset in (0.0, models.BUCKET_WIDTH / 2)]
        self.assertEqual(partitions[0], partitions[1])
        self.assertTrue(all(len(g.rows) == 3 for g in models.groups(rows).values()))

    def test_fixture_and_expected_values_equal_their_derivation(self) -> None:
        want = derived()['PM1-FIT-01']
        self.assertEqual((FIXTURES / 'PM1-FIT-01' / 'loan_months.csv').read_text(encoding='utf-8'), want['fixture'])
        spec = expected('PM1-FIT-01')
        self.assertEqual({k: v for k, v in spec.items() if k not in ('case', 'provenance', 'tolerance')},
                         {k: v for k, v in want.items() if k != 'fixture'})
        _, _, fixture = fit_case()
        self.assertEqual(fixture['assumptions'], derive_models.FIT_ASSUMPTIONS)


def fail_fixture() -> dict[str, Any]:
    data: dict[str, Any] = json.loads((FIXTURES / 'PM1-FAIL-01' / 'settings.json').read_text(encoding='utf-8'))
    return data


def fail_target(variant: dict[str, Any]) -> Callable[[list[float]], float] | None:
    """The objective of p replaced for a failure injection, or None for the objective of the data.

    injected_objective: NaN or +inf at every point. injected_optimum: the squared distance in p from that
    curve, so the search converges to a constructed optimum (decision M20 checked at constructed values).
    """
    if 'injected_objective' in variant:
        value = {'nan': math.nan, 'inf': math.inf}[variant['injected_objective']]
        return lambda p: value
    if 'injected_optimum' in variant:
        centre = models.p_from_curve(curve(variant['injected_optimum']))
        return lambda p: math.fsum((x - c) ** 2 for x, c in zip(p, centre, strict=True))
    return None


def fail_fit(name: str) -> models.Fit:
    fixture = fail_fixture()
    variant = {**fixture['defaults'], **fixture['variants'][name]}
    _, rows = models.read_fit_rows(FIXTURES / variant['data'])
    assume = json.loads((FIXTURES / variant['assumptions']).read_text(encoding='utf-8'))['assumptions']
    return models.fit(rows, assumptions(assume), settings(variant['start'], variant), fail_target(variant))


class PM1FailCases(Checks):
    def test_pm1_fail_01(self) -> None:
        spec = expected('PM1-FAIL-01')
        self.assertEqual(sorted(spec['variants']), sorted(fail_fixture()['variants']))
        for name, want in spec['variants'].items():
            with self.subTest(variant=name):
                result = fail_fit(name)
                self.assertEqual(result.estimated, want['estimated'], result.reason)
                if want['estimated']:
                    self.assertIsNone(result.reason)
                    self.assertIsNotNone(result.curve)
                else:
                    self.assertEqual(result.reason, want['reason'])
                    self.assertIsNone(want['parameters'])
                    self.assertIsNone(result.curve)
                    self.assertIsNone(result.objective)

    def test_boundary_conditions_at_their_thresholds(self) -> None:
        """Decision M20 checked directly at constructed values, not through a fit: each condition holds at
        its threshold exactly (<= eps, >= 1 - eps, >= K_max, x0 one representable number outside the
        incentives) and not one representable number inside it, and no other condition holds at either value."""
        defaults = fail_fixture()['defaults']
        eps, k_max = float(defaults['eps']), float(defaults['k_max'])
        span = (-0.009875, 0.0087)
        gap_low = 1.25e-6    # (gap_low + eps) - gap_low is eps exactly in binary floating point
        self.assertEqual((gap_low + eps) - gap_low, eps)
        cases = {
            'c_min <= eps': ((eps, 0.32, 300.0, 0.003), (math.nextafter(eps, 1.0), 0.32, 300.0, 0.003)),
            'c_max >= 1 - eps': ((0.015, 1.0 - eps, 300.0, 0.003),
                                 (0.015, math.nextafter(1.0 - eps, 0.0), 300.0, 0.003)),
            'c_max - c_min <= eps': ((gap_low, gap_low + eps, 300.0, 0.003),
                                     (gap_low, math.nextafter(gap_low + eps, 1.0), 300.0, 0.003)),
            'k <= eps': ((0.015, 0.32, eps, 0.003), (0.015, 0.32, math.nextafter(eps, 1.0), 0.003)),
            'k >= K_max': ((0.015, 0.32, k_max, 0.003), (0.015, 0.32, math.nextafter(k_max, 0.0), 0.003)),
            'x0 outside [min I, max I]': ((0.015, 0.32, 300.0, math.nextafter(span[0], -1.0)),
                                          (0.015, 0.32, 300.0, span[0])),
        }
        self.assertEqual(tuple(cases), models.BOUNDARY_CONDITIONS)
        for name, (at, inside) in cases.items():
            with self.subTest(condition=name):
                self.assertEqual(models.boundary_conditions(models.Curve(*at), eps, k_max, span), [name])
                self.assertEqual(models.boundary_conditions(models.Curve(*inside), eps, k_max, span), [])
        above = models.Curve(0.015, 0.32, 300.0, math.nextafter(span[1], 1.0))
        self.assertEqual(models.boundary_conditions(above, eps, k_max, span), ['x0 outside [min I, max I]'])
        self.assertEqual(models.boundary_conditions(models.Curve(0.015, 0.32, 300.0, span[1]), eps, k_max, span), [])
        with self.assertRaises(ValueError):
            models.boundary_conditions(models.Curve(0.015, 0.32, 300.0, 0.0), eps, k_max, (0.01, -0.01))

    def test_fitted_optima_are_inside_the_thresholds(self) -> None:
        """The recorded eps and K_max leave the PM1-FIT-01 optimum and design parameters estimated."""
        spec = expected('PM1-FIT-01')
        _, rows, fixture = fit_case()
        eps, k_max = float(fixture['optimiser']['eps']), float(fixture['optimiser']['k_max'])
        span = (min(row.incentive for row in rows), max(row.incentive for row in rows))
        self.assertEqual(span, (-0.009875, 0.0087))
        for values in (spec['parameters'], spec['check']['design_parameters']):
            self.assertEqual(models.boundary_conditions(curve(values), eps, k_max, span), [])

    def test_m20_settings_are_recorded_and_valid(self) -> None:
        good = settings({'c_min': '0.05', 'c_max': '0.5', 'k': '100', 'x0': '0'}, fail_fixture()['defaults'])
        self.assertEqual((good.eps, good.k_max), (1e-6, 1e4))
        for eps, k_max in ((0.0, 1e4), (1e-6, 1e-6), (1e-6, math.inf), (math.nan, 1e4)):
            with self.subTest(eps=eps, k_max=k_max), self.assertRaises(ValueError):
                models.Settings(good.start, good.steps, good.ftol, good.xtol, good.max_iterations, good.restarts,
                                eps, k_max)

    def test_a_plateau_stop_is_not_the_optimum(self) -> None:
        """#230: on the near_one sample a single start stops where the S-curve is saturated over every
        incentive, a plateau Nelder-Mead reports as converged. The objective there is far above the
        objective at a hand-chosen point, without any optimiser, so that stop is not the optimum; the
        recorded starts of near_one_starts never let it decide the fit, and since #229 its x0, beyond the
        incentives, makes a single start stopping there not estimated."""
        fixture = fail_fixture()
        variant = {**fixture['defaults'], **fixture['variants']['near_one_starts']}
        _, rows = models.read_fit_rows(FIXTURES / variant['data'])
        assume = assumptions(json.loads((FIXTURES / variant['assumptions']).read_text(encoding='utf-8'))['assumptions'])
        fitted = models.groups(rows)
        plateau = models.Curve(0.185797, 0.998666, 2606.33, -0.035996)
        hand = models.Curve(0.13, 1.0 - 1e-9, 2311.0, -0.00145)
        incentives = [row.incentive for row in rows]
        self.assertTrue(all(models.logistic(plateau.k * (i - plateau.x0)) > 1.0 - 1e-15 for i in incentives))
        self.assertGreater(models.objective(plateau, assume, fitted), 10.0 * models.objective(hand, assume, fitted))
        self.assertLess(plateau.x0, min(incentives))
        self.assertIn('x0 outside [min I, max I]', models.boundary_conditions(
            plateau, float(variant['eps']), float(variant['k_max']), (min(incentives), max(incentives))))
        alone = models.fit(rows, assume, settings(variant['start'], fixture['defaults']))
        self.assertEqual((alone.estimated, alone.reason), (False, models.AT_BOUNDARY), 'the plateau stop (#229)')
        self.assertFalse(fail_fit('near_one_starts').estimated)

    def test_the_lowest_objective_over_the_starts_decides(self) -> None:
        """#230: from a start on the saturated plateau alone the search stops with x0 beyond the incentives,
        not estimated since #229; with the default start recorded too, the fit keeps the lower objective,
        inside the incentives, and every recorded start runs."""
        fixture = fail_fixture()
        variant = {**fixture['defaults'], **fixture['variants']['plateau_start_with_default']}
        _, rows = models.read_fit_rows(FIXTURES / variant['data'])
        assume = assumptions(json.loads((FIXTURES / variant['assumptions']).read_text(encoding='utf-8'))['assumptions'])
        incentives = [row.incentive for row in rows]
        trapped = models.fit(rows, assume, settings(variant['start'], fixture['defaults']))
        alone = models.fit(rows, assume, settings(variant['more_starts'][0], fixture['defaults']))
        both = fail_fit('plateau_start_with_default')
        assert alone.objective is not None and both.objective is not None and both.curve is not None
        self.assertEqual((trapped.estimated, trapped.reason), (False, models.AT_BOUNDARY), 'x0 beyond the incentives')
        self.assertEqual(both.objective, alone.objective)
        self.assertEqual(both.iterations, trapped.iterations + alone.iterations, 'every recorded start runs')
        self.assertTrue(min(incentives) <= both.curve.x0 <= max(incentives))

    def test_fixture_samples_equal_their_construction(self) -> None:
        folder = FIXTURES / 'PM1-FAIL-01'
        self.assertEqual(sorted(p.stem for p in folder.glob('*.csv')), sorted(derive_models.FAIL_SMM))
        for name in derive_models.FAIL_SMM:
            self.assertEqual((folder / f'{name}.csv').read_text(encoding='utf-8'), derive_models.fail_sample(name))
        assume = json.loads((folder / 'assumptions.json').read_text(encoding='utf-8'))['assumptions']
        self.assertEqual(assume, derive_models.FAIL_ASSUMPTIONS)

    def test_a_non_finite_value_at_the_start_stops_the_fit(self) -> None:
        """Reference choice: any non-finite value met by the search fails the fit. The contract does not say
        whether it means the objective anywhere in the search or only at the optimum, so this is not in the
        expected file."""
        _, rows, fixture = fit_case()
        start = fixture['starts'][0]
        p_start = models.p_from_curve(curve(start))

        def target(p: list[float]) -> float:
            return math.nan if p == p_start else math.fsum((x - 1.0) ** 2 for x in p)
        result = models.fit(rows, assumptions(fixture['assumptions']), settings(start, fixture['optimiser']), target)
        self.assertEqual((result.estimated, result.reason, result.curve), (False, models.NON_FINITE, None))


    def test_a_non_finite_trial_point_stops_the_search(self) -> None:
        """A NaN or infinity at any evaluation (start simplex, reflection, expansion, contraction or shrink)
        stops the search as non-finite (reference choice, as above); it is never discarded as merely worse."""
        def bowl(x: list[float]) -> float:
            return math.fsum((v - 2.0) ** 2 for v in x)

        calls: list[int] = []

        def counted(x: list[float]) -> float:
            calls.append(1)
            return bowl(x)
        clean = models.nelder_mead(counted, [0.0, 0.0], [1.0, 1.0], 1e-12, 1e-8, 1000)
        self.assertEqual((clean.converged, clean.non_finite), (True, False))
        for bad in (math.nan, math.inf):
            for n in range(1, len(calls) + 1):
                seen: list[int] = []

                def target(x: list[float], bad: float = bad, n: int = n, seen: list[int] = seen) -> float:
                    seen.append(1)
                    return bad if len(seen) == n else bowl(x)
                with self.subTest(bad=bad, evaluation=n):
                    result = models.nelder_mead(target, [0.0, 0.0], [1.0, 1.0], 1e-12, 1e-8, 1000)
                    self.assertEqual((result.converged, result.non_finite), (False, True))

class PM1MinCases(Checks):
    def loan_months(self) -> list[rates.LoanMonth]:
        out = []
        with (FIXTURES / 'PM1-MIN-01' / 'monthly_counts.csv').open(encoding='utf-8', newline='') as handle:
            for row in csv.DictReader(handle):
                full = int(row['full_events'])
                for n in range(int(row['loan_months'])):
                    event = 'FULL' if n < full else 'NONE'
                    out.append(rates.LoanMonth(f'{row["segment"]}{row["currency"]}{n}', row['segment'],
                                               row['currency'], row['as_of_date'], Decimal(1000), Decimal(10),
                                               Decimal(0), Decimal(990 if event == 'FULL' else 0), event))
        return out

    def test_pm1_min_01(self) -> None:
        spec = expected('PM1-MIN-01')
        self.assertEqual(spec['minimum'], {'month_ends': models.MIN_MONTH_ENDS, 'loan_months': models.MIN_LOAN_MONTHS,
                                           'full_events': models.MIN_FULL_EVENTS})
        months = self.loan_months()
        _, rows, fixture = fit_case()
        start = fixture['starts'][0]
        for name, variant in spec['variants'].items():
            got = {'|'.join(key): sample for key, sample in
                   models.samples(months, variant['start'], variant['end']).items()}
            self.assertEqual(sorted(got), sorted(variant['pools']), name)
            for key, want in variant['pools'].items():
                with self.subTest(variant=name, pool=key):
                    sample = got[key]
                    self.assertEqual((sample.month_ends, sample.loan_months, sample.full_events),
                                     (want['month_ends'], want['loan_months'], want['full_events']))
                    self.assertEqual(sample.shortfalls(), want['shortfalls'])
                    self.assertEqual(not sample.shortfalls(), want['meets_minimum_sample'])
                    if not want['meets_minimum_sample']:
                        # Rows that would fit, so only the minimum sample stops the estimate.
                        result = models.estimate(sample, rows, assumptions(fixture['assumptions']),
                                                 settings(start, fixture['optimiser']))
                        self.assertFalse(result.estimated)
                        self.assertIsNone(result.curve)
                        self.assertEqual(result.reason, f'{models.BELOW_MINIMUM}: {", ".join(want["shortfalls"])}')


class PM1DgpCases(Checks):
    """Statistical and reported: these tests check reproduction of the committed report, not recovery."""

    def test_fixture_equals_its_generation(self) -> None:
        spec = expected('PM1-DGP-01')
        text = (FIXTURES / 'PM1-DGP-01' / 'cells.csv').read_text(encoding='utf-8')
        self.assertEqual(text, derive_models.dgp_sample())
        self.assertEqual(hashlib.sha256(text.encode('utf-8')).hexdigest(), spec['sample']['sha256'])
        generator = spec['generator']
        self.assertEqual(generator['seed'], derive_models.DGP_SEED)
        self.assertEqual(tuple(generator['generating_parameters'][n] for n in NAMES), derive_models.DGP_TRUE)
        self.assertEqual(generator['assumptions'], derive_models.DGP_ASSUMPTIONS)
        lines = [line.split(',') for line in text.splitlines()[1:]]
        self.assertEqual((len(lines), sum(int(r[4]) for r in lines), sum(int(r[6]) for r in lines)),
                         (spec['sample']['cells'], spec['sample']['loan_months'], spec['sample']['full_events']))

    def test_report_reproduces(self) -> None:
        spec = expected('PM1-DGP-01')
        self.assertEqual(settings(spec['settings']['start'], spec['settings']), report_dgp.SETTINGS)
        got, want = report_dgp.report(), spec['report']
        self.assertTrue(got['estimated'])
        for name in NAMES:
            self.assert_near(float(got['parameters'][name]['estimate']), want['parameters'][name]['estimate'],
                             'rel 1e-6', name)
        for name in ('objective_at_estimate', 'objective_at_generating_parameters'):
            self.assert_near(float(got[name]), want[name], 'rel 1e-9', name)
        self.assertLessEqual(float(got['objective_at_estimate']), float(got['objective_at_generating_parameters']))


if __name__ == '__main__':
    unittest.main()
