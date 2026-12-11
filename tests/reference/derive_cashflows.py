"""Derive the expected values of the CF-* and SCN-* cases exactly, without cashflows.py or scenarios.py.

Run offline: ``python tests/reference/derive_cashflows.py`` prints the values that the expected
files CF-SCHED-01, CF-PREPAY-01, CF-RESET-01, SCN-BASE-01 and SCN-MONO-01 hold;
test_reference_cashflows.py checks that the committed files still equal this derivation.

The schedules of the CF cases are computed month by month in rationals (fractions.Fraction),
exact before the final rounding. Every CPR in their fixtures is 1 - (1 - s)^12 for a rational
SMM s, which is recovered by an exact integer twelfth root, so no rounded root enters. Interest
is j x opening in every month with j = client_rate / 12. The annuity instalment due in a payment
month is B i (1 + i)^n / ((1 + i)^n - 1), its principal part B i / ((1 + i)^n - 1), with B the
opening balance of that month, i = client_rate x p / 12 the periodic rate of payments every p
months (M21) and n the payments left to maturity; B / n at i = 0. In the month of a reset before
maturity, scheduled principal and prepayment are taken first and what is left reprices; a reset
in the maturity month leaves nothing to reprice (M22). The scenario views and the pool
counterexample of SCN-MONO-01 (M23) use decimal arithmetic at 60 significant digits for exp and
the twelfth root. Every value is rounded half-even to 30 significant digits.
"""
from __future__ import annotations

import calendar
import csv
import json
from decimal import Context, Decimal, localcontext
from fractions import Fraction
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT / 'tests' / 'fixtures'
DIGITS = 30
MEASURES = ('opening', 'interest', 'scheduled', 'prepaid', 'repricing', 'closing')
SCENARIO_BOOK = 'SCN-BASE-01'
VIEW_LOANS = ('B1', 'B7')
VIEW_SHOCK = Decimal('0.02')
POOL_BOOK = 'SCN-MONO-01'
POOL_SHOCK = Decimal('0.01')


def text(value: Fraction | Decimal) -> str:
    """value rounded to DIGITS significant digits, in plain notation."""
    if isinstance(value, Fraction):
        with localcontext(Context(prec=DIGITS + 40)):
            value = Decimal(value.numerator) / Decimal(value.denominator)
    rounded = Context(prec=DIGITS).normalize(value)
    return format(rounded, 'f') if rounded else '0'


def rows(path: Path) -> list[dict[str, str]]:
    with path.open(encoding='ascii', newline='') as handle:
        return list(csv.DictReader(handle))


def month(iso: str) -> int:
    """Months since year 0 of the month holding an ISO date."""
    return int(iso[:4]) * 12 + int(iso[5:7]) - 1


def month_end(index: int) -> str:
    year, month0 = divmod(index, 12)
    return f'{year:04d}-{month0 + 1:02d}-{calendar.monthrange(year, month0 + 1)[1]:02d}'


def integer_root(value: int, degree: int) -> int:
    root = int(float(value) ** (1.0 / degree) + 0.5)
    for candidate in (root - 1, root, root + 1):
        if candidate >= 0 and candidate ** degree == value:
            return candidate
    raise ValueError(f'{value} is not an exact power {degree}')


def smm_of(cpr: str) -> Fraction:
    """SMM = 1 - (1 - CPR)^(1/12), exactly, for a fixture CPR that is 1 - (1 - s)^12."""
    survival = 1 - Fraction(cpr)
    return 1 - Fraction(integer_root(survival.numerator, 12), integer_root(survival.denominator, 12))


def next_reset(loan: dict[str, str], as_of: int) -> int | None:
    if loan['rate_type'] == 'FIXED':
        return None
    step = int(loan['reset_months'])
    first = month(loan['fixed_until']) if loan['rate_type'] == 'RESET' else month(loan['origination_date'])
    if loan['rate_type'] == 'RESET' and first > as_of:
        return first
    return first + step * ((as_of - first) // step + 1)


def schedule(loan: dict[str, str], position: dict[str, str], smms: dict[tuple[str, int], Fraction]
             ) -> dict[str, list[str]]:
    as_of, maturity = month(position['as_of_date']), month(loan['maturity_date'])
    step, kind = int(loan['payment_months']), loan['amortisation']
    reset = next_reset(loan, as_of)
    end = reset if reset is not None and reset < maturity else maturity
    if kind == 'BULLET':
        payments = {maturity}
    else:
        assert (maturity - month(loan['origination_date'])) % step == 0, 'payment anchors differ'
        payments = {m for m in range(as_of + 1, maturity + 1) if (maturity - m) % step == 0}
    j = Fraction(position['client_rate']) / 12
    i = Fraction(position['client_rate']) * step / 12
    balance = Fraction(position['balance'])
    out: dict[str, list[str]] = {name: [] for name in ('months', *MEASURES, 'instalment')}
    for m in range(as_of + 1, end + 1):
        opening, smm = balance, smms.get((loan['loan_id'], m), Fraction(0))
        scheduled = repricing = Fraction(0)
        if m in payments:
            n = sum(1 for p in payments if p >= m)
            if kind == 'BULLET':
                scheduled = opening
            elif kind == 'LINEAR' or i == 0:
                scheduled = opening / n
            else:
                growth = (1 + i) ** n
                scheduled = opening * i * growth / (growth - 1) - i * opening
        prepaid = smm * (opening - scheduled)
        if m == reset and m < maturity:
            repricing = opening - scheduled - prepaid
        balance = opening - scheduled - prepaid - repricing
        values = (opening, j * opening, scheduled, prepaid, repricing, balance, j * opening + scheduled)
        out['months'].append(month_end(m))
        for name, value in zip((*MEASURES, 'instalment'), values):
            out[name].append(text(value))
    return out


def derive_book(case: str, instalments: bool) -> dict[str, dict[str, list[str]]]:
    folder = FIXTURES / case
    loans = {row['loan_id']: row for row in rows(folder / 'loans.csv')}
    smms = {(row['loan_id'], month(row['as_of_date'])): smm_of(row['cpr'])
            for row in (rows(folder / 'cpr.csv') if (folder / 'cpr.csv').exists() else [])}
    result = {}
    for position in rows(folder / 'positions.csv'):
        flows = schedule(loans[position['loan_id']], position, smms)
        # The instalment column is interest + scheduled of one month: monthly payers only.
        assert not instalments or loans[position['loan_id']]['payment_months'] == '1'
        if not instalments:
            del flows['instalment']
        result[position['loan_id']] = flows
    return result


def scenario_view(loan_id: str) -> tuple[dict[str, list[str]], dict[str, list[str]]]:
    """PM1 CPR of one loan under a parallel shock of -200bp, 0 and +200bp, and its BASE cash flows."""
    folder = FIXTURES / SCENARIO_BOOK
    settings = {row['name']: Decimal(row['value']) for row in rows(folder / 'settings.csv')}
    loan = next(row for row in rows(folder / 'loans.csv') if row['loan_id'] == loan_id)
    position = next(row for row in rows(folder / 'positions.csv') if row['loan_id'] == loan_id)
    as_of = month(position['as_of_date'])
    curve = next(Decimal(row['rate']) for row in rows(folder / 'market_rates.csv')
                 if row['currency'] == loan['currency'] and month(row['as_of_date']) == as_of)
    assert settings['b'] == 0 and settings['lag'] == 1 and loan['rate_type'] == 'FIXED'
    assert loan['amortisation'] == 'ANNUITY' and loan['payment_months'] == '1' and loan['penalty_type'] == 'NONE'
    months = list(range(as_of + 1, month(loan['maturity_date']) + 1))
    mono: dict[str, list[str]] = {'months': [month_end(m) for m in months]}
    base: dict[str, list[str]] = {'months': mono['months']}
    with localcontext(Context(prec=60)):
        client = Decimal(position['client_rate'])
        paths: dict[str, list[Decimal]] = {}
        for name, shock in (('PAR_DOWN', -VIEW_SHOCK), ('BASE', Decimal(0)), ('PAR_UP', VIEW_SHOCK)):
            incentive = client - (curve + shock + settings['margin'])
            s_curve = 1 / (1 + (-settings['k'] * (incentive - settings['x0'])).exp())
            paths[name] = []
            for m in months:
                age = m - 1 - month(loan['origination_date'])    # origination month end to t - 1
                ramp = Decimal(1) if settings['a_ramp'] == 0 else min(Decimal(1), age / settings['a_ramp'])
                season = settings[f'season_{m % 12 + 1:02d}']
                level = (settings['c_min'] + (settings['c_max'] - settings['c_min']) * s_curve) * ramp * season
                paths[name].append(min(Decimal(1), max(Decimal(0), level)))
            mono[name] = [text(cpr) for cpr in paths[name]]
        j = client / 12
        balance = Decimal(position['balance'])
        flows: dict[str, list[str]] = {name: [] for name in ('cpr', 'smm', *MEASURES)}
        for i, cpr in enumerate(paths['BASE']):
            n = len(months) - i
            growth = (1 + j) ** n
            scheduled = balance if n == 1 else balance * j * growth / (growth - 1) - j * balance
            smm = 1 - (1 - cpr) ** (Decimal(1) / 12)
            prepaid = smm * (balance - scheduled)
            closing = balance - scheduled - prepaid
            for name, value in zip(flows, (cpr, smm, balance, j * balance, scheduled, prepaid, Decimal(0), closing)):
                flows[name].append(text(value))
            balance = closing
        base.update(flows)
    return base, mono


def scenario_views() -> tuple[dict[str, dict[str, list[str]]], dict[str, dict[str, list[str]]]]:
    views = {loan_id: scenario_view(loan_id) for loan_id in VIEW_LOANS}
    return {k: v[0] for k, v in views.items()}, {k: v[1] for k, v in views.items()}


def pool_counterexample() -> dict[str, list[str]]:
    """Month ends where the pool CPR of the POOL_BOOK book is out of the per-loan order (M23).

    Every loan of the book is a FIXED bullet maturing in one month, with no ramp and flat
    seasonal factors, so its PM1 CPR is constant over the projection and, as M23 requires, no
    higher under a parallel up shock of POOL_SHOCK than under BASE and no lower under the down
    shock. Balances fall by (1 - SMM) each month; the pool SMM sum SMM x balance / sum balance,
    of which pool CPR is an increasing function, weights the loans by balances that differ by
    scenario. The maturity month, with no exposure left to prepay, is left out.
    """
    folder = FIXTURES / POOL_BOOK
    settings = {row['name']: Decimal(row['value']) for row in rows(folder / 'settings.csv')}
    loans = {row['loan_id']: row for row in rows(folder / 'loans.csv')}
    positions = rows(folder / 'positions.csv')
    as_of = month(positions[0]['as_of_date'])
    maturity = month(loans[positions[0]['loan_id']]['maturity_date'])
    curve = next(Decimal(row['rate']) for row in rows(folder / 'market_rates.csv') if month(row['as_of_date']) == as_of)
    assert settings['b'] == 0 and settings['lag'] == 1 and settings['a_ramp'] == 0
    assert all(settings[f'season_{m:02d}'] == 1 for m in range(1, 13))
    for position in positions:
        loan = loans[position['loan_id']]
        assert month(position['as_of_date']) == as_of and month(loan['maturity_date']) == maturity
        assert (loan['rate_type'], loan['amortisation'], loan['penalty_type']) == ('FIXED', 'BULLET', 'NONE')
        assert loan['currency'] == 'EUR' and curve - POOL_SHOCK >= 0
    months = list(range(as_of + 1, maturity))
    pools: dict[str, list[Decimal]] = {}
    with localcontext(Context(prec=60)):
        for name, shock in (('PAR_DOWN', -POOL_SHOCK), ('BASE', Decimal(0)), ('PAR_UP', POOL_SHOCK)):
            smm: dict[str, Decimal] = {}
            balance: dict[str, Decimal] = {}
            for position in positions:
                incentive = Decimal(position['client_rate']) - (curve + shock + settings['margin'])
                logistic = 1 / (1 + (-settings['k'] * (incentive - settings['x0'])).exp())
                cpr = min(Decimal(1), max(Decimal(0), settings['c_min'] + (settings['c_max'] - settings['c_min'])
                                          * logistic))
                smm[position['loan_id']] = 1 - (1 - cpr) ** (Decimal(1) / 12)
                balance[position['loan_id']] = Decimal(position['balance'])
            pools[name] = []
            for _ in months:
                exposure = sum(balance.values(), Decimal(0))
                pools[name].append(sum((smm[i] * balance[i] for i in balance), Decimal(0)) / exposure)
                balance = {i: b * (1 - smm[i]) for i, b in balance.items()}
    return {'up_above_base': [month_end(m) for m, up, base in zip(months, pools['PAR_UP'], pools['BASE'])
                              if up > base],
            'down_below_base': [month_end(m) for m, down, base in zip(months, pools['PAR_DOWN'], pools['BASE'])
                                if down < base]}


def derive() -> dict[str, dict[str, object]]:
    base_view, mono_view = scenario_views()
    return {
        'CF-SCHED-01': {'loans': derive_book('CF-SCHED-01', False)},
        'CF-PREPAY-01': {'loans': derive_book('CF-PREPAY-01', True)},
        'CF-RESET-01': {'loans': derive_book('CF-RESET-01', False)},
        'SCN-BASE-01': {'views': base_view},
        'SCN-MONO-01': {'views': mono_view, 'pool_out_of_order': pool_counterexample()},
    }


if __name__ == '__main__':
    print(json.dumps(derive(), indent=2))
