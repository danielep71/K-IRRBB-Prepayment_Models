"""Derive the expected values of INC-CALC-01, INC-CURVE-01, SCN-FLOOR-01 and SCN-GAMMA-01 exactly.

Run offline: ``python tests/reference/derive_inc_scn.py`` prints the values that those expected
files hold; tools/test_reference_inc_scn.py checks that the committed files still equal this
derivation. It reads the fixtures with the csv module and computes in fractions.Fraction, so
every value is exact; it does not import incentive.py or overlay.py and finds curve nodes by
bracketing in months rather than by walking sorted segments. A value whose denominator has
only the factors 2 and 5 is written as a plain decimal, any other as ``numerator/denominator``.

The refinancing rate R enters the incentive as quoted on its configured series, interpolated
linearly in rate and held flat outside them, with no compounding conversion (decision M19,
amending M3). INC-CURVE-01 also holds conversion controls: the values R would take under
conventions that M19 rules out, computed in decimal at 60 significant digits and rounded
half-even to 40, so that the test can show that every query separates them from the quoted
rate. The term ends of INC-CALC-01 and the rate dates of INC-LAG-01 are hand assignments
written into their expected files directly.
"""
from __future__ import annotations

import csv
import json
from datetime import date, timedelta
from decimal import Context, Decimal, localcontext
from fractions import Fraction
from pathlib import Path

FIXTURES = Path(__file__).resolve().parents[1] / 'fixtures'
INC_CALC_SERIES = ['EUR_SWAP_120M', 'EUR_SWAP_12M', 'EUR_SWAP_60M', 'USD_SWAP_36M', 'USD_SWAP_84M']
INC_CALC_MARGINS = {'MTG_FIX': '0.005', 'MTG_RST': '0.0075', 'CON_FIX': '0.012'}
INC_CURVE_SERIES = ['EUR_SWAP_120M', 'EUR_SWAP_12M', 'EUR_SWAP_60M', 'EUR_SWAP_24M', 'USD_SWAP_120M',
                    'USD_SWAP_12M']
COMPOUNDING = 'M19: R as quoted on its configured series, linear in rate, flat outside; no conversion'
DIGITS = 40
GAMMA = {'PAR_UP': '0.8', 'STEEPENER': '0.8', 'SHORT_UP': '0.8', 'PAR_DOWN': '1.2', 'FLATTENER': '1.2',
         'SHORT_DOWN': '1.2'}


def text(value: Fraction) -> str:
    """Plain decimal when the value terminates, otherwise ``numerator/denominator``."""
    rest = value.denominator
    for factor in (2, 5):
        while rest % factor == 0:
            rest //= factor
    if rest != 1:
        return str(value)
    exact = Decimal(value.numerator) / Decimal(value.denominator)
    return format(exact.normalize(), 'f') if value else '0'


def decimal_text(value: Decimal) -> str:
    """value rounded half-even to DIGITS significant digits, in plain notation."""
    rounded = Context(prec=DIGITS).plus(value)
    return format(rounded, 'f') if rounded else '0'


def rows(case: str, name: str) -> list[dict[str, str]]:
    with (FIXTURES / case / name).open(encoding='utf-8', newline='') as handle:
        return list(csv.DictReader(handle))


def previous_month_end(t: date) -> date:
    """t - 1 month for a month end t: the day before the first of t's month."""
    return t.replace(day=1) - timedelta(days=1)


def configured_nodes(market: list[dict[str, str]], series: list[str], s: str, currency: str) -> dict[int, Fraction]:
    """Tenor in months -> quoted rate of each configured series of the currency at month end s."""
    nodes = {int(r['tenor_months']): Fraction(r['rate']) for r in market
             if r['rate_id'] in series and r['currency'] == currency and r['as_of_date'] == s}
    if not nodes:
        raise ValueError(f'no configured {currency} series at {s}')
    return nodes


def bracket(tenors: list[int], months: Fraction) -> tuple[int, int, Fraction]:
    """The tenors around T x 12 months and the weight of the upper one; flat beyond the outermost."""
    below = [tenor for tenor in tenors if tenor <= months]
    above = [tenor for tenor in tenors if tenor >= months]
    if not below:
        return min(tenors), min(tenors), Fraction(0)
    if not above:
        return max(tenors), max(tenors), Fraction(0)
    low, high = max(below), min(above)
    return low, high, Fraction(0) if low == high else (months - low) / (high - low)


def curve_rate(nodes: dict[int, Fraction], term_years: Fraction) -> Fraction:
    """R(s, T) exactly: linear in rate between the bracketing nodes."""
    low, high, weight = bracket(list(nodes), term_years * 12)
    return nodes[low] + (nodes[high] - nodes[low]) * weight


def decimal_curve_rate(nodes: dict[int, Decimal], term_years: Fraction) -> Decimal:
    """The same interpolation on decimal node values, in the current decimal context."""
    low, high, weight = bracket(list(nodes), term_years * 12)
    return nodes[low] + (nodes[high] - nodes[low]) * Decimal(weight.numerator) / Decimal(weight.denominator)


def inc_calc() -> dict[str, object]:
    market = rows('INC-CALC-01', 'market_rates.csv')
    result: dict[str, dict[str, str]] = {}
    for month in rows('INC-CALC-01', 'loan_months.csv'):
        s = previous_month_end(date.fromisoformat(month['as_of_date']))
        client, term = Fraction(month['client_rate']), Fraction(month['term_years'])
        rate = curve_rate(configured_nodes(market, INC_CALC_SERIES, s.isoformat(), month['currency']), term)
        margin = Fraction(INC_CALC_MARGINS[month['segment']])
        value = Fraction(month['penalty_value'] or 0)
        charge = {'NONE': Fraction(0), 'PCT': value / max(term, Fraction(1)),
                  'MONTHS_INTEREST': value * client / 12 / max(term, Fraction(1))}[month['penalty_type']]
        result[f'{month["loan_id"]}|{month["as_of_date"]}'] = {
            'rate_date': s.isoformat(), 'refinancing_rate': text(rate), 'margin': text(margin),
            'penalty': text(charge), 'incentive': text(client - (rate + margin) - charge)}
    return {'settings': {'lag_months': 1, 'refi_curve_series': INC_CALC_SERIES, 'margins': INC_CALC_MARGINS,
                         'compounding': COMPOUNDING},
            'incentives': result}


def monthly_from_annual(rate: Decimal) -> Decimal:
    """12((1 + R)^(1/12) - 1): R read as annually compounded, restated monthly."""
    return 12 * ((1 + rate) ** (Decimal(1) / Decimal(12)) - 1)


def monthly_from_continuous(rate: Decimal) -> Decimal:
    """12(e^(R/12) - 1): R read as continuously compounded, restated monthly."""
    return 12 * ((rate / 12).exp() - 1)


def continuous_from_annual(rate: Decimal) -> Decimal:
    """ln(1 + R): R read as annually compounded, restated continuously."""
    return (1 + rate).ln()


def conversion_controls(nodes: dict[int, Fraction], term_years: Fraction) -> dict[str, str]:
    """R under conventions that M19 rules out: the interpolated rate converted, or each series first."""
    with localcontext(Context(prec=DIGITS + 20)):
        quoted = {tenor: Decimal(rate.numerator) / Decimal(rate.denominator) for tenor, rate in nodes.items()}
        rate = decimal_curve_rate(quoted, term_years)
        values = {'monthly_from_annual': monthly_from_annual(rate),
                  'monthly_from_continuous': monthly_from_continuous(rate),
                  'continuous_from_annual': continuous_from_annual(rate),
                  'monthly_from_annual_by_series': decimal_curve_rate(
                      {tenor: monthly_from_annual(value) for tenor, value in quoted.items()}, term_years)}
    return {name: decimal_text(value) for name, value in values.items()}


def inc_curve() -> dict[str, object]:
    market = rows('INC-CURVE-01', 'market_rates.csv')
    rates: dict[str, str] = {}
    controls: dict[str, dict[str, str]] = {}
    for query in rows('INC-CURVE-01', 'queries.csv'):
        nodes = configured_nodes(market, INC_CURVE_SERIES, query['as_of_date'], query['currency'])
        term = Fraction(query['term_years'])
        rates[query['label']] = text(curve_rate(nodes, term))
        for name, value in conversion_controls(nodes, term).items():
            controls.setdefault(name, {})[query['label']] = value
    return {'settings': {'refi_curve_series': INC_CURVE_SERIES, 'compounding': COMPOUNDING}, 'rates': rates,
            'conversion_controls': controls}


def scn_floor() -> dict[str, object]:
    points: dict[str, dict[str, str]] = {}
    for point in rows('SCN-FLOOR-01', 'points.csv'):
        maturity, observed = Fraction(point['maturity_years']), Fraction(point['observed'])
        shocked = Fraction(point['shocked'])
        floor = min(observed, min(Fraction(0), Fraction(-150, 10_000) + Fraction(3, 10_000) * maturity))
        points[point['label']] = {'floor': text(floor), 'floored': text(max(shocked, floor))}
    return {'points': points}


def scn_gamma() -> dict[str, object]:
    base = {row['label']: Fraction(row['cpr_base']) for row in rows('SCN-GAMMA-01', 'cpr_base.csv')}
    cpr = {scenario: {label: text(min(Fraction(1), Fraction(gamma) * value)) for label, value in base.items()}
           for scenario, gamma in GAMMA.items()}
    cpr['BASE'] = {label: text(value) for label, value in base.items()}
    return {'gamma': GAMMA, 'cpr': cpr}


def derive() -> dict[str, dict[str, object]]:
    return {'INC-CALC-01': inc_calc(), 'INC-CURVE-01': inc_curve(), 'SCN-FLOOR-01': scn_floor(),
            'SCN-GAMMA-01': scn_gamma()}


if __name__ == '__main__':
    print(json.dumps(derive(), indent=2))
