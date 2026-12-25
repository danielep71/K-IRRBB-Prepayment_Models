"""Write a synthetic import, large enough to time the import staging (#255).

The three files follow docs/methodology/DATA_CONTRACT.md and hold no real
data: loan IDs, balances, rates and events come from a seeded generator, so
the same arguments always write the same bytes. Every import is meant to be
accepted (no error); the warnings and outcomes come from the generated
events. Each size goes into its own folder, n<loans>, with a perf_import.txt
that names the data window and the currency allowlist for the timing
harness tools/PERF_ImportStaging.bas.

usage: python tools/make_perf_import.py --out build/perf-import
       [--loans 250,500,1000,2000] [--months 120] [--seed 255]
"""
from __future__ import annotations

import argparse
import calendar
import hashlib
import random
import sys
from dataclasses import dataclass
from datetime import date
from pathlib import Path

LOANS, PANEL, RATES, MANIFEST = 'loans.csv', 'loan_panel.csv', 'market_rates.csv', 'perf_import.txt'
LOANS_HEADER = ('loan_id,segment,currency,origination_date,maturity_date,original_balance,rate_type,'
                'fixed_until,reset_months,amortisation,payment_months,penalty_type,penalty_value,predecessor_id')
PANEL_HEADER = 'as_of_date,loan_id,balance,client_rate,scheduled_principal,prepaid_principal,other_change,event'
RATES_HEADER = 'as_of_date,rate_id,currency,tenor_months,rate'
SEGMENTS = ('MTG_FIX', 'CON_FIX', 'SME_FIX')
CURRENCIES = ('EUR', 'USD')
TENORS = (12, 60, 120)
WINDOW_START = date(2015, 1, 31)
# Monthly event probabilities of a loan that is not in its maturity month.
P_FULL, P_PARTIAL, P_DEFAULT = 0.004, 0.01, 0.0005


@dataclass(frozen=True)
class Size:
    loans: int
    months: int
    seed: int


def month_end(year: int, month: int) -> date:
    return date(year, month, calendar.monthrange(year, month)[1])


def add_months(value: date, months: int) -> date:
    """The month end `months` after the month of value."""
    index = value.year * 12 + value.month - 1 + months
    return month_end(index // 12, index % 12 + 1)


def mid_month(value: date) -> date:
    return date(value.year, value.month, 15)


def money(cents: int) -> str:
    return f'{cents // 100}.{cents % 100:02d}'


def generate(size: Size) -> dict[str, str]:
    """The text of the three files and the manifest for one size."""
    rng = random.Random(size.seed * 1_000_003 + size.loans)
    months = [add_months(WINDOW_START, k) for k in range(size.months)]
    window_end = months[-1]
    loans = [LOANS_HEADER]
    panel: list[tuple[date, str]] = []
    for number in range(1, size.loans + 1):
        loans.append(write_loan(rng, f'L{number:07d}', months, panel))
    panel.sort(key=lambda row: row[0])
    rates = [RATES_HEADER]
    for as_of in months:
        for currency in CURRENCIES:
            for tenor in TENORS:
                rates.append(f'{as_of},{currency}_SWAP_{tenor}M,{currency},{tenor},0.{rng.randint(50, 450):04d}')
    manifest = [f'window_start={WINDOW_START}', f'window_end={window_end}', f'allowlist={",".join(CURRENCIES)}',
                f'loans={size.loans}', f'panel_rows={len(panel)}', f'months={size.months}', f'seed={size.seed}']
    return {LOANS: lines(loans), PANEL: lines([PANEL_HEADER] + [text for _, text in panel]),
            RATES: lines(rates), MANIFEST: lines(manifest)}


def write_loan(rng: random.Random, loan_id: str, months: list[date], panel: list[tuple[date, str]]) -> str:
    """Append the panel rows of one loan and return its register line."""
    term = rng.randint(24, 360)
    if rng.random() < 0.2:
        # Originated inside the window: the first row is the origination month.
        first = rng.randrange(0, max(1, len(months) * 2 // 3))
        origination = mid_month(months[first])
        age = 0
    else:
        first = 0
        age = rng.randint(1, min(60, term - 1))
        origination = mid_month(add_months(months[0], -age))
    maturity_month = add_months(origination, term)
    original = rng.randint(5_000_000, 50_000_000)
    rate = f'0.{rng.randint(100, 600):04d}'
    balance = original if age == 0 else original * (term - age) // term
    segment, currency = rng.choice(SEGMENTS), rng.choices(CURRENCIES, weights=(4, 1))[0]
    for as_of in months[first:]:
        remaining = (maturity_month.year - as_of.year) * 12 + maturity_month.month - as_of.month + 1
        scheduled = balance // remaining
        draw = rng.random()
        prepaid, event = 0, 'NONE'
        if as_of == maturity_month:
            scheduled, event = balance, 'MATURITY'
        elif draw < P_FULL:
            prepaid, event = balance - scheduled, 'FULL'
        elif draw < P_FULL + P_PARTIAL:
            prepaid, event = (balance - scheduled) * rng.randint(5, 25) // 100, 'PARTIAL'
            event = event if prepaid > 0 else 'NONE'
        elif draw < P_FULL + P_PARTIAL + P_DEFAULT:
            event = 'DEFAULT'
        balance -= scheduled + prepaid
        panel.append((as_of, f'{as_of},{loan_id},{money(balance)},{rate},{money(scheduled)},{money(prepaid)},0,{event}'))
        if event in ('FULL', 'MATURITY', 'DEFAULT'):
            break
    return (f'{loan_id},{segment},{currency},{origination},{mid_month(maturity_month)},{money(original)},'
            f'FIXED,,,ANNUITY,1,NONE,,')


def lines(rows: list[str]) -> str:
    return '\r\n'.join(rows) + '\r\n'


def write(out: Path, size: Size) -> Path:
    folder = out / f'n{size.loans:05d}'
    folder.mkdir(parents=True, exist_ok=True)
    for name, text in generate(size).items():
        (folder / name).write_bytes(text.encode('ascii'))
    return folder


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='Write synthetic imports to time the import staging (#255).')
    parser.add_argument('--out', type=Path, required=True, help='folder for the n<loans> folders')
    parser.add_argument('--loans', default='250,500,1000,2000', help='comma-separated loan counts')
    parser.add_argument('--months', type=int, default=120, help='months in the data window')
    parser.add_argument('--seed', type=int, default=255)
    args = parser.parse_args(argv)
    counts = [int(text) for text in args.loans.split(',')]
    if not counts or min(counts) < 1 or not 2 <= args.months <= 600:
        parser.error('loans must be positive and months between 2 and 600')
    for loans in counts:
        folder = write(args.out, Size(loans, args.months, args.seed))
        digest = hashlib.sha256(b''.join((folder / name).read_bytes() for name in (LOANS, PANEL, RATES)))
        print(f'{folder}: {loans} loans, sha256 {digest.hexdigest()[:16]}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
