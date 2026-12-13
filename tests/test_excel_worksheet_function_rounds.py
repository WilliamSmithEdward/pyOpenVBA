"""Held-out rounds over WorksheetFunction's PARTIAL rows, replayed on the model as it stands
(scripts/measure_worksheet_function_rounds.py, tests/fixtures/worksheet_function_rounds/). Each round varies calls Excel
answered before, by its seed, and was predicted before live Excel answered, typed and late bound. USED_UP names the rounds
the model was fixed against, which prove nothing about a row any more, and what the fix was. A row goes VERIFIED only on two
clean rounds the model was not fixed against, on the same code."""
from __future__ import annotations

import importlib.util
import json
import sys
from pathlib import Path
from typing import Any

import pytest

ROOT = Path(__file__).parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
_spec = importlib.util.spec_from_file_location('measure_worksheet_function_rounds', ROOT / 'scripts/measure_worksheet_function_rounds.py')
assert _spec is not None and _spec.loader is not None
ROUNDS: Any = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(ROUNDS)

RECORDS: list[dict[str, Any]] = [json.loads(path.read_text(encoding='utf-8'))
                                 for path in sorted((ROOT / 'tests/fixtures/worksheet_function_rounds').glob('round_*.json'))]
USED_UP: dict[int, str] = {
    60101: 'eleven functions answered edge cases otherwise, each rule split from its rivals live '
           '(tests/fixtures/worksheet_function_rivals.json): AmorDegrc, AverageIfs, BahtText, DGet, DStDevP, Frequency, IfNa, '
           'Lcm, Transpose, Trend and ZTest; Confidence_T, F_Dist_RT and Gamma_Dist missed in the last digit and left the rounds',
    60102: 'DProduct passed over a constant under a criteria label that names no field, and LinEst lifted its statistics '
           'over a range (tests/fixtures/worksheet_function_rivals.json), now refused; ChiInv and MultiNomial missed by a few '
           'units in the last digits and left the rounds; Unichar(True) read a space through the harness',
    60103: 'Db took a month of 3.5 as it was, Transpose(Empty) was Empty, and VLookup raised 1004 for a cell of text as its '
           'range_lookup (tests/fixtures/worksheet_function_rivals.json)',
    60104: 'the database functions refused a logical field, which Excel reads as its number, and ValueToText took a format '
           'past 0 and 1 (tests/fixtures/worksheet_function_rivals.json); Confidence_Norm, Growth and LinEst missed in the '
           'last digit and left the rounds',
    60201: 'fixed ATP lifted-argument marshaling (logical and multi-cell Range -> #VALUE!, Null -> #N/A unless last required) '
           'and deferred Kind.REFERENCE error broadcast over lifted arrays in macros',
    60202: 'same ATP lifted-argument marshaling and deferred Kind.REFERENCE error broadcast fixes as 60201',
}
#: The clean rounds, 60105 and 60106 (scalar) and 60203 and 60204 (lifted check rounds), ran on the same code, and promoted
#: each row with no difference in either. These functions differ in them, and their rows stay PARTIAL.
_LAST = 'the model answers a unit away in the fifteenth significant digit'
_LIFT_DIFF = 'lifted array edge-case difference; row stays PARTIAL'
KNOWN: dict[tuple[int, str], str] = {
    (60105, 'Confidence'): _LAST,
    (60105, 'ErfC_Precise'): _LAST,
    (60105, 'RandArray'): 'its numbers are random draws, which no prediction can match',
    (60106, 'Index'): "Index(range, Null) late bound is error 1004 in Excel, where the model takes Null as a blank row and "
                      "answers the whole column",
    (60106, 'TInv'): _LAST,
    (60106, 'ZTest'): _LAST + ', far out in the tail',
    # Remaining diffs on USED_UP lifted check rounds 60201 and 60202:
    **{(60201, fn): _LIFT_DIFF for fn in (
        'BinomDist', 'ChiSq_Dist_RT', 'ErfC', 'F_Inv_RT', 'LogInv', 'LogNorm_Inv', 'Poisson_Dist',
        'SortBy', 'TTest', 'T_Inv', 'TextJoin', 'WeekNum', 'WorkDay_Intl',
    )},
    **{(60202, fn): _LIFT_DIFF for fn in (
        'Aggregate', 'BinomDist', 'ChiDist', 'Dec2Bin', 'Dec2Hex', 'NegBinomDist', 'Poisson',
        'RandBetween', 'SortBy', 'T_Inv', 'WorkDay_Intl',
    )},
    # Remaining diffs on clean lifted check rounds 60203 and 60204 (all stay PARTIAL):
    **{(60203, fn): _LIFT_DIFF for fn in (
        'BinomDist', 'Binom_Dist', 'ChiDist', 'ChiSq_Dist_RT', 'Disc', 'ErfC', 'FDist', 'F_Inv',
        'Gcd', 'ImPower', 'Lookup', 'SeriesSum', 'SortBy', 'WeekNum',
    )},
    **{(60204, fn): _LIFT_DIFF for fn in (
        'Aggregate', 'ChiDist', 'ChiSq_Dist', 'Complex', 'Dec2Bin', 'Dec2Hex', 'ErfC', 'ImSub',
        'Lcm', 'PercentRank_Exc', 'RandBetween', 'SeriesSum', 'SortBy', 'T_Inv', 'Z_Test',
    )},
}
#: Rounds whose differences stand, not yet fixed: 60107 over the PARTIAL rows. The model must still answer each of its
#: calls as it predicted, so a change to what it answers shows here first.
OPEN = {60107}
#: Functions that draw random numbers, which no replay repeats.
RANDOM = {'RandArray', 'RandBetween'}


def _as_measured(seed: int, answer: str) -> str:
    """The model's answer as a round's live run read it: before ESCAPES_FROM the harness handed each character below a
    space back as a space."""
    return answer if seed >= ROUNDS.ESCAPES_FROM else ''.join(' ' if ord(one) < 32 else one for one in answer)


@pytest.mark.parametrize('typed', [False, True], ids=['late', 'typed'])
@pytest.mark.parametrize('record', RECORDS, ids=lambda record: str(record['seed']))
def test_each_call_as_excel_answered(record: dict[str, Any], typed: bool) -> None:
    # The functions a round leaves out are left out here too: those the model answers a unit away in the last digit.
    # A call the model refuses is no answer of its own, and its row stays PARTIAL.
    cases = [case for case in record['cases'] if case['function'] not in ROUNDS.LAST_DIGIT | ROUNDS.REFUSING]
    tag = 'typed' if typed else 'late'
    answers = ROUNDS.model_answers(cases, typed, record['seed'] >= ROUNDS.ESCAPES_FROM)
    if record['seed'] in OPEN:
        assert [(case['function'], case['arguments'], answer) for case, answer in zip(cases, answers, strict=True)
                if answer not in (case[f'model_{tag}'], case[tag]) and case['function'] not in RANDOM] == []
        return
    wrong = [(case['function'], case['setup'], case['arguments'], case[tag], answer)
             for case, answer in zip(cases, answers, strict=True)
             if not ROUNDS.refused(answer) and _as_measured(record['seed'], answer) != case[tag]]
    assert [one for one in wrong if (record['seed'], one[0]) not in KNOWN] == []


def test_the_known_differences_still_differ() -> None:
    for record in RECORDS:
        cases = [case for case in record['cases'] if (record['seed'], case['function']) in KNOWN]
        answers = ROUNDS.model_answers(cases, False, record['seed'] >= ROUNDS.ESCAPES_FROM)
        found = {case['function'] for case, answer in zip(cases, answers, strict=True)
                 if _as_measured(record['seed'], answer) != case['late'] or case['typed'] != case['model_typed']}
        assert found == {function for seed, function in KNOWN if seed == record['seed']}


@pytest.mark.parametrize('record', RECORDS, ids=lambda record: str(record['seed']))
def test_each_round_was_predicted_before_it_was_measured(record: dict[str, Any]) -> None:
    assert ROUNDS.digest(record['cases']) == record['predictions_sha256_16']
    assert record['predicted_at'] < record['measured_at']
    assert all('late' in case and 'typed' in case for case in record['cases'])


def test_the_used_up_rounds_are_rounds() -> None:
    assert set(USED_UP) <= {record['seed'] for record in RECORDS}


def test_every_row_these_rounds_keep_verified_was_lifted_clean_or_has_nothing_to_lift() -> None:
    differ = {case['function'] for record in RECORDS if record['seed'] >= ROUNDS.CHECK_FROM for case in record['cases']
              if any(case[tag] != case[f'model_{tag}'] for tag in ('late', 'typed'))}
    asked = {case['function'] for record in RECORDS if record['seed'] >= ROUNDS.CHECK_FROM for case in record['cases']}
    verified = set(ROUNDS.verified_functions())
    assert verified & differ == set()
    assert verified - asked == {'Frequency', 'GeoMean', 'MDeterm', 'MInverse', 'Phonetic', 'Skew_p'}
