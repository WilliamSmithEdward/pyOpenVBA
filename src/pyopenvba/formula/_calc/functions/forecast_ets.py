"""Exponential Triple Smoothing (ETS AAA) forecasting functions:
FORECAST.ETS, FORECAST.ETS.CONFINT, FORECAST.ETS.SEASONALITY, FORECAST.ETS.STAT.
"""

from __future__ import annotations

import math
from dataclasses import dataclass

from pyopenvba.formula._calc.cells import CellError
from pyopenvba.formula._calc.evaluator import Context
from pyopenvba.formula._calc.functions.arithmetic import checked
from pyopenvba.formula._calc.functions.common import matrix
from pyopenvba.formula._calc.functions.distributions import NORM_S_INV
from pyopenvba.formula._calc.registry import R, V, function
from pyopenvba.formula._calc.values import (
    NA,
    NUM,
    VALUE,
    Empty,
    ExcelError,
    Scalar,
    Value,
)


def _flat_cells(context: Context, value: Value) -> list[Scalar]:
    grid = matrix(context, value)
    return [cell for row in grid.rows for cell in row]


def _opt_int(context: Context, value: Scalar | None, default: int) -> int:
    if value is None or isinstance(value, Empty):
        return default
    if isinstance(value, CellError):
        raise ExcelError(value)
    return int(math.trunc(context.number(value)))


def _opt_float(context: Context, value: Scalar | None, default: float) -> float:
    if value is None or isinstance(value, Empty):
        return default
    if isinstance(value, CellError):
        raise ExcelError(value)
    return context.number(value)


def _aggregate(values: list[float], raw_count: int, mode: int) -> float:
    if mode == 1:  # AVERAGE
        return sum(values) / len(values)
    if mode == 2:  # COUNT
        return float(len(values))
    if mode == 3:  # COUNTA
        return float(raw_count)
    if mode == 4:  # MAX
        return max(values)
    if mode == 5:  # MEDIAN
        ordered = sorted(values)
        mid = len(ordered) // 2
        if len(ordered) % 2 == 1:
            return ordered[mid]
        return 0.5 * (ordered[mid - 1] + ordered[mid])
    if mode == 6:  # MIN
        return min(values)
    if mode == 7:  # SUM
        return sum(values)
    raise ExcelError(NUM)


@dataclass(frozen=True)
class _Series:
    times: list[float]
    values: list[float]
    step: float


def _prepare_series(
    context: Context,
    values_arg: Value,
    timeline_arg: Value,
    data_completion: int,
    aggregation: int,
) -> _Series:
    if data_completion not in (0, 1):
        raise ExcelError(NUM)
    if aggregation < 1 or aggregation > 7:
        raise ExcelError(NUM)

    val_cells = _flat_cells(context, values_arg)
    time_cells = _flat_cells(context, timeline_arg)
    if len(val_cells) != len(time_cells) or len(val_cells) < 2:
        raise ExcelError(NA)

    buckets: dict[float, list[float]] = {}
    raw_counts: dict[float, int] = {}
    has_missing: dict[float, bool] = {}

    for v_cell, t_cell in zip(val_cells, time_cells, strict=True):
        if isinstance(t_cell, CellError):
            raise ExcelError(t_cell)
        if isinstance(v_cell, CellError):
            raise ExcelError(v_cell)
        if isinstance(t_cell, Empty):
            raise ExcelError(VALUE)
        t_val = context.number(t_cell)
        if t_val not in buckets:
            buckets[t_val] = []
            raw_counts[t_val] = 0
            has_missing[t_val] = False
        if isinstance(v_cell, Empty):
            has_missing[t_val] = True
        else:
            y_val = context.number(v_cell)
            buckets[t_val].append(y_val)
            raw_counts[t_val] += 1

    sorted_times = sorted(buckets)
    if len(sorted_times) < 2:
        raise ExcelError(NUM)

    diffs = [sorted_times[i + 1] - sorted_times[i] for i in range(len(sorted_times) - 1)]
    positive_diffs = [d for d in diffs if d > 0.0]
    if not positive_diffs:
        raise ExcelError(NUM)
    step = min(positive_diffs)
    if step <= 0.0:
        raise ExcelError(NUM)

    # Check step consistency (every gap must be a near-integer multiple of step).
    tol = max(1e-6, abs(step) * 1e-4)
    start_t = sorted_times[0]
    end_t = sorted_times[-1]
    span = round((end_t - start_t) / step)
    if span < 1 or span > 100_000:
        raise ExcelError(NUM)

    grid_values: list[float | None] = [None] * (span + 1)
    for t_val in sorted_times:
        pos_f = (t_val - start_t) / step
        pos = round(pos_f)
        if abs(pos_f - pos) * step > tol or pos < 0 or pos > span:
            raise ExcelError(NUM)
        vals = buckets[t_val]
        if vals:
            grid_values[pos] = _aggregate(vals, raw_counts[t_val], aggregation)
        else:
            grid_values[pos] = None

    missing_count = sum(1 for v in grid_values if v is None)
    if missing_count > 0.3 * len(grid_values):
        raise ExcelError(NUM)

    # Fill missing points.
    filled: list[float] = []
    n = len(grid_values)
    for idx in range(n):
        val = grid_values[idx]
        if val is not None:
            filled.append(val)
        elif data_completion == 0:
            filled.append(0.0)
        else:
            # Linear interpolation between nearest previous and next non-missing points.
            prev_i = idx - 1
            while prev_i >= 0 and grid_values[prev_i] is None:
                prev_i -= 1
            next_i = idx + 1
            while next_i < n and grid_values[next_i] is None:
                next_i += 1
            if prev_i >= 0 and next_i < n:
                p_val = grid_values[prev_i]
                n_val = grid_values[next_i]
                assert p_val is not None and n_val is not None
                frac = (idx - prev_i) / (next_i - prev_i)
                filled.append(p_val + frac * (n_val - p_val))
            elif prev_i >= 0:
                p_val = grid_values[prev_i]
                assert p_val is not None
                filled.append(p_val)
            elif next_i < n:
                n_val = grid_values[next_i]
                assert n_val is not None
                filled.append(n_val)
            else:
                filled.append(0.0)

    times = [start_t + i * step for i in range(n)]
    return _Series(times=times, values=filled, step=step)


def _detect_seasonality(values: list[float]) -> int:
    """Detect dominant additive seasonal period via detrended autocorrelation."""
    n = len(values)
    max_lag = min(8760, n // 2)
    if max_lag < 2:
        return 0

    # Remove linear trend so trend doesn't dominate autocorrelation.
    mean_x = (n - 1) / 2.0
    mean_y = sum(values) / n
    sxx = sum((i - mean_x) ** 2 for i in range(n))
    sxy = sum((i - mean_x) * (values[i] - mean_y) for i in range(n))
    slope = sxy / sxx if sxx > 0.0 else 0.0
    intercept = mean_y - slope * mean_x
    detrended = [values[i] - (intercept + slope * i) for i in range(n)]

    var = sum(d * d for d in detrended)
    if var <= 1e-18:
        return 0

    best_lag = 0
    best_r = 0.0
    for lag in range(2, max_lag + 1):
        # Need at least 2 full cycles for reliable seasonality detection.
        if n < 2 * lag:
            continue
        cov = sum(detrended[i] * detrended[i + lag] for i in range(n - lag))
        r = cov / var
        if r > best_r:
            best_r = r
            best_lag = lag

    # Require a clear positive periodic peak (and prefer the smallest fundamental period).
    if best_r < 0.25 or best_lag < 2:
        return 0
    # Check if a divisor of best_lag has nearly identical autocorrelation (fundamental period).
    for div in range(2, best_lag):
        if best_lag % div == 0 and n >= 2 * div:
            cov_d = sum(detrended[i] * detrended[i + div] for i in range(n - div))
            if cov_d / var >= 0.9 * best_r:
                return div
    return best_lag


@dataclass(frozen=True)
class _ETSModel:
    alpha: float
    beta: float
    gamma: float
    period: int
    level: float
    trend: float
    seasonals: list[float]
    fitted: list[float]
    rmse: float
    mae: float
    smape: float
    mase: float


def _run_ets(
    y: list[float],
    period: int,
    alpha: float,
    beta: float,
    gamma: float,
) -> tuple[float, float, list[float], list[float], float]:
    n = len(y)
    if period < 2:
        level = y[0]
        trend = (y[1] - y[0]) if n >= 2 else 0.0
        fitted: list[float] = [y[0]]
        sq_err = 0.0
        for t in range(1, n):
            pred = level + trend
            fitted.append(pred)
            err = y[t] - pred
            sq_err += err * err
            prev_level = level
            level = alpha * y[t] + (1.0 - alpha) * (level + trend)
            trend = beta * (level - prev_level) + (1.0 - beta) * trend
        rmse = math.sqrt(sq_err / max(1, n - 1))
        return level, trend, [0.0], fitted, rmse

    m = period
    # Initial level, trend, and seasonal components from first cycle(s).
    first_mean = sum(y[:m]) / m
    if n >= 2 * m:
        second_mean = sum(y[m : 2 * m]) / m
        trend = (second_mean - first_mean) / m
    elif n > m:
        k = n - m
        trend = sum((y[m + i] - y[i]) / m for i in range(k)) / k
    else:
        trend = 0.0
    level = first_mean - trend * (m + 1) / 2.0
    seasonals = [y[i] - (level + trend * (i + 1)) for i in range(m)]
    s_mean = sum(seasonals) / m
    seasonals = [s - s_mean for s in seasonals]

    fitted = []
    sq_err = 0.0
    for t in range(n):
        s_idx = t % m
        pred = level + trend + seasonals[s_idx]
        fitted.append(pred)
        err = y[t] - pred
        sq_err += err * err
        prev_level = level
        level = alpha * (y[t] - seasonals[s_idx]) + (1.0 - alpha) * (level + trend)
        trend = beta * (level - prev_level) + (1.0 - beta) * trend
        seasonals[s_idx] = gamma * (y[t] - level) + (1.0 - gamma) * seasonals[s_idx]

    rmse = math.sqrt(sq_err / n)
    return level, trend, seasonals, fitted, rmse


def _fit_ets(values: list[float], seasonality: int) -> _ETSModel:
    n = len(values)
    if seasonality < 0 or seasonality > 8760:
        raise ExcelError(NUM)
    if seasonality == 1:
        period = _detect_seasonality(values)
    elif seasonality == 0:
        period = 0
    else:
        period = seasonality
        if period >= n:
            raise ExcelError(NUM)

    # Coarse grid search over (alpha, beta, gamma) in [0.001, 0.999].
    grid_a = (0.001, 0.1, 0.25, 0.5, 0.75, 0.95)
    grid_b = (0.001, 0.05, 0.2, 0.5)
    grid_g = (0.001, 0.1, 0.3, 0.6) if period >= 2 else (0.001,)

    best_params = (0.5, 0.001, 0.001)
    best_rmse = math.inf
    for a in grid_a:
        for b in grid_b:
            for g in grid_g:
                _, _, _, _, rmse = _run_ets(values, period, a, b, g)
                if rmse < best_rmse:
                    best_rmse = rmse
                    best_params = (a, b, g)

    # Coordinate refinement.
    a, b, g = best_params
    for delta in (0.1, 0.02, 0.005):
        improved = True
        while improved:
            improved = False
            for idx, cur in enumerate((a, b, g)):
                if idx == 2 and period < 2:
                    continue
                for cand in (max(0.001, cur - delta), min(0.999, cur + delta)):
                    params = [a, b, g]
                    params[idx] = cand
                    _, _, _, _, rmse = _run_ets(values, period, params[0], params[1], params[2])
                    if rmse + 1e-15 < best_rmse:
                        best_rmse = rmse
                        a, b, g = params[0], params[1], params[2]
                        improved = True

    level, trend, seasonals, fitted, rmse = _run_ets(values, period, a, b, g)
    errors = [abs(values[i] - fitted[i]) for i in range(n)]
    mae = sum(errors) / n

    smape_terms: list[float] = []
    for i in range(n):
        denom = abs(values[i]) + abs(fitted[i])
        smape_terms.append(0.0 if denom == 0.0 else 2.0 * abs(values[i] - fitted[i]) / denom)
    smape = sum(smape_terms) / n

    scale_lag = period if period >= 2 and n > period else 1
    naive_err = sum(abs(values[i] - values[i - scale_lag]) for i in range(scale_lag, n)) / max(1, n - scale_lag)
    mase = (mae / naive_err) if naive_err > 0.0 else 0.0

    return _ETSModel(
        alpha=a,
        beta=b,
        gamma=g,
        period=period,
        level=level,
        trend=trend,
        seasonals=seasonals,
        fitted=fitted,
        rmse=rmse,
        mae=mae,
        smape=smape,
        mase=mase,
    )


def _forecast_at(series: _Series, model: _ETSModel, target_date: float) -> float:
    n = len(series.values)
    last_t = series.times[-1]
    if target_date < series.times[0]:
        raise ExcelError(NUM)
    h = (target_date - last_t) / series.step
    if h <= 0.0:
        pos = (target_date - series.times[0]) / series.step
        idx = int(math.floor(pos))
        frac = pos - idx
        if idx >= n - 1:
            return model.fitted[-1]
        return model.fitted[idx] * (1.0 - frac) + model.fitted[idx + 1] * frac

    if model.period < 2:
        return model.level + h * model.trend

    m = model.period
    h_floor = int(math.floor(h))
    frac = h - h_floor
    # Index in seasonals corresponding to time index (n - 1 + k)
    s0 = model.seasonals[(n - 1 + max(1, h_floor)) % m] if h_floor >= 1 else model.seasonals[(n - 1) % m]
    if frac == 0.0:
        return model.level + h * model.trend + s0
    s1 = model.seasonals[(n - 1 + h_floor + 1) % m]
    return model.level + h * model.trend + s0 * (1.0 - frac) + s1 * frac


@function("FORECAST.ETS", V, R, R, V, V, V, minimum=3)
def FORECAST_ETS(
    context: Context,
    target_date: Scalar,
    values: Value,
    timeline: Value,
    seasonality: Scalar | None = None,
    data_completion: Scalar | None = None,
    aggregation: Scalar | None = None,
) -> Value:
    target = context.number(target_date)
    seas = _opt_int(context, seasonality, 1)
    comp = _opt_int(context, data_completion, 1)
    agg = _opt_int(context, aggregation, 1)
    series = _prepare_series(context, values, timeline, comp, agg)
    model = _fit_ets(series.values, seas)
    return checked(_forecast_at(series, model, target))


@function("FORECAST.ETS.CONFINT", V, R, R, V, V, V, V, minimum=3)
def FORECAST_ETS_CONFINT(
    context: Context,
    target_date: Scalar,
    values: Value,
    timeline: Value,
    confidence_level: Scalar | None = None,
    seasonality: Scalar | None = None,
    data_completion: Scalar | None = None,
    aggregation: Scalar | None = None,
) -> Value:
    target = context.number(target_date)
    cl = _opt_float(context, confidence_level, 0.95)
    if not (0.0 < cl < 1.0):
        raise ExcelError(NUM)
    seas = _opt_int(context, seasonality, 1)
    comp = _opt_int(context, data_completion, 1)
    agg = _opt_int(context, aggregation, 1)
    series = _prepare_series(context, values, timeline, comp, agg)
    if target < series.times[0]:
        raise ExcelError(NUM)
    model = _fit_ets(series.values, seas)
    h = max(1, int(math.ceil((target - series.times[-1]) / series.step)))
    z_val = NORM_S_INV(context, 0.5 + cl / 2.0)
    if isinstance(z_val, CellError):
        return z_val
    if not isinstance(z_val, (int, float)):
        raise ExcelError(NUM)
    z = float(z_val)

    variance_factor = 1.0
    for j in range(1, h):
        cj = model.alpha + j * model.alpha * model.beta
        if model.period >= 2 and j % model.period == 0:
            cj += model.gamma
        variance_factor += cj * cj
    return checked(z * model.rmse * math.sqrt(variance_factor))


@function("FORECAST.ETS.SEASONALITY", R, R, V, V, minimum=2)
def FORECAST_ETS_SEASONALITY(
    context: Context,
    values: Value,
    timeline: Value,
    data_completion: Scalar | None = None,
    aggregation: Scalar | None = None,
) -> Value:
    comp = _opt_int(context, data_completion, 1)
    agg = _opt_int(context, aggregation, 1)
    series = _prepare_series(context, values, timeline, comp, agg)
    return checked(float(_detect_seasonality(series.values)))


@function("FORECAST.ETS.STAT", R, R, V, V, V, V, minimum=3)
def FORECAST_ETS_STAT(
    context: Context,
    values: Value,
    timeline: Value,
    statistic_type: Scalar,
    seasonality: Scalar | None = None,
    data_completion: Scalar | None = None,
    aggregation: Scalar | None = None,
) -> Value:
    stat = int(math.trunc(context.number(statistic_type)))
    if stat < 1 or stat > 8:
        raise ExcelError(NUM)
    seas = _opt_int(context, seasonality, 1)
    comp = _opt_int(context, data_completion, 1)
    agg = _opt_int(context, aggregation, 1)
    series = _prepare_series(context, values, timeline, comp, agg)
    model = _fit_ets(series.values, seas)
    stats = {
        1: model.alpha,
        2: model.beta,
        3: model.gamma,
        4: model.mase,
        5: model.smape,
        6: model.mae,
        7: model.rmse,
        8: series.step,
    }
    return checked(stats[stat])
