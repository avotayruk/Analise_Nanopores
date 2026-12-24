"""Методы вычисления baseline + триггеры.

Чтобы добавить новый метод, достаточно написать функцию с декоратором
@register("ИМЯ") – остальной код (анализ, графики, отчёты) подхватит её сам.
"""
import numpy as np
from scipy.ndimage import uniform_filter1d
from scipy.signal import lfilter, savgol_filter

BASELINES = {}


def register(name):
    def deco(fn):
        BASELINES[name] = fn
        return fn
    return deco


@register("EMA")
def ema_residual(values, p):
    """values - EMA. Рекурсия ema[i] = a*ema[i-1] + (1-a)*x[i] через lfilter (в C, без цикла)."""
    mean = values.mean()
    ema = np.empty_like(values)
    ema[0] = mean
    if len(values) > 1:
        ema[1:], _ = lfilter([1 - p.a], [1, -p.a], values[1:], zi=[p.a * mean])
    return values - ema


@register("SG")
def sg_residual(values, p):
    return values - savgol_filter(values, p.window_length, p.polyorder, mode="mirror")


def compute_triggers(delta_I, p):
    """Возвращает (нижний, верхний) порог. Скаляры или массивы (адаптивный режим)."""
    if p.adaptive_trigger:
        mean_sq = uniform_filter1d(delta_I ** 2, size=p.adaptive_window_pts, mode="nearest")
        sigma = np.sqrt(np.maximum(mean_sq, 1e-12))
    else:
        sigma = np.std(delta_I)
    return -p.k * sigma, p.k * sigma