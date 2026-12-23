"""Поиск событий:
детекция -> расширение до baseline -> проверка симметрии -> слияние -> минимальная длительность.
"""
from dataclasses import dataclass

import numpy as np
from scipy.ndimage import uniform_filter1d

from baselines import BASELINES, compute_triggers


# =====================================================================
#  Структуры результатов
# =====================================================================
@dataclass
class MethodResult:
    """Весь результат одного метода. Для двух методов просто два таких объекта."""
    name: str
    delta_I: np.ndarray
    std: float
    trigger_low: object        # float или ndarray (адаптивный режим)
    trigger_high: object
    raw_events: list
    events: list

    def is_negative(self, ev) -> bool:
        s, e = ev
        return np.mean(self.delta_I[s:e + 1]) < 0

    @property
    def negative_count(self) -> int:
        return sum(self.is_negative(ev) for ev in self.events)

    @property
    def positive_count(self) -> int:
        return len(self.events) - self.negative_count


@dataclass
class SegmentResult:
    """Один независимо обработанный участок файла."""
    index: int
    t_start: float
    t_end: float
    time: np.ndarray
    values: np.ndarray
    results: list            # list[MethodResult], по одному на метод

    @property
    def label(self) -> str:
        return f"Участок {self.index}: {self.t_start:g}–{self.t_end:g} с"


# =====================================================================
#  1. Детекция
# =====================================================================
def _mask_to_intervals(mask):
    padded = np.concatenate(([False], mask, [False])).astype(np.int8)
    d = np.diff(padded)
    starts = np.flatnonzero(d == 1)
    ends = np.flatnonzero(d == -1) - 1
    return list(zip(starts.tolist(), ends.tolist()))


def detect_raw_events(delta_I, low, high, include_positive):
    mask = delta_I < low
    if include_positive:
        mask |= delta_I > high
    return _mask_to_intervals(mask)


# =====================================================================
#  2. Расширение события до локальной baseline
# =====================================================================
def _local_baseline(delta_I, start, end, window):
    """Среднее по окрестности БЕЗ самого события + границы окна."""
    w0 = max(0, start - window)
    w1 = min(len(delta_I) - 1, end + window)
    context = np.concatenate((delta_I[w0:start], delta_I[end + 1:w1 + 1]))
    if context.size == 0:
        context = delta_I[w0:w1 + 1]
    return context.mean(), w0, w1


def _expand_event(delta_I, smooth, start, end, window):
    """Расширяем событие, пока СГЛАЖЕННЫЙ сигнал по ту же сторону от локальной baseline.

    Сглаживание (p.expand_smooth_pts) нужно, чтобы одиночный шумовой выброс до baseline
    не обрывал событие. Исходные границы (start, end) никогда не сужаются.
    """
    base, _, _ = _local_baseline(delta_I, start, end, window)
    sign = -1.0 if np.mean(delta_I[start:end + 1] - base) < 0 else 1.0
    n = len(delta_I)

    new_start = start
    while new_start > 0 and sign * (smooth[new_start - 1] - base) > 0:
        new_start -= 1

    new_end = end
    while new_end < n - 1 and sign * (smooth[new_end + 1] - base) > 0:
        new_end += 1
    return new_start, new_end


# =====================================================================
#  3. Проверка симметрии
# =====================================================================
def _is_symmetric(delta_I, start, end, p):
    """Событие принимается, если противоположный пик в окрестности мал."""
    base, w0, w1 = _local_baseline(delta_I, start, end, p.window)
    dev = delta_I[w0:w1 + 1] - base
    dev_event = dev[start - w0:end - w0 + 1]
    sign = -1.0 if dev_event.mean() < 0 else 1.0     # -1: отрицательное событие

    main_peak = np.max(sign * dev_event)
    opposite = -sign * dev                           # >0 там, где сигнал "противоположный"
    opp_mask = opposite > 0
    if not opp_mask.any():
        return True

    n_seg = len(dev)
    weights = np.ones(n_seg)
    if p.weight_coeff > 1.0:
        center = ((start - w0) + (end - w0)) / 2.0
        max_dist = max(center, n_seg - 1 - center)
        if max_dist > 0:
            dist = np.abs(np.arange(n_seg) - center)
            weights = 1.0 + (p.weight_coeff - 1.0) * dist / max_dist

    max_opp = np.max(opposite[opp_mask] * weights[opp_mask])
    return max_opp < p.symmetry_ratio * main_peak


# =====================================================================
#  4. Слияние событий
# =====================================================================
def _merge_events(events, max_gap_pts=0):
    """Объединяет события, которые перекрываются или отстоят друг от друга
    не больше чем на max_gap_pts точек.

    max_gap_pts = 0  -> только перекрывающиеся (s <= last_end), как раньше.
    max_gap_pts = N  -> ещё и те, у которых между концом одного и началом
                        следующего меньше N точек (s - last_end <= N).
    """
    merged = []
    for s, e in sorted(events):
        if merged and s - merged[-1][1] <= max_gap_pts:
            merged[-1] = (merged[-1][0], max(merged[-1][1], e))
        else:
            merged.append((s, e))
    return merged


# =====================================================================
#  Весь конвейер фильтрации
# =====================================================================
def filter_events(raw_events, delta_I, p):
    # 2. расширение до baseline (по сглаженному сигналу, чтобы шум не обрывал событие)
    if p.expand_smooth_pts > 1:
        smooth = uniform_filter1d(delta_I, size=p.expand_smooth_pts, mode="nearest")
    else:
        smooth = delta_I
    expanded = [_expand_event(delta_I, smooth, s, e, p.window) for s, e in raw_events]

    # 3. симметрия
    kept = [ev for ev in expanded if _is_symmetric(delta_I, *ev, p)]

    # 4. слияние (перекрывающихся и, если задано, близких)
    gap_pts = int(p.merge_gap_ms / 1000 / p.dt)
    merged = _merge_events(kept, gap_pts)

    # склеенное событие — уже другой объект: проверяем симметрию заново
    # (только если реально сливали по расстоянию, иначе поведение как раньше)
    if gap_pts > 0:
        merged = [ev for ev in merged if _is_symmetric(delta_I, *ev, p)]

    # 5. минимальная длительность
    min_pts = int(p.min_duration_ms / 1000 / p.dt)
    return [(s, e) for s, e in merged if e - s + 1 >= min_pts]


# =====================================================================
#  Публичные точки входа
# =====================================================================
def analyze(values, method, p) -> MethodResult:
    delta_I = BASELINES[method](values, p)
    low, high = compute_triggers(delta_I, p)
    raw = detect_raw_events(delta_I, low, high, p.positive_events)
    events = filter_events(raw, delta_I, p)

    std = float(np.std(delta_I))
    print(f"[{method}] СКО = {std:.6f} | триггер(ср.) = {np.mean(high):.6f} | "
          f"до фильтрации: {len(raw)} | после: {len(events)}")
    return MethodResult(method, delta_I, std, low, high, raw, events)


def analyze_segment(index, t_start, t_end, time_total, data, p) -> SegmentResult:
    if t_end < 0:
        t_end = float(time_total[-1])
    i0 = np.searchsorted(time_total, t_start, side='left')
    i1 = np.searchsorted(time_total, t_end, side='right')
    time, values = time_total[i0:i1], data[i0:i1]

    label = f"Участок {index} ({t_start:g}–{t_end:g} с)"
    if len(values) == 0:
        raise ValueError(f"{label}: в этом диапазоне нет данных")
    if "SG" in p.methods and len(values) < p.window_length:
        raise ValueError(f"{label}: точек ({len(values)}) меньше окна SG ({p.window_length})")

    print(f"\n=== {label}: {len(values)} точек, среднее {values.mean():.4f} ===")
    results = [analyze(values, m, p) for m in p.methods]
    return SegmentResult(index, t_start, t_end, time, values, results)