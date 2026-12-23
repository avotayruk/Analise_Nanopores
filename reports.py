"""Таблицы, Excel и CSV."""
import numpy as np
import pandas as pd

COLUMNS = ['№', 'Время начала (с)', 'Длительность (мс)', 'Амплитуда, pA']


def _with_blank_row(df):
    blank = pd.DataFrame([[""] * len(df.columns)], columns=df.columns)
    return pd.concat([blank, df], ignore_index=True)


def build_params_df(p, segments):
    rows = [
        ('Данные', p.filename), ('Частота', p.fs_khz),
        ('Коэффициент триггера', p.k), ('Длина окна', p.window_length),
        ('Степень полинома', p.polyorder), ('Коэффициент a', p.a),
        ('symetry ratio', p.symmetry_ratio), ('окно для фильтрации', p.window),
        ('адаптивный триггер?', p.adaptive_trigger), ('Весовой коэф', p.weight_coeff),
    ]
    for seg in segments:
        rows.append((f'Участок {seg.index}: время, с', f"{seg.t_start:g} – {seg.t_end:g}"))
        rows.append((f'Участок {seg.index}: среднее по току', float(np.mean(seg.values))))
    return _with_blank_row(pd.DataFrame(rows, columns=['Параметр', 'Значение']))


def build_events_table(res, time, p):
    rows = [(i, time[s], (e - s + 1) * p.dt * 1000, np.abs(res.delta_I[s:e + 1]).max())
            for i, (s, e) in enumerate(res.events, start=1)]
    df = pd.DataFrame(rows, columns=COLUMNS)
    # статистика лежит в первой строке данных (под пустой строкой), остальное пусто
    mean_col, freq_col = [""] * len(df), [""] * len(df)
    if rows:
        span = time[-1] - time[0]
        mean_col[0] = float(df['Длительность (мс)'].mean())
        freq_col[0] = len(rows) / span if span > 0 else 0
    df['Средняя продолжительность (мс)'] = pd.Series(mean_col, dtype=object)
    df['Частота событий (соб/с)'] = pd.Series(freq_col, dtype=object)
    return _with_blank_row(df)


def build_raw_events_frame(res, time, p):
    n, cols = len(time), {}
    for i, (s, e) in enumerate(res.events, start=1):
        a, b = max(0, s - p.event_buffer), min(n - 1, e + p.event_buffer)
        cols[f"event_{i}_time"] = pd.Series(time[a:b + 1])
        cols[f"event_{i}_signal"] = pd.Series(res.delta_I[a:b + 1])
    return _with_blank_row(pd.DataFrame(cols))


def _write_excel(path, params_df, sheets):
    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        params_df.to_excel(writer, sheet_name='Параметры', index=False)
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)   # лимит Excel: 31 символ
    print("Сохранено:", path)


def _sheet_name(seg, res, multi):
    return f"{res.name} уч.{seg.index}" if multi else f"События {res.name}"


def save_all(p, segments):
    """segments: list[SegmentResult]. Один файл на всё, по листу на (участок, метод)."""
    tag = "+".join(p.methods)
    base = f"{p.base_name}_{p.fs_khz}kHz_{tag}"
    multi = len(segments) > 1
    params_df = build_params_df(p, segments)

    print("\nНачинаю сохранять файлы")
    summary, raw = {}, {}
    for seg in segments:
        for r in seg.results:
            name = _sheet_name(seg, r, multi)
            summary[name] = build_events_table(r, seg.time, p)
            raw[name] = build_raw_events_frame(r, seg.time, p)
    _write_excel(f"{base}_summary.xlsx", params_df, summary)
    _write_excel(f"{base}_raw_±{p.event_buffer}.xlsx", params_df, raw)

    if p.save_full_signal:
        for seg in segments:
            for r in seg.results:
                path = f"{base}_FULL_SIGNAL_{r.name}_uch{seg.index}.csv"
                pd.DataFrame({'Time (s)': seg.time, f'Delta_I_{r.name} (pA)': r.delta_I}).to_csv(
                    path, index=False, encoding='utf-8')
                print("Сохранено:", path)