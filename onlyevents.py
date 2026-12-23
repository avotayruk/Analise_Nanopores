"""Точка входа.  Сборка:  pyinstaller --onefile onlyevents.py"""
import sys

if getattr(sys, 'frozen', False):
    import matplotlib
    matplotlib.use('TkAgg')

import numpy as np

from detection import analyze_segment
from gui import get_parameters_gui
from plotting import open_navigation, plot_results
from reports import save_all


def load_signal(p):
    """Читает файл целиком (десятичная запятая допустима). Участки вырезаются позже."""
    with open(p.filename, 'r') as f:
        data = np.array(f.read().replace(',', '.').split(), dtype=float)
    return np.arange(len(data)) * p.dt, data


def main():
    p = get_parameters_gui()
    print('Файл для анализа:', p.filename)

    time_total, data = load_signal(p)
    print(f"Прочитано точек: {len(data)} ({time_total[-1]:.3f} с)")

    try:
        segments = [analyze_segment(i, t0, t1, time_total, data, p)
                    for i, (t0, t1) in enumerate(p.segments, start=1)]
    except ValueError as exc:
        sys.exit(f"Ошибка: {exc}")

    plots = [plot_results(seg, p) for seg in segments]
    open_navigation(plots)

    save_all(p, segments)


if __name__ == "__main__":
    main()