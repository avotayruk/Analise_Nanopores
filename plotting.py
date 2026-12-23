"""График событий и окно навигации."""
from dataclasses import dataclass
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.lines import Line2D
from matplotlib.patches import Patch


@dataclass(frozen=True)
class MethodStyle:
    line: str      # цвет сигнала
    neg: str       # отрицательные события
    pos: str       # положительные события
    trigger: str   # линии порогов


STYLES = {
    "SG":  MethodStyle("lightblue", "blue", "purple", "blue"),
    "EMA": MethodStyle("yellow",    "red",  "orange", "red"),
}


def _draw_event(ax, time, signal, s, e, buf, color, span_alpha, line_alpha, lw):
    a, b = max(0, s - buf), min(len(time) - 1, e + buf)
    ax.axvspan(time[s], time[e], color=color, alpha=span_alpha)
    ax.plot(time[a:b + 1], signal[a:b + 1], color=color, alpha=line_alpha, linewidth=lw)


def _draw_triggers(ax, time, res, color, step):
    if np.ndim(res.trigger_high) > 0:       # адаптивные пороги
        for tr in (res.trigger_low, res.trigger_high):
            ax.plot(time[::step], tr[::step], color=color, linestyle='--', alpha=0.6, linewidth=1)
        return f'Адаптивный Trigger {res.name} (±k·σ_loc)'
    ax.axhline(res.trigger_low, color=color, linestyle='--', alpha=0.6)
    ax.axhline(res.trigger_high, color=color, linestyle='--', alpha=0.6)
    return f'Trigger {res.name} = {res.trigger_low:.6f}'


def plot_results(seg, p):
    """Рисует один участок. Возвращает (подпись, fig, ax) для окна навигации."""
    time = seg.time
    fig, ax = plt.subplots(num=f'Участок {seg.index}', figsize=(20, 10))
    legend, step, buf = [], p.subsample, p.event_buffer

    for r in seg.results:
        st = STYLES[r.name]
        ax.plot(time[::step], r.delta_I[::step], color=st.line)

        for s, e in r.raw_events:                                   # сырые – серым
            _draw_event(ax, time, r.delta_I, s, e, buf, 'gray', 0.15, 0.4, 0.5)
        for ev in r.events:                                         # отфильтрованные
            color = st.neg if r.is_negative(ev) else st.pos
            _draw_event(ax, time, r.delta_I, *ev, buf, color, 0.2, 0.8, 0.8)

        trig_label = _draw_triggers(ax, time, r, st.trigger, step)
        legend += [
            Patch(facecolor=st.neg, alpha=0.3, label=f'{r.name} отрицательные'),
            #Patch(facecolor=st.pos, alpha=0.3, label=f'{r.name} положительные'),
            Line2D([0], [0], color=st.trigger, linestyle='--', label=trig_label),
            Line2D([0], [0], color=st.line, label=f'{r.name} (каждая {step}-я точка)'),
        ]

    ax.legend(handles=legend, loc='upper right')
    ax.set_xlabel('Time (s)')
    ax.set_ylabel('pA')
    ax.set_title(f'Сигнал с детекцией событий — {seg.label}')
    ax.minorticks_on()
    ax.grid(True, which='major', alpha=1)
    ax.grid(True, which='minor', alpha=0.2)
    fig.tight_layout()
    return seg.label, fig, ax


def open_navigation(plots):
    """plots: list[(подпись, fig, ax)]. Одно окно навигации на все участки."""
    import tkinter as tk
    from tkinter import messagebox, ttk

    labels = [lbl for lbl, _, _ in plots]
    root = tk.Tk()
    root.title("Навигация по графику")
    root.resizable(False, False)

    sel = tk.StringVar(value=labels[0])
    combo = ttk.Combobox(root, textvariable=sel, values=labels, state="readonly", width=34)
    combo.grid(row=0, column=0, columnspan=2, padx=5, pady=5)

    fields = {}
    for row, (key, label) in enumerate([("xmin", "Время от (с)"), ("xmax", "Время до (с)"),
                                        ("ymin", "Ток min"), ("ymax", "Ток max")], start=1):
        tk.Label(root, text=label).grid(row=row, column=0)
        fields[key] = tk.Entry(root, width=12)
        fields[key].grid(row=row, column=1)

    def current():
        _, fig, ax = plots[labels.index(sel.get())]
        return fig, ax

    def fill(_event=None):
        _, ax = current()
        for key, val in zip(("xmin", "xmax"), ax.get_xlim()) :
            fields[key].delete(0, tk.END); fields[key].insert(0, f"{val:.6g}")
        for key, val in zip(("ymin", "ymax"), ax.get_ylim()):
            fields[key].delete(0, tk.END); fields[key].insert(0, f"{val:.6g}")

    def apply_limits(_event=None):
        try:
            v = {k: float(e.get()) for k, e in fields.items()}
        except ValueError:
            messagebox.showerror("Ошибка", "Введите числовые значения")
            return
        fig, ax = current()
        ax.set_xlim(v["xmin"], v["xmax"])
        ax.set_ylim(v["ymin"], v["ymax"])
        fig.canvas.draw_idle()

    combo.bind("<<ComboboxSelected>>", fill)
    tk.Button(root, text="Применить", command=apply_limits).grid(row=5, column=0, columnspan=2, pady=10)
    root.bind('<Return>', apply_limits)
    fill()

    plt.show(block=False)
    root.mainloop()
    plt.show()