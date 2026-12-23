"""Окно параметров. Поля описаны данными; участки добавляются кнопкой «+»."""
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from params import METHOD_CHOICES, Params

# (имя поля Params, подпись, тип)
ENTRY_FIELDS = [
    ("fs_khz", "Частота дискретизации (кГц):", float),
    ("k", "Коэффициент триггера k:", float),
    ("window_length", "Points of Window (SG):", int),
    ("polyorder", "polyorder (SG):", int),
    ("a", "EMA baseline a:", float),
    ("subsample", "Прореживание графика (subsample):", int),
    ("event_buffer", "Кол-во точек в окрестности события:", int),
    ("weight_coeff", "Взвешивающий коэфф. (1.0-3.0):", float),
    ("expand_smooth_pts", "Сглаживание границ события (точек, 1=выкл):", int),
    ("merge_gap_ms", "Слить события ближе, чем (мс, 0=выкл):", float),
]
CHECK_FIELDS = [
    ("positive_events", "Считать положительные события?"),
    ("save_full_signal", "Скачать полный обработанный сигнал?"),
    ("adaptive_trigger", "Адаптивный триггер?"),
]


def get_parameters_gui() -> Params:
    defaults = Params()
    root = tk.Tk()
    root.title("Параметры анализа нанопорного сигнала")
    root.resizable(False, False)
    frame = tk.Frame(root, padx=15, pady=15)
    frame.pack(fill="both", expand=True)

    submitted = {"ok": False, "segments": None}
    row = 0

    # --- файл ---
    tk.Label(frame, text="Файл с данными:").grid(row=row, column=0, sticky="w")
    filename_var = tk.StringVar(value=defaults.filename)
    tk.Entry(frame, textvariable=filename_var, width=25).grid(row=row, column=1, padx=5)

    def browse():
        path = filedialog.askopenfilename(
            title="Выберите файл с данными",
            filetypes=[("Текстовые файлы", "*.txt"), ("Все файлы", "*.*")],
            initialdir=os.getcwd())
        if path:
            filename_var.set(path)

    tk.Button(frame, text="Обзор...", command=browse, width=8).grid(row=row, column=2, padx=5)
    row += 1

    # --- метод ---
    tk.Label(frame, text="Метод:").grid(row=row, column=0, sticky="w")
    method_var = tk.StringVar(value=defaults.method)
    ttk.Combobox(frame, textvariable=method_var, values=METHOD_CHOICES,
                 state="readonly", width=12).grid(row=row, column=1, sticky="w")
    row += 1

    # --- участки анализа ---
    seg_box = tk.LabelFrame(
        frame, padx=8, pady=5,
        text="Участки анализа, с (независимо друг от друга; «до» = -1 → конец файла)")
    seg_box.grid(row=row, column=0, columnspan=3, sticky="we", pady=8)
    row += 1
    rows_frame = tk.Frame(seg_box)          # строки участков (кнопка «+» ниже них)
    rows_frame.pack(anchor="w")
    seg_rows = []

    def renumber():
        for n, item in enumerate(seg_rows, 1):
            item["label"].config(text=f"Участок {n}:")
            item["remove"].config(state="normal" if len(seg_rows) > 1 else "disabled")

    def remove_segment(item):
        if len(seg_rows) > 1:
            item["frame"].destroy()
            seg_rows.remove(item)
            renumber()

    def add_segment(start="0", end="-1"):
        rf = tk.Frame(rows_frame)
        rf.pack(anchor="w", pady=2)
        item = {"frame": rf}
        item["label"] = tk.Label(rf, width=10, anchor="w")
        item["label"].pack(side="left")
        tk.Label(rf, text="от").pack(side="left")
        item["start"] = tk.Entry(rf, width=9)
        item["start"].insert(0, start)
        item["start"].pack(side="left", padx=3)
        tk.Label(rf, text="до").pack(side="left")
        item["end"] = tk.Entry(rf, width=9)
        item["end"].insert(0, end)
        item["end"].pack(side="left", padx=3)
        item["remove"] = tk.Button(rf, text="−", width=2, command=lambda: remove_segment(item))
        item["remove"].pack(side="left", padx=6)
        seg_rows.append(item)
        renumber()

    tk.Button(seg_box, text="+ добавить участок", command=add_segment).pack(anchor="w", pady=(4, 0))
    for t0, t1 in defaults.segments:
        add_segment(f"{t0:g}", f"{t1:g}")

    # --- числовые поля ---
    entries = {}
    for name, label, _ in ENTRY_FIELDS:
        tk.Label(frame, text=label).grid(row=row, column=0, sticky="w")
        e = tk.Entry(frame, width=15)
        e.insert(0, str(getattr(defaults, name)))
        e.grid(row=row, column=1)
        entries[name] = e
        row += 1

    # --- чекбоксы ---
    checks = {}
    for name, label in CHECK_FIELDS:
        tk.Label(frame, text=label).grid(row=row, column=0, sticky="w")
        var = tk.IntVar(value=int(getattr(defaults, name)))
        tk.Checkbutton(frame, variable=var).grid(row=row, column=1, sticky="w")
        checks[name] = var
        row += 1

    def on_run(_event=None):
        try:
            for name, _, cast in ENTRY_FIELDS:
                cast(entries[name].get())
            segments = []
            for n, item in enumerate(seg_rows, 1):
                t0, t1 = float(item["start"].get()), float(item["end"].get())
                if t0 < 0 or (t1 >= 0 and t1 <= t0):
                    raise ValueError(f"Участок {n}: «до» должно быть больше «от»")
                segments.append((t0, t1))
        except ValueError as exc:
            messagebox.showerror("Ошибка", f"Проверьте поля.\n{exc}")
            return
        submitted["segments"] = segments
        submitted["ok"] = True
        root.quit()

    tk.Button(frame, text="Run analysis", command=on_run, width=20).grid(
        row=row, column=0, columnspan=3, pady=20)
    root.bind('<Return>', on_run)
    root.mainloop()

    if not submitted["ok"]:
        root.destroy()
        raise SystemExit("Ввод параметров отменён")

    values = {name: cast(entries[name].get()) for name, _, cast in ENTRY_FIELDS}
    values.update({name: bool(var.get()) for name, var in checks.items()})
    values["filename"] = filename_var.get().strip()
    values["method"] = method_var.get()
    values["segments"] = submitted["segments"]
    values["weight_coeff"] = max(1.0, min(3.0, values["weight_coeff"]))
    root.destroy()
    return Params(**values)