"""Все параметры анализа в одном месте (вместо кортежа из 15 значений)."""
from dataclasses import dataclass, field
from pathlib import Path

METHOD_CHOICES = ("SG", "EMA", "SG и EMA")


@dataclass
class Params:
    # --- задаются в GUI ---
    filename: str = "output2.txt"
    fs_khz: float = 50.0
    # Участки анализа [(от, до), ...] в секундах. «до» = -1 -> до конца файла.
    # Каждый участок обрабатывается независимо (своя baseline, свои пороги).
    segments: list = field(default_factory=lambda: [(0.0, -1.0)])
    k: float = 4.5
    window_length: int = 2501    # SG
    polyorder: int = 2           # SG
    a: float = 0.9995            # EMA
    subsample: int = 1000        # прореживание только для графика
    event_buffer: int = 200      # точек вокруг события (график / raw-excel)
    method: str = "SG и EMA"
    positive_events: bool = False
    save_full_signal: bool = False
    adaptive_trigger: bool = True
    weight_coeff: float = 1.0

    # --- внутренние константы (раньше были «магическими числами» в коде) ---
    window: int = 200                 # окрестность для локальной baseline
    symmetry_ratio: float = 20
    adaptive_window_pts: int = 50000
    min_duration_ms: float = 0.0
    expand_smooth_pts: int = 1        # сглаживание при поиске границ события (1 = выкл.)
    merge_gap_ms: float = 10.0         # объединять события, между которыми меньше N мс (0 = только перекрывающиеся)

    @property
    def fs(self) -> float:
        return self.fs_khz * 1e3

    @property
    def dt(self) -> float:
        return 1.0 / self.fs

    @property
    def methods(self) -> list[str]:
        """Список методов для прогона: именно он заменяет все if/else по METOD."""
        return ["SG", "EMA"] if self.method == "SG и EMA" else [self.method]

    @property
    def base_name(self) -> str:
        return str(Path(self.filename).with_suffix(""))