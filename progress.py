"""
progress.py
-----------
Percentuale di avanzamento e tempo stimato al termine per le voci lunghe del
terminale developer (A, P, D, 0C, 1):

    [ 37%] Differenze AI fra i requisiti: 120/325 · restano ~12 min

Con base/span la riga mostra la percentuale COMPLESSIVA dell'opzione (la fase
occupa la quota span a partire da base) e fra parentesi quella della fase.
"""
from __future__ import annotations

import threading
import time
from typing import Callable


def fmt_eta(seconds: float) -> str:
    s = max(0, int(seconds))
    if s < 60:
        return f"{s} s"
    if s < 3600:
        return f"{s // 60} min"
    h, m = divmod(s // 60, 60)
    if h < 48:
        return f"{h} h {m:02d} min"
    return f"{h // 24} g {h % 24} h"


class Progress:
    """Avanzamento di una fase con total passi; thread-safe."""

    def __init__(self, total: int, label: str, out: Callable[[str], None] = print,
                 min_interval: float = 2.0, base: float = 0.0, span: float = 100.0, indent: str = "  "):
        self.total = max(0, int(total))
        self.label = label
        self.out = out
        self.min_interval = min_interval
        self.base, self.span = base, span
        self.indent = indent
        self.done = 0
        self.t0 = time.time()
        self._last = 0.0
        self._shown = -1
        self._lock = threading.Lock()

    def pct(self) -> float:
        return 100.0 if not self.total else min(100.0, 100.0 * self.done / self.total)

    def overall(self) -> float:
        return self.base + self.span * self.pct() / 100.0

    def line(self, detail: str = "") -> str:
        phase = self.pct()
        head = f"[{self.overall():3.0f}%]"
        txt = f"{self.indent}{head} {self.label}: {self.done}/{self.total}"
        if (self.base, self.span) != (0.0, 100.0):
            txt += f" (fase {phase:.0f}%)"
        el = time.time() - self.t0
        if 0 < self.done < self.total and el > 1:
            txt += f" · restano ~{fmt_eta(el / self.done * (self.total - self.done))}"
        elif self.done >= self.total and self.total:
            txt += f" · {fmt_eta(el)}"
        return txt + (f" · {detail}" if detail else "")

    def update(self, done: int | None = None, detail: str = "", force: bool = False) -> None:
        with self._lock:
            if done is not None:
                self.done = min(int(done), self.total) if self.total else int(done)
            now = time.time()
            if not force and (self.done == self._shown
                              or (now - self._last < self.min_interval and self.done < self.total)):
                return
            self._last, self._shown = now, self.done
            text = self.line(detail)
        self.out(text)

    def advance(self, n: int = 1, detail: str = "") -> None:
        with self._lock:
            self.done += n
        self.update(detail=detail)

    def finish(self, detail: str = "") -> None:
        if self._shown == self.total and not detail:
            return
        self.update(self.total, detail, force=True)
