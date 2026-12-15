"""Applies the Photos settings to a list of files in a background thread."""

from __future__ import annotations

import sys
import traceback
from pathlib import Path

from PyQt5.QtCore import QThread, pyqtSignal

from app.core import imaging


def plan_outputs(paths, out_dir, cfg) -> list[tuple[str, str]]:
    """(source, destination) for every photo.

    With ``out_dir`` None each photo is written next to itself (overwriting it
    unless the format changes). Photos from different folders that share a
    name get a numbered suffix instead of overwriting each other.
    """
    taken: set[str] = set()
    plan = []
    for src in paths:
        dst = imaging.output_path(src, out_dir, cfg)
        if out_dir:
            n = 2
            while str(dst).lower() in taken:
                base = imaging.output_path(src, out_dir, cfg)
                dst = base.with_name(f"{base.stem}_{n}{base.suffix}")
                n += 1
        taken.add(str(dst).lower())
        plan.append((str(src), str(dst)))
    return plan


class BatchWorker(QThread):
    progress = pyqtSignal(int, int, str)     # current (1-based), total, file name
    done = pyqtSignal(list, list)            # [(src, dst)] written, [(name, error)]

    def __init__(self, paths, out_dir, cfg: dict):
        super().__init__()
        self.cfg = imaging.with_defaults(cfg)
        self.plan = plan_outputs(paths, out_dir, self.cfg)
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def run(self):
        written, errors = [], []
        total = len(self.plan)
        for i, (src, dst) in enumerate(self.plan, start=1):
            if self._cancel:
                break
            self.progress.emit(i, total, Path(src).name)
            try:
                imaging.process_file(src, dst, self.cfg)
                written.append((src, dst))
            except Exception as e:       # one bad file must not stop the rest
                errors.append((Path(src).name, str(e) or type(e).__name__))
                try:
                    sys.stderr.write(f"\n[BATCH ERROR] {src}\n{traceback.format_exc()}\n")
                    sys.stderr.flush()
                except Exception:
                    pass
        self.done.emit(written, errors)
