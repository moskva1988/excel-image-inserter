"""Applies the Photos settings to a list of files in a background thread."""

from __future__ import annotations

import sys
import traceback
from pathlib import Path

from PyQt5.QtCore import QThread, pyqtSignal

from app.core import ai_upscale, imaging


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
    done = pyqtSignal(list, list, list)      # [(src, dst)] written, [(name, error)],
                                             # names where a date was to be erased but none was found

    def __init__(self, paths, out_dir, cfg: dict):
        super().__init__()
        self.cfg = imaging.with_defaults(cfg)
        self.plan = plan_outputs(paths, out_dir, self.cfg)
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def run(self):
        written, errors, no_date = [], [], []
        total = len(self.plan)
        for i, (src, dst) in enumerate(self.plan, start=1):
            if self._cancel:
                break
            name = Path(src).name
            self.progress.emit(i, total, name)
            try:
                info = imaging.process_file(
                    src, dst, self.cfg, cancelled=lambda: self._cancel,
                    on_step=lambda done, steps, i=i, name=name: self.progress.emit(
                        i, total, f"{name} · AI {done}/{steps}"))
                written.append((src, dst))
                if info["erase_wanted"] and not info["erased"]:
                    no_date.append(Path(src).name)
            except ai_upscale.Cancelled:    # stopped in the middle of a photo: that file is not written
                break
            except Exception as e:       # one bad file must not stop the rest
                errors.append((Path(src).name, str(e) or type(e).__name__))
                try:
                    sys.stderr.write(f"\n[BATCH ERROR] {src}\n{traceback.format_exc()}\n")
                    sys.stderr.flush()
                except Exception:
                    pass
        self.done.emit(written, errors, no_date)


class EraseCheckWorker(QThread):
    """Looks for dates to erase on every photo, so the ones where nothing is
    found can be pointed out before processing."""

    progress = pyqtSignal(int, int)
    done = pyqtSignal(dict)                  # {path: number of areas}

    def __init__(self, paths, cfg: dict):
        super().__init__()
        self.paths = list(paths)
        self.cfg = imaging.with_defaults(cfg)
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def run(self):
        found = {}
        for i, path in enumerate(self.paths, start=1):
            if self._cancel:
                break
            self.progress.emit(i, len(self.paths))
            try:
                found[path] = len(imaging.erase_hits(path, self.cfg))
            except Exception:
                found[path] = 0
        self.done.emit(found)
