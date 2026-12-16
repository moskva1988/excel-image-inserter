"""The one list of photos every section works on.

Photos are kept in ordered groups (a single group when grouping is not used).
The Photos section fills and processes the list; Excel and the other export
sections read it. Anything that changes it emits ``changed``.
"""

from __future__ import annotations

import os
from pathlib import Path

from PyQt5.QtCore import QObject, pyqtSignal

from app.core.imaging import is_supported

DEFAULT_GROUP = "Group 1"


class ImageLibrary(QObject):
    changed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.groups: list[dict] = [{"title": DEFAULT_GROUP, "images": []}]
        self.use_groups = False         # photos are shown and laid out in groups

    # ── Reading ───────────────────────────────────────────────────────────
    def paths(self) -> list[str]:
        return [p for g in self.groups for p in g["images"]]

    def count(self) -> int:
        return sum(len(g["images"]) for g in self.groups)

    def group_of(self, path: str) -> int:
        for i, g in enumerate(self.groups):
            if path in g["images"]:
                return i
        return -1

    def snapshot(self) -> list[dict]:
        return [{"title": g["title"], "images": list(g["images"])} for g in self.groups]

    # ── Photos ────────────────────────────────────────────────────────────
    def add(self, paths, group: int = -1) -> int:
        """Append photos to a group (last one by default). Files already in
        the list and unsupported files are skipped. Returns how many were added."""
        if not 0 <= group < len(self.groups):
            group = len(self.groups) - 1
        known = set(self.paths())
        new = []
        for p in paths:
            p = os.path.normpath(str(p))
            if p not in known and is_supported(p) and os.path.isfile(p):
                known.add(p)
                new.append(p)
        if new:
            self.groups[group]["images"].extend(new)
            self.changed.emit()
        return len(new)

    def add_folder(self, folder, group: int = -1, recursive: bool = False) -> int:
        folder = Path(folder)
        try:
            found = folder.rglob("*") if recursive else folder.iterdir()
            files = sorted(str(p) for p in found if p.is_file() and is_supported(p))
        except OSError:
            return 0
        return self.add(files, group)

    def remove(self, paths) -> None:
        drop = set(paths)
        if not drop:
            return
        for g in self.groups:
            g["images"] = [p for p in g["images"] if p not in drop]
        self.changed.emit()

    def clear(self) -> None:
        for g in self.groups:
            g["images"] = []
        self.changed.emit()

    def replace(self, mapping: dict) -> None:
        """Swap photos for their processed versions, keeping order and groups."""
        mapping = {os.path.normpath(k): os.path.normpath(str(v)) for k, v in mapping.items()}
        seen = set()
        for g in self.groups:
            out = []
            for p in g["images"]:
                p = mapping.get(p, p)
                if p not in seen:
                    seen.add(p)
                    out.append(p)
            g["images"] = out
        self.changed.emit()

    def move_image(self, path: str, direction: int) -> bool:
        gi = self.group_of(path)
        if gi < 0:
            return False
        images = self.groups[gi]["images"]
        i = images.index(path)
        j = i + direction
        if not 0 <= j < len(images):
            return False
        images[i], images[j] = images[j], images[i]
        self.changed.emit()
        return True

    def swap(self, a: str, b: str) -> bool:
        """Exchange the places of two photos (they may be in different groups)."""
        ga, gb = self.group_of(a), self.group_of(b)
        if ga < 0 or gb < 0 or a == b:
            return False
        ia, ib = self.groups[ga]["images"].index(a), self.groups[gb]["images"].index(b)
        self.groups[ga]["images"][ia], self.groups[gb]["images"][ib] = b, a
        self.changed.emit()
        return True

    def move_to_group(self, paths, dst: int) -> None:
        if not 0 <= dst < len(self.groups):
            return
        moving = [p for p in self.paths() if p in set(paths)]
        for g in self.groups:
            g["images"] = [p for p in g["images"] if p not in moving]
        self.groups[dst]["images"].extend(moving)
        self.changed.emit()

    def set_order(self, paths) -> None:
        """New order for a single-group list (drag-and-drop in the grid)."""
        if len(self.groups) != 1 or sorted(paths) != sorted(self.groups[0]["images"]):
            return
        self.groups[0]["images"] = list(paths)
        self.changed.emit()

    # ── Groups ────────────────────────────────────────────────────────────
    def add_group(self, title: str) -> int:
        self.groups.append({"title": title, "images": []})
        self.changed.emit()
        return len(self.groups) - 1

    def rename_group(self, index: int, title: str) -> None:
        self.groups[index]["title"] = title
        self.changed.emit()

    def delete_group(self, index: int) -> None:
        if len(self.groups) > 1:
            self.groups.pop(index)
            self.changed.emit()

    def move_group(self, index: int, direction: int) -> bool:
        j = index + direction
        if not 0 <= j < len(self.groups):
            return False
        self.groups[index], self.groups[j] = self.groups[j], self.groups[index]
        self.changed.emit()
        return True

    def set_use_groups(self, on: bool) -> None:
        """Turn grouping on or off for every tab. Turning it off puts all
        photos back into one group."""
        on = bool(on)
        if on == self.use_groups:
            return
        self.use_groups = on
        if not on and len(self.groups) > 1:
            self.groups = [{"title": "All images", "images": self.paths()}]
        self.changed.emit()

    def flatten(self, title: str = "All images") -> None:
        if len(self.groups) == 1:
            return
        self.groups = [{"title": title, "images": self.paths()}]
        self.changed.emit()
