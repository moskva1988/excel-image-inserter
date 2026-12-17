"""AI enlargement with Real-ESRGAN, on this computer and without a network.

The models enlarge a photo four times and draw in detail — texture, sharp
edges, clean lines — that was not in the photo: they guess what it would look
like. A photo made larger this way looks better, but what was drawn in is a
guess, not what was there.

Two models, both run by the OpenCV the program already has:
  * "small" — realesr-general-x4v3, 4.9 MB, comes with the program; fast;
  * "large" — RealESRGAN_x4plus, 67 MB, downloaded once when asked for
    (``download``); slower and better. Nothing else ever goes to the network.

A photo is worked on in tiles, so a large one does not need gigabytes of
memory, and the work can be stopped between two tiles.
"""

from __future__ import annotations

import hashlib
import os
import ssl
import subprocess
import sys
import threading
import urllib.request
from pathlib import Path

import numpy as np
from PIL import Image

BUNDLED = Path(__file__).resolve().parent.parent / "models"
MODELS = {
    "small": {"file": "realesr-general-x4v3.onnx", "size": 4866396,
              "sha256": "924ebad6532777303582d4ce7811849b88869231a3ae7093e0f21200249df8d5",
              "bundled": True, "tile": 384},
    "large": {"file": "real_esrgan_x4.onnx", "size": 67051616,
              "sha256": "5c586662929cbc686c1a5c38d9c060dbdb4ea5863a1f7672b8c0761e6b89c033",
              "url": "https://huggingface.co/SceneWorks/real-esrgan-onnx/resolve/main/real_esrgan_x4.onnx",
              "bundled": False, "tile": 160},
}
SCALE = 4               # what the models do
PAD = 12                # px of the photo around each tile: the edges of a tile come out worse


class Cancelled(Exception):
    """The work was stopped (a newer preview is wanted, or Cancel was pressed)."""


def models_dir() -> Path:
    """Where a downloaded model is kept: the person's own application data."""
    if os.environ.get("IMAGE_MANAGER_MODELS"):
        return Path(os.environ["IMAGE_MANAGER_MODELS"])
    if sys.platform == "win32":
        root = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    elif sys.platform == "darwin":
        root = Path.home() / "Library" / "Application Support"
    else:
        root = Path(os.environ.get("XDG_DATA_HOME") or Path.home() / ".local" / "share")
    return root / "ImageManager" / "models"


def model_path(name: str) -> Path | None:
    """The model's file, or None while it is not on this computer."""
    info = MODELS[name]
    where = (BUNDLED if info["bundled"] else models_dir()) / info["file"]
    try:
        return where if where.stat().st_size == info["size"] else None
    except OSError:
        return None


def available(name: str) -> bool:
    return name in MODELS and model_path(name) is not None


# ── Download ──────────────────────────────────────────────────────────────────
def _context() -> ssl.SSLContext:
    """A secure connection. A Python packed into a program may know no
    certificates of its own: then those of the computer are taken."""
    context = ssl.create_default_context()
    if context.cert_store_stats().get("x509_ca"):
        return context
    if sys.platform == "darwin":
        try:
            pem = subprocess.run(["security", "find-certificate", "-a", "-p",
                                  "/System/Library/Keychains/SystemRootCertificates.keychain"],
                                 capture_output=True, text=True, timeout=20).stdout
            if pem:
                context.load_verify_locations(cadata=pem)
        except Exception:
            pass
    return context


def download(name: str, progress=None, cancelled=None) -> Path:
    """Fetch a model that does not come with the program, check that it is the
    very file published (its SHA-256), and keep it. ``progress(done, total)``
    in bytes; ``cancelled()`` stops it. Raises on any failure; a half-loaded
    file is never left where the model belongs."""
    info = MODELS[name]
    folder = models_dir()
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / info["file"]
    partial = target.with_name(target.name + ".part")
    digest, done = hashlib.sha256(), 0
    request = urllib.request.Request(info["url"], headers={"User-Agent": "ImageManager"})
    try:
        with urllib.request.urlopen(request, timeout=30, context=_context()) as answer, \
                open(partial, "wb") as out:
            total = int(answer.headers.get("Content-Length") or info["size"])
            while True:
                if cancelled is not None and cancelled():
                    raise Cancelled()
                chunk = answer.read(256 * 1024)
                if not chunk:
                    break
                out.write(chunk)
                digest.update(chunk)
                done += len(chunk)
                if progress is not None:
                    progress(done, total)
        if done != info["size"] or digest.hexdigest() != info["sha256"]:
            raise ValueError("The downloaded file is not the expected model (its checksum differs). "
                             "Nothing was kept; try again later.")
        os.replace(partial, target)
    finally:
        if partial.exists():
            partial.unlink()
    return target


# ── Running a model ───────────────────────────────────────────────────────────
_nets = threading.local()       # a network serves one thread at a time: each thread has its own


def _net(name: str):
    import cv2
    nets = getattr(_nets, "nets", None)
    if nets is None:
        nets = _nets.nets = {}
    if name not in nets:
        path = model_path(name)
        if path is None:
            raise FileNotFoundError(f"The AI model “{name}” is not on this computer.")
        nets[name] = cv2.dnn.readNetFromONNX(str(path))
    return nets[name]


def tiles(w: int, h: int, side: int) -> list[tuple[int, int, int, int]]:
    """(l, t, r, b) of the tiles that cover a w×h picture."""
    return [(x, y, min(w, x + side), min(h, y + side)) for y in range(0, h, side) for x in range(0, w, side)]


def enlarge4(img: Image.Image, name: str = "small", on_step=None, cancelled=None) -> Image.Image:
    """The photo four times larger, by the model. RGB in, RGB out (an alpha
    channel is enlarged plainly). ``on_step(done, total)`` counts tiles."""
    import cv2
    alpha = img.getchannel("A") if img.mode in ("RGBA", "LA") else None
    rgb = np.asarray(img.convert("RGB"))
    h, w = rgb.shape[:2]
    out = np.zeros((h * SCALE, w * SCALE, 3), np.uint8)
    net = _net(name)
    parts = tiles(w, h, MODELS[name]["tile"])
    for n, (l, t, r, b) in enumerate(parts, start=1):
        if cancelled is not None and cancelled():
            raise Cancelled()
        pl, pt, pr, pb = max(0, l - PAD), max(0, t - PAD), min(w, r + PAD), min(h, b + PAD)
        net.setInput(cv2.dnn.blobFromImage(rgb[pt:pb, pl:pr], 1 / 255.0))     # RGB, 0..1, as the model wants
        result = net.forward()[0].transpose(1, 2, 0)
        result = (np.clip(result, 0.0, 1.0) * 255.0 + 0.5).astype(np.uint8)
        x, y = (l - pl) * SCALE, (t - pt) * SCALE
        out[t * SCALE:b * SCALE, l * SCALE:r * SCALE] = result[y:y + (b - t) * SCALE, x:x + (r - l) * SCALE]
        if on_step is not None:
            on_step(n, len(parts))
    big = Image.fromarray(out, "RGB")
    if alpha is not None:
        big.putalpha(alpha.resize(big.size, Image.LANCZOS))
    return big
