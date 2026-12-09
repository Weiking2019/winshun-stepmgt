# -*- coding: utf-8 -*-
"""Reading and writing Win顺's `.wsedit` projects, without Win顺.

A project is a zip of two members, exactly as `src/capture/AnnotationFormat.cpp`
writes it:

    doc.json   the vector annotations (deflated)
    base.png   the picture underneath them, uncropped and unredacted (stored)

That makes the project the single source of truth for a tutorial step: the
picture and every annotation are inside one file, so nothing beside it has to
be kept in sync. This module only needs the standard library — the picture is
re-encoded with zlib when the import is not already a PNG.
"""

import io
import json
import os
import struct
import threading
import time
import zipfile
import zlib

# One GDI+ picture decode at a time. Imports and 「全部刷新」 each run on a thread
# of their own, and GDI+ is not usable from two at once here: the first version
# started and shut it down around every picture, so a second thread's shutdown
# closed the session the first was still drawing in — a rebuild that "worked"
# and left a 0×0 picture behind, with no error anywhere.
_GDI_LOCK = threading.Lock()
# Starting it is its own step, on its own lock: `_decode_bgra` holds `_GDI_LOCK`
# while it draws, so it must not be asked to take it a second time (a plain
# `Lock` is not reentrant, and the first cut of this deadlocked the plugin).
_GDI_INIT_LOCK = threading.Lock()
# The DLL and its startup token, started on the first decode and left up for the
# life of the process (`_gdi_plus`). Kept up on purpose: there is no state to
# lose between pictures, and shutting it down is what broke the second thread.
_GDI = {"dll": None, "token": None}


def _gdi_plus():
    """Windows' GDI+, started once and kept running, or None."""
    with _GDI_INIT_LOCK:
        if _GDI["dll"] is not None:
            return _GDI["dll"]
        import ctypes
        from ctypes import wintypes

        class StartupInput(ctypes.Structure):
            _fields_ = [("version", ctypes.c_uint32),
                        ("callback", ctypes.c_void_p),
                        ("suppressBackgroundThread", wintypes.BOOL),
                        ("suppressExternalCodecs", wintypes.BOOL)]

        try:
            dll = ctypes.WinDLL("gdiplus")
        except OSError:
            return None
        startup = StartupInput(1, None, False, False)
        token = ctypes.c_void_p()
        if dll.GdiplusStartup(ctypes.byref(token), ctypes.byref(startup), None) != 0:
            return None
        _GDI["dll"], _GDI["token"] = dll, token
        return dll


FORMAT = "winshun-annotation"
VERSION = 2
# The smallest document the editor accepts: an empty list of items over one
# canvas, one number series, ids starting at 1. A project has to be a valid
# document or `readProject()` refuses it and the editor opens a blank picture.
# `format` up to `nextSeq` is exactly what AnnotationFormat.cpp writes; `series`
# omits "format" because that field only appears for a non-Arabic numbering.
EMPTY_DOC = {
    "format": FORMAT,
    "version": VERSION,
    "canvas": [0, 0],
    "crop": [0, 0, 0, 0],
    "dpr": 1,
    "series": [{"id": 1, "start": 1}],
    "currentSeries": 1,
    "nextId": 1,
    "nextSeq": 1,
    "items": [],
}


def _open_project(path, tries=3):
    """The zip, or None — retried, because Windows hands files to scanners.

    A project is written in one go and read straight afterwards (comparing a
    picture on import, fetching a step's base), and a virus scanner or a backup
    agent can hold the freshly written file for a few milliseconds. One unlucky
    read must not look like "this is not a project": callers decide what the
    file is from the answer, so a false negative is worse than a short wait.
    """
    for attempt in range(tries):
        try:
            return zipfile.ZipFile(path)
        except Exception:
            if attempt == tries - 1:
                return None
            time.sleep(0.05 * (attempt + 1))
    return None


def _read_entry(path, name, tries=3):
    """One member of the project, or None — retried like `_open_project`.

    Opening the zip is only half of it; the read is the half a scanner can
    still interrupt. "Cannot read right now" must never be mistaken for "this
    project holds a different picture": that answer decides whose edit an
    entry in the clipboard is, and a wrong one drops the edit.
    """
    for attempt in range(tries):
        z = _open_project(path)
        if z is not None:
            try:
                with z:
                    return z.read(name)
            except KeyError:
                return None          # a real answer: the project has no such part
            except Exception:
                pass
        if attempt == tries - 1:
            return None
        time.sleep(0.05 * (attempt + 1))
    return None


def read_doc(path):
    """`doc.json` as a dict, or None when the file is not a project."""
    data = _read_entry(path, "doc.json")
    if data is None:
        return None
    try:
        return json.loads(data.decode("utf-8"))
    except Exception:
        return None


def read_base(path):
    """The `base.png` bytes, or None."""
    return _read_entry(path, "base.png")


def base_size(png_bytes):
    """(width, height) from a PNG's IHDR, or None."""
    if not png_bytes or len(png_bytes) < 24 or png_bytes[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    w, h = struct.unpack(">II", png_bytes[16:24])
    return (w, h) if w and h else None


def item_count(path):
    """How many annotations a project holds (0 when it is empty or unreadable)."""
    doc = read_doc(path)
    if not isinstance(doc, dict):
        return 0
    items = doc.get("items")
    return len(items) if isinstance(items, list) else 0


def canvas_of(path):
    """(width, height) of the project's canvas, from doc.json."""
    doc = read_doc(path) or {}
    canvas = doc.get("canvas") or []
    if isinstance(canvas, list) and len(canvas) >= 2:
        try:
            return int(canvas[0]), int(canvas[1])
        except (TypeError, ValueError):
            pass
    size = base_size(read_base(path))
    return size or (0, 0)


def build(base_png, width, height):
    """The project's bytes: an empty document over that picture."""
    doc = dict(EMPTY_DOC)
    doc["canvas"] = [int(width), int(height)]
    doc["crop"] = [0, 0, int(width), int(height)]
    text = json.dumps(doc, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    # Same members, same compression choices as the host: doc.json deflated,
    # base.png stored (PNG is already compressed).
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("doc.json", text, compress_type=zipfile.ZIP_DEFLATED)
        z.writestr("base.png", base_png, compress_type=zipfile.ZIP_STORED)
    return buf.getvalue()


def write_project(path, base_png, width, height):
    """Create `path` as a project holding that picture and no annotations."""
    try:
        data = build(base_png, width, height)
        if not data:
            return False
        folder = os.path.dirname(path)
        if folder and not os.path.isdir(folder):
            os.makedirs(folder, exist_ok=True)
        with open(path, "wb") as f:
            f.write(data)
        return True
    except Exception:
        return False


def _read_file(path, tries=3):
    """Every byte of the file, or None — retried for the same reason as
    `_open_project`: a scanner can hold a picture for a few milliseconds and a
    half-read answer here would look like "this picture is unreadable"."""
    for attempt in range(tries):
        try:
            with open(path, "rb") as f:
                return f.read()
        except OSError:
            if attempt == tries - 1:
                return None
            time.sleep(0.05 * (attempt + 1))
    return None


def png_bytes_of(image_path):
    """The picture as PNG bytes: as they are when it already is one, else
    decoded to BGRA with GDI+ and encoded here (no third-party library)."""
    data = _read_file(image_path)
    if data is None:
        return None
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return data if base_size(data) else None
    decoded = _decode_bgra(image_path)
    if not decoded:
        return None
    width, height, pixels = decoded
    return _encode_png(width, height, pixels)


def _decode_bgra(src):
    """(width, height, premultiplied BGRA rows) through Windows' GDI+, one at a
    time (see `_GDI_LOCK`)."""
    gdiplus = _gdi_plus()      # its own lock, and taken before the decode's
    if gdiplus is None:
        return None
    with _GDI_LOCK:
        return _decode_bgra_once(src, gdiplus)


def _decode_bgra_once(src, gdiplus):
    """The decode itself; the caller holds `_GDI_LOCK`."""
    import ctypes

    class BitmapData(ctypes.Structure):
        _fields_ = [("width", ctypes.c_uint32), ("height", ctypes.c_uint32),
                    ("stride", ctypes.c_int), ("format", ctypes.c_int),
                    ("scan0", ctypes.c_void_p), ("reserved", ctypes.c_void_p)]

    pargb = 0x000E200B
    image = ctypes.c_void_p()
    bitmap = ctypes.c_void_p()
    data = BitmapData()
    locked = False
    try:
        if gdiplus.GdipLoadImageFromFile(ctypes.c_wchar_p(src), ctypes.byref(image)) != 0:
            return None
        w, h = ctypes.c_uint32(), ctypes.c_uint32()
        gdiplus.GdipGetImageWidth(image, ctypes.byref(w))
        gdiplus.GdipGetImageHeight(image, ctypes.byref(h))
        width, height = w.value, h.value
        if not width or not height:
            return None
        if gdiplus.GdipCreateBitmapFromScan0(width, height, 0, pargb, None,
                                             ctypes.byref(bitmap)) != 0:
            return None
        graphics = ctypes.c_void_p()
        if gdiplus.GdipGetImageGraphicsContext(bitmap, ctypes.byref(graphics)) != 0:
            return None
        gdiplus.GdipSetCompositingMode(graphics, 1)
        gdiplus.GdipDrawImageRectI(graphics, image, 0, 0, width, height)
        gdiplus.GdipDeleteGraphics(graphics)
        area = (ctypes.c_int * 4)(0, 0, width, height)
        if gdiplus.GdipBitmapLockBits(bitmap, area, 1, pargb, ctypes.byref(data)) != 0:
            return None
        locked = True
        step = abs(data.stride)
        raw = ctypes.string_at(data.scan0, step * height)
        if data.stride < 0:
            raw = b"".join(raw[y * step:(y + 1) * step] for y in range(height - 1, -1, -1))
        row = width * 4
        return width, height, b"".join(raw[y * step:y * step + row] for y in range(height))
    except Exception:
        return None
    finally:
        if locked:
            gdiplus.GdipBitmapUnlockBits(bitmap, ctypes.byref(data))
        if bitmap:
            gdiplus.GdipDisposeImage(bitmap)
        if image:
            gdiplus.GdipDisposeImage(image)


def whole_picture(png_bytes):
    """`png_bytes` cut to nothing: (the bytes, width, height) unchanged."""
    size = base_size(png_bytes)
    return (png_bytes, size[0], size[1]) if size else (None, 0, 0)


def crop_picture(png_bytes, box):
    """`png_bytes` cut down to `box` = (x, y, width, height), as PNG.

    A project's finished picture is its base with the annotations drawn on it,
    limited to its `crop` — the editor is the only thing that can draw, so a
    rebuild without the editor can put back the picture and the geometry, never
    the ink. That is exactly what this is for.

    Returns (png bytes, width, height); the very same bytes when the box is the
    whole picture, and (None, 0, 0) when the picture cannot be read.
    """
    size = base_size(png_bytes)
    if not size:
        return None, 0, 0
    try:
        x, y, w, h = (int(v) for v in box)
    except (TypeError, ValueError):
        return whole_picture(png_bytes)
    x, y = max(0, x), max(0, y)
    w, h = min(w, size[0] - x), min(h, size[1] - y)
    if w <= 0 or h <= 0 or (x, y, w, h) == (0, 0, size[0], size[1]):
        return whole_picture(png_bytes)
    # GDI+ only reads pictures from files, so the bytes go to one first.
    import tempfile
    decoded = None
    for attempt in range(3):
        # Fresh temp file per attempt: a scanner or a backup agent can hold the
        # one just written for a moment, and then GDI+ cannot open it. The same
        # reason `_read_file` and `_copy_file` retry — a compressed screenshot
        # in %TEMP% is exactly what those grab.
        handle, temp = tempfile.mkstemp(suffix=".png")
        try:
            with os.fdopen(handle, "wb") as f:
                f.write(png_bytes)
            decoded = _decode_bgra(temp)
        except Exception:
            decoded = None
        finally:
            try:
                os.remove(temp)
            except OSError:
                pass
        if decoded:
            break
        time.sleep(0.05 * (attempt + 1))
    if not decoded:
        return None, 0, 0
    width, height, pixels = decoded
    if (x + w > width) or (y + h > height):
        w, h = min(w, width - x), min(h, height - y)
        if w <= 0 or h <= 0:
            return None, 0, 0
    stride = width * 4
    rows = [pixels[(y + r) * stride + x * 4:(y + r) * stride + (x + w) * 4]
            for r in range(h)]
    return _encode_png(w, h, b"".join(rows)), w, h


def _encode_png(width, height, bgra):
    """A PNG (RGBA, no filtering) from premultiplied BGRA rows."""
    rows = []
    for y in range(height):
        line = bgra[y * width * 4:(y + 1) * width * 4]
        out = bytearray()
        out.append(0)  # filter: none
        for x in range(0, len(line), 4):
            b, g, r, a = line[x], line[x + 1], line[x + 2], line[x + 3]
            if a and a != 255:  # undo the host's premultiplied alpha
                b = min(255, (b * 255 + a // 2) // a)
                g = min(255, (g * 255 + a // 2) // a)
                r = min(255, (r * 255 + a // 2) // a)
            out.extend((r, g, b, a))
        rows.append(bytes(out))
    raw = b"".join(rows)

    def chunk(tag, payload):
        return (struct.pack(">I", len(payload)) + tag + payload
                + struct.pack(">I", zlib.crc32(tag + payload) & 0xFFFFFFFF))

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr)
            + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b""))
