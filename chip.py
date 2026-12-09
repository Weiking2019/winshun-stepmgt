"""The step number as a filled chip, drawn with Windows' own GDI+.

Why a picture at all: the host's list rows give a plugin three places for
something visual — a 20 px `icon`, a text `badge` on the right, and the title
itself. The title cannot be a coloured block (its colour is fixed by
`PluginUiList.qml`), the badge's background is the theme's own chip colour and
only its *words* take a tone, and Phosphor ships no filled number circles. So a
real "the number sits in its own colour block" has to be an image.

Two things make that cheap here:

* `resolveSafeImage()` accepts `data:image/png;base64,…` up to 512 KB, so the
  chip never has to touch the disk — no cache folder to prune, no stale files
  to explain.
* `wsedit._encode_png()` already turns premultiplied BGRA into a PNG, which is
  exactly what a GDI+ `PixelFormat32bppPARGB` surface holds.

The colours come from the host's own appearance message
(`nativeLook.accent` / `accentText`), so the chip matches the user's theme
instead of guessing a blue. `theme_key()` folds those into one string; when it
changes the cache is dropped and the chips are drawn again.
"""

import base64
import ctypes
from ctypes import wintypes

import wsedit

# PixelFormat32bppPARGB — the same surface wsedit locks onto.
PARGB = 0x000E200B
SIZE = 40          # drawn at 40 px, shown at 20 DIP (crisp on a 200% display)
_STYLE_BOLD = 1
_UNIT_PIXEL = 2
_ALIGN_CENTER = 1
_CACHE = {}
_KEY = [""]


class _StartupInput(ctypes.Structure):
    _fields_ = [("version", ctypes.c_uint32),
                ("callback", ctypes.c_void_p),
                ("suppressBackgroundThread", wintypes.BOOL),
                ("suppressExternalCodecs", wintypes.BOOL)]


class _RectF(ctypes.Structure):
    _fields_ = [("x", ctypes.c_float), ("y", ctypes.c_float),
                ("w", ctypes.c_float), ("h", ctypes.c_float)]


def _argb(hex_color, fallback):
    """'#aarrggbb' or '#rrggbb' (as the host sends them) -> GDI+ ARGB int."""
    text = (hex_color or "").strip().lstrip("#")
    if len(text) == 8:
        try:
            return int(text, 16)
        except ValueError:
            pass
    if len(text) == 6:
        try:
            return 0xFF000000 | int(text, 16)
        except ValueError:
            pass
    return fallback


def theme_key(look):
    """One string for "which colours would the chips be drawn in"."""
    look = look or {}
    return "%s|%s" % (look.get("accent") or "", look.get("accentText") or "")


def _draw(number, fill, ink):
    """A circle in `fill` with the number in `ink`, as PNG bytes ("" on failure)."""
    gdiplus = ctypes.WinDLL("gdiplus")
    token = ctypes.c_void_p()
    if gdiplus.GdiplusStartup(ctypes.byref(token),
                              ctypes.byref(_StartupInput(1, None, False, False)),
                              None) != 0:
        return b""
    bitmap = ctypes.c_void_p()
    graphics = ctypes.c_void_p()
    brush = ctypes.c_void_p()
    family = ctypes.c_void_p()
    font = ctypes.c_void_p()
    fmt = ctypes.c_void_p()
    buf = ctypes.create_string_buffer(SIZE * SIZE * 4)
    try:
        if gdiplus.GdipCreateBitmapFromScan0(SIZE, SIZE, SIZE * 4, PARGB,
                                            ctypes.cast(buf, ctypes.c_void_p),
                                            ctypes.byref(bitmap)) != 0:
            return b""
        if gdiplus.GdipGetImageGraphicsContext(bitmap, ctypes.byref(graphics)) != 0:
            return b""
        gdiplus.GdipSetSmoothingMode(graphics, 4)          # AntiAlias
        gdiplus.GdipSetTextRenderingHint(graphics, 5)      # AntiAliasGridFit
        gdiplus.GdipGraphicsClear(graphics, 0x00000000)
        if gdiplus.GdipCreateSolidFill(fill, ctypes.byref(brush)) != 0:
            return b""
        gdiplus.GdipFillEllipseI(graphics, brush, 0, 0, SIZE, SIZE)
        gdiplus.GdipDeleteBrush(brush)
        brush = ctypes.c_void_p()

        text = str(number)
        # One digit wants the whole circle; three have to shrink to fit.
        em = {1: 26.0, 2: 20.0}.get(len(text), 15.0)
        if gdiplus.GdipCreateFontFamilyFromName(ctypes.c_wchar_p("Segoe UI"),
                                                None, ctypes.byref(family)) != 0:
            return b""
        if gdiplus.GdipCreateFont(family, ctypes.c_float(em), _STYLE_BOLD,
                                  _UNIT_PIXEL, ctypes.byref(font)) != 0:
            return b""
        if gdiplus.GdipCreateStringFormat(0, 0, ctypes.byref(fmt)) != 0:
            return b""
        gdiplus.GdipSetStringFormatAlign(fmt, _ALIGN_CENTER)
        gdiplus.GdipSetStringFormatLineAlign(fmt, _ALIGN_CENTER)
        if gdiplus.GdipCreateSolidFill(ink, ctypes.byref(brush)) != 0:
            return b""
        box = _RectF(0.0, 0.0, float(SIZE), float(SIZE))
        gdiplus.GdipDrawString(graphics, ctypes.c_wchar_p(text), len(text), font,
                               ctypes.byref(box), fmt, brush)
        gdiplus.GdipDeleteGraphics(graphics)
        graphics = ctypes.c_void_p()
        return wsedit._encode_png(SIZE, SIZE, buf.raw)
    except Exception:
        return b""
    finally:
        # Only one of these is alive at a time (the fill brush is deleted before
        # the ink one is made), so a single delete per kind is enough.
        for handle, drop in ((brush, gdiplus.GdipDeleteBrush),
                             (font, gdiplus.GdipDeleteFont),
                             (fmt, gdiplus.GdipDeleteStringFormat),
                             (family, gdiplus.GdipDeleteFontFamily),
                             (graphics, gdiplus.GdipDeleteGraphics),
                             (bitmap, gdiplus.GdipDisposeImage)):
            if handle:
                try:
                    drop(handle)
                except Exception:
                    pass
        gdiplus.GdiplusShutdown(token)


def uri(number, look):
    """`data:image/png;base64,…` for step `number`, or "" when it cannot be drawn.

    Cached by (colours, number): a list of 30 steps asks for 30 strings, and a
    refresh asks for the same 30 again — drawing each one once keeps a window
    that patches itself every couple of seconds cheap.
    """
    look = look or {}
    fill = _argb(look.get("accent"), 0xFF0B6BCB)
    ink = _argb(look.get("accentText"), 0xFFFFFFFF)
    key = theme_key(look)
    if key != _KEY[0]:
        _CACHE.clear()
        _KEY[0] = key
    got = _CACHE.get(number)
    if got is not None:
        return got
    png = _draw(number, fill, ink)
    got = ("data:image/png;base64," + base64.b64encode(png).decode("ascii")) if png else ""
    _CACHE[number] = got
    return got
