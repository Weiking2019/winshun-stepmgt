# -*- coding: utf-8 -*-
"""The PDF twin of `docx_writer.py`: same steps, same sizes, no Word needed.

Layout matches the Word export on purpose — one picture per step, with

    20 pt    document title
    18 pt    "1. 步骤标题"   (bold, #1F4E79)
    14 pt    该步的说明      (upright, black)
             the picture, as wide as the text column

so a reader gets the same document whichever one was exported.

PDF generation is done by `vendor/fpdf` — PyFPDF 1.7.2, vendored as plain
source (LGPLv3+, license in `vendor/fpdf-LICENSE.txt`). It was picked over
fpdf2/reportlab because it is 185 KB with **no dependencies at all**: fpdf2
drags fontTools (18 MB) and Pillow (16 MB) in, reportlab 5 imports Pillow at
module level. This one embeds a TrueType font and subsets it itself, and reads
PNG/JPEG without Pillow — which matters because this plugin's .exe is meant to
stay small, and because Windows' own GDI+ already covers every other decoding
job here.

Chinese text wraps correctly: `multi_cell()` breaks a word that is wider than
the line character by character, which is exactly what CJK needs (there are no
spaces to break on). `split_only=True` gives those lines back so the layout can
be measured *before* anything is drawn — that is how a step keeps its heading,
note and picture on one page.
"""
import os
import struct
import sys
import warnings

HERE = os.path.dirname(os.path.abspath(__file__))

# PyFPDF's cmap reader chats about a handful of signed offsets in Deng.ttf
# ("cmap value too big/small"): ~30 lines every export, all harmless — the
# font still loads, subsets and renders. Quiet just that message, not the rest.
warnings.filterwarnings("ignore", message="cmap value too big/small")


def _vendor_dir():
    """Where the vendored `fpdf` package lives — script mode and onefile exe."""
    for folder in (os.path.join(HERE, "vendor"),                       # python main.py
                   os.path.join(getattr(sys, "_MEIPASS", ""), "vendor")):  # PyInstaller
        if folder and os.path.isdir(os.path.join(folder, "fpdf")):
            return folder
    return ""


_V = _vendor_dir()
if _V and _V not in sys.path:
    sys.path.insert(0, _V)

try:
    from fpdf import FPDF
except ImportError as e:                                    # pragma: no cover
    raise ImportError("PDF 导出需要 vendor/fpdf（随插件提供）：%s" % e)

# --- the page -------------------------------------------------------------
# A4 in millimetres, with the same 1 inch margins the Word file uses, so the
# two exports put the same pixels in the same place.
PAGE_W, PAGE_H = 210.0, 297.0
MARGIN = 25.4
TEXT_W = PAGE_W - 2 * MARGIN                                # 159.2 mm
TEXT_H = PAGE_H - 2 * MARGIN                                # 246.2 mm
MAX_IMAGE_H = TEXT_H * 0.80                                 # a tall shot still fits

FONT_TITLE, FONT_HEAD, FONT_NOTE = 20, 18, 14
LINE_TITLE, LINE_HEAD, LINE_NOTE = 9.0, 8.0, 6.4            # mm between baselines
HEAD_COLOR = (31, 78, 121)                                  # 1F4E79, as in the docx
GAP_AFTER_HEAD = 1.0
GAP_AFTER_NOTE = 2.5
GAP_AFTER_IMAGE = 4.0

# Windows ships these. 等线/DengXian is the cleanest pair (body + real bold);
# SimHei is the fallback that is on every Chinese install. Only single-face
# .ttf files can be used — PyFPDF 1.7.2 cannot open a .ttc collection.
FONT_CANDIDATES = (
    ("Deng.ttf", "Dengb.ttf"),
    ("simhei.ttf", "simhei.ttf"),
    ("simkai.ttf", "simkai.ttf"),
)


def _font_dir():
    return os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")


def _pick_fonts():
    """(body_path, bold_path) of a CJK TrueType face pair, or ("", "")."""
    root = _font_dir()
    for body, bold in FONT_CANDIDATES:
        p = os.path.join(root, body)
        if os.path.isfile(p):
            q = os.path.join(root, bold)
            return p, (q if os.path.isfile(q) else p)
    return "", ""


def _image_size(path):
    """(w, h) in pixels for a PNG or a JPEG, or None when it cannot be read."""
    try:
        with open(path, "rb") as f:
            data = f.read()
    except OSError:
        return None
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        return struct.unpack(">II", data[16:24])
    if data[:2] == b"\xff\xd8":
        i = 2
        while i < len(data) - 9:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xD8, 0xD9, 0x01) or 0xD0 <= marker <= 0xD7:
                i += 2
                continue
            seg_len = struct.unpack(">H", data[i + 2:i + 4])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                          0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return w, h
            i += 2 + seg_len
    return None


def _fit(width_px, height_px):
    """Pixel size -> (w, h) in mm: as wide as the column, never distorted."""
    if not width_px or not height_px:
        return TEXT_W, TEXT_W * 0.5
    w = TEXT_W
    h = height_px * (TEXT_W / float(width_px))
    if h > MAX_IMAGE_H:
        h = MAX_IMAGE_H
        w = width_px * (MAX_IMAGE_H / float(height_px))
    return w, h


class _Doc(FPDF):
    def __init__(self, **kw):
        FPDF.__init__(self, orientation="P", unit="mm", format="A4")
        self.set_auto_page_break(False)      # the layout places breaks itself
        self.set_margins(MARGIN, MARGIN, MARGIN)

    def header(self):
        pass

    def footer(self):
        pass

    def _textstring(self, s):
        """PDF text strings, with a working path for CJK metadata.

        PyFPDF 1.7.2 wraps everything in `(…)` and escapes it, which assumes
        latin-1; a Chinese /Title then reaches `output()` as characters it
        cannot encode and the whole export fails with UnicodeEncodeError.
        The PDF spec has a second form for exactly this: a hex string holding
        UTF-16BE behind a BOM.
        """
        text = u"%s" % (s,)
        if any(ord(ch) > 255 for ch in text):
            return "<FEFF%s>" % text.encode("utf-16-be").hex().upper()
        return FPDF._textstring(self, text)


def _lines(pdf, text, line_h):
    """How many lines `text` takes in the column, without drawing it."""
    if not text:
        return 0
    try:
        return max(1, len(pdf.multi_cell(TEXT_W, line_h, text, split_only=True)))
    except Exception:
        # PyFPDF raises on some control characters; one generous line then.
        return 1 + text.count("\n") + len(text) // 40


def write_pdf(out_path, title, shots):
    """shots: list of dicts with keys: title, note, file (path to the picture).

    Returns out_path. Raises OSError("no font") when Windows has none of the
    CJK faces above — the caller turns that into a readable notice instead of
    writing a PDF full of boxes.
    """
    body_font, bold_font = _pick_fonts()
    if not body_font:
        raise OSError("找不到中文字体（%s 下的 等线/黑体/楷体）" % _font_dir())

    pdf = _Doc()
    pdf.set_title(title or "截图教程")
    pdf.set_author("Win顺 截图步骤管理")
    pdf.set_creator("Win顺 截图步骤管理")
    pdf.add_font("CJK", "", body_font, uni=True)
    pdf.add_font("CJK", "B", bold_font, uni=True)
    pdf.add_page()
    y = MARGIN

    def room():
        return PAGE_H - MARGIN - y

    # --- the document title -------------------------------------------------
    pdf.set_font("CJK", "B", FONT_TITLE)
    pdf.set_text_color(0, 0, 0)
    title_lines = _lines(pdf, title or "截图教程", LINE_TITLE)
    pdf.multi_cell(TEXT_W, LINE_TITLE, title or "截图教程")
    y = pdf.get_y() + (GAP_AFTER_NOTE if title_lines else 0)

    for idx, shot in enumerate(shots, 1):
        heading = "%d. %s" % (idx, shot.get("title") or ("步骤 %d" % idx))
        note = (shot.get("note") or "").strip()
        path = shot.get("file") or ""
        size = _image_size(path) if path and os.path.isfile(path) else None

        pdf.set_font("CJK", "B", FONT_HEAD)
        head_lines = _lines(pdf, heading, LINE_HEAD)
        pdf.set_font("CJK", "", FONT_NOTE)
        note_lines = _lines(pdf, note, LINE_NOTE)
        img_w, img_h = _fit(*(size or (0, 0)))

        need = head_lines * LINE_HEAD + (GAP_AFTER_HEAD if note_lines else 0)
        need += note_lines * LINE_NOTE + (GAP_AFTER_NOTE if size else 0)
        need += img_h + GAP_AFTER_IMAGE
        # Keep the step whole: if it cannot fit here but fits on a fresh page,
        # turn the page rather than splitting heading from picture.
        if need <= TEXT_H and need > room():
            pdf.add_page()
            y = MARGIN
        elif size and img_h > room() - (need - img_h) and img_h <= TEXT_H:
            pdf.add_page()
            y = MARGIN

        pdf.set_font("CJK", "B", FONT_HEAD)
        pdf.set_text_color(*HEAD_COLOR)
        pdf.multi_cell(TEXT_W, LINE_HEAD, heading)
        y = pdf.get_y()
        if note_lines:
            pdf.set_font("CJK", "", FONT_NOTE)
            pdf.set_text_color(0, 0, 0)
            pdf.multi_cell(TEXT_W, LINE_NOTE, note)
            y = pdf.get_y() + GAP_AFTER_NOTE
        else:
            y = pdf.get_y() + GAP_AFTER_HEAD
        if size:
            try:
                pdf.image(path, x=MARGIN, y=y, w=img_w, h=img_h)
            except Exception:
                pass          # an unreadable picture must not lose the words
            y += img_h
        pdf.set_y(min(y + GAP_AFTER_IMAGE, PAGE_H - MARGIN))

    folder = os.path.dirname(out_path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    pdf.output(out_path, "F")
    return out_path
