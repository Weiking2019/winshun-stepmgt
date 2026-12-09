# -*- coding: utf-8 -*-
"""Minimal DOCX writer (standard library only).

Builds a Word document from a list of shots: each shot is a heading, then its
note, then the embedded picture. No python-docx / Pillow required.

Layout rules worth knowing before touching the sizes: the step heading is 18 pt,
the note and any other body text is 14 pt upright (the note used to be a grey
italic caption under the picture — it moved up to just below the heading, so it
is body text now), and the document title is 20 pt so the outline still has a top.
"""

import os
import re
import struct
import zipfile
def escape(text):
    """The three entities XML text needs, without pulling in xml.sax.

    xml.sax.saxutils drags urllib.request along, which drags hashlib, which
    drags OpenSSL's 5 MB into a packaged plugin. This is the whole of what
    escape() did for us.
    """
    return (str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))

EMU_PER_INCH = 914400
EMU_PER_TWIP = 635  # 1 twip = 1/1440 inch

# A4 (11906 twips wide) with 1440-twip left and right margins leaves 9026 twips
# of text width, i.e. 6.27 inches. Keep pictures inside that, otherwise Word
# shows them cropped at the right edge of the page.
PAGE_TEXT_WIDTH_EMU = (11906 - 2 * 1440) * EMU_PER_TWIP     # 5 731 510
# And inside the printable height, so a tall screenshot stays on one page with
# room left for its heading and its note.
PAGE_TEXT_HEIGHT_EMU = (16838 - 2 * 1440) * EMU_PER_TWIP    # 8 863 010
MAX_IMAGE_HEIGHT_EMU = int(PAGE_TEXT_HEIGHT_EMU * 0.80)


def _fit(width_px, height_px):
    """Pixel size -> (cx, cy) in EMU, as big as fits, never distorted."""
    cx = width_px * EMU_PER_INCH / 96.0
    cy = height_px * EMU_PER_INCH / 96.0
    scale = 1.0
    if cx > PAGE_TEXT_WIDTH_EMU:
        scale = PAGE_TEXT_WIDTH_EMU / cx
    if cy * scale > MAX_IMAGE_HEIGHT_EMU:
        scale = MAX_IMAGE_HEIGHT_EMU / cy
    return int(cx * scale), int(cy * scale)


def _png_size(path):
    with open(path, "rb") as f:
        head = f.read(24)
    if len(head) >= 24 and head[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", head[16:24])
        return w, h
    return None


def _jpeg_size(path):
    with open(path, "rb") as f:
        data = f.read()
    if not data.startswith(b"\xff\xd8"):
        return None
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
        if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
            h, w = struct.unpack(">HH", data[i + 5:i + 9])
            return w, h
        i += 2 + seg_len
    return None


def image_size(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".png":
        return _png_size(path)
    if ext in (".jpg", ".jpeg"):
        return _jpeg_size(path)
    return None


def _image_ext(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".jpg", ".jpeg"):
        return "jpeg"
    if ext == ".png":
        return "png"
    if ext == ".gif":
        return "gif"
    if ext == ".bmp":
        return "bmp"
    return "png"


def _content_types(exts):
    defaults = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
    ]
    seen = set()
    for ext in exts:
        if ext in seen:
            continue
        seen.add(ext)
        mime = "image/" + ("jpeg" if ext == "jpg" else ext)
        defaults.append('<Default Extension="%s" ContentType="%s"/>' % (ext, mime))
    defaults.extend([
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ])
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            + "".join(defaults) + "</Types>")


ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
    '</Relationships>'
)

STYLES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    # 14 pt body: 28 half-points. Every style that does not say otherwise
    # inherits this, so "正文 14 号" is one number in one place.
    '<w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/>'
    '<w:sz w:val="28"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:pPr><w:spacing w:after="120"/></w:pPr></w:style>'
    # The document title stays one step above the step headings (20 vs 18 pt),
    # otherwise the outline has no top.
    '<w:style w:type="paragraph" w:styleId="Title">'
    '<w:name w:val="Title"/><w:pPr><w:spacing w:after="240"/></w:pPr>'
    '<w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:style>'
    # 18 pt step heading: 36 half-points.
    '<w:style w:type="paragraph" w:styleId="Heading2">'
    '<w:name w:val="heading 2"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/></w:pPr>'
    '<w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="36"/></w:rPr></w:style>'
    # The step's note sits right under its heading, so it is body text now:
    # 14 pt (inherited), upright, black — not the grey italic caption it was
    # when it trailed the picture. keepNext holds it with the image below.
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Note">'
    '<w:name w:val="说明"/><w:pPr><w:keepNext/><w:spacing w:after="200"/></w:pPr>'
    '<w:rPr><w:sz w:val="28"/></w:rPr></w:style>'
    '</w:styles>'
)

CORE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    '<dc:title>截图教程</dc:title><dc:creator>Win顺 截图步骤管理</dc:creator>'
    '</cp:coreProperties>'
)

APP = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    '<Application>WinShun Shot Manager</Application></Properties>'
)


def _p(text, style=None, center=False):
    ppr = ""
    if style or center:
        parts = []
        if style:
            parts.append('<w:pStyle w:val="%s"/>' % style)
        if center:
            parts.append('<w:jc w:val="center"/>')
        ppr = "<w:pPr>" + "".join(parts) + "</w:pPr>"
    runs = ""
    for i, chunk in enumerate(re.split(r"(\n)", text)):
        if chunk == "\n":
            runs += "<w:br/>"
        elif chunk:
            runs += "<w:t xml:space=\"preserve\">%s</w:t>" % escape(chunk)
    return "<w:p>%s<w:r>%s</w:r></w:p>" % (ppr, runs)


def _image_p(rel_id, cx, cy, doc_pr_id, name):
    return (
        "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:drawing>"
        '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        '<wp:extent cx="%d" cy="%d"/><wp:docPr id="%d" name="%s"/>'
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
        "<pic:pic>"
        '<pic:nvPicPr><pic:cNvPr id="%d" name="%s"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic></wp:inline>"
        "</w:drawing></w:r></w:p>"
    ) % (cx, cy, doc_pr_id, escape(name), doc_pr_id, escape(name), rel_id, cx, cy)


def write_docx(out_path, title, shots):
    """shots: list of dicts with keys: title, note, file (path to image)."""
    rels = []
    media = []
    body = [_p(title, "Title")]
    exts = set()

    for idx, shot in enumerate(shots, 1):
        heading = shot.get("title") or ("步骤 %d" % idx)
        body.append(_p("%d. %s" % (idx, heading), "Heading2"))
        # The note comes straight after the heading, before the picture: it says
        # what this step does, so it has to be readable before the screenshot.
        # No empty paragraph when there is no note — the heading already carries
        # `spacing after`, and a stray blank line above every picture reads as a
        # mistake.
        note = shot.get("note") or ""
        if note:
            body.append(_p(note, "Note"))
        path = shot.get("file") or ""
        if path and os.path.isfile(path):
            ext = _image_ext(path)
            exts.add(ext)
            rel_id = "rIdImg%d" % idx
            media_name = "image%d.%s" % (idx, ext)
            rels.append(
                '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/%s"/>'
                % (rel_id, media_name)
            )
            media.append((media_name, path))
            size = image_size(path) or (1280, 720)
            cx, cy = _fit(size[0], size[1])
            body.append(_image_p(rel_id, cx, cy, idx, media_name))

    sect = (
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    )
    doc = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<w:body>" + "".join(body) + sect + "</w:body></w:document>"
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + "".join(rels) + "</Relationships>"
    )

    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _content_types(exts))
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", doc_rels)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("docProps/core.xml", CORE)
        z.writestr("docProps/app.xml", APP)
        for name, src in media:
            z.write(src, "word/media/" + name)
    return out_path
