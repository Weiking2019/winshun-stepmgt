# -*- coding: utf-8 -*-
"""截图步骤管理 (Shot Manager) — one tutorial is one folder, every step one project.

Three files, three jobs, no overlap:

  <folder>\\data\\<root>.wsedit
      The step itself: the picture (base.png) *and* every vector annotation
      (doc.json), in exactly the format Win顺's editor writes — a plain zip.
      One per step, and the only thing worth backing up or copying around.
  <folder>\\data\\shots.json
      Order, step titles, notes, document title. Never a picture — and the only
      copy of the words, since a project holds pictures and annotations only.
      So it is the truth, and the list on screen is a view of it: "clear the
      list" and "remove" work on the view and never write an empty list over
      it. Importing the folder again reads every title and note back.
  <plugin data>\\cache\\<root>-r<ms>.png
      The rendered picture: base with the annotations burnt in, which only
      Win顺's editor can draw. Derived and rebuildable from the project. It has
      to live here rather than beside the projects because the host will only
      display a picture from inside its own data folder (`resolveSafeImage`).

Steps imported from the clipboard history but with no folder picked yet keep
their project in `<plugin data>\\docs` instead of `<folder>\\data`.

Editing goes through Win顺 0.76's `picture_edit`: the picture and its project
are copied into `<plugin data>\\edit`, the host opens them in the official
annotation editor, and what the user finishes is written back into the cache and
the project — no clipboard, no history, no keystrokes, no polling. So a step
always has exactly one project and one picture, however many times it is edited.
"""
import filecmp
import hashlib
import json
import os
import re
import shutil
import threading
import time
from datetime import datetime

import winshun
import wsedit
import chip
from docx_writer import write_docx

IMG_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp")
STATE = {}
# _save() answer when it refused to write: "list is empty, the file still has steps".
SAVE_KEPT = "<kept>"
# _save() answer when the file could not be read: nothing was written at all.
SAVE_BUSY = "<busy>"
# A step is `in` (part of the tutorial) or `out` (kept in the list, skipped on
# export, its title and note still in shots.json). "I don't want this one *for
# now*" had nowhere to live before: the only ways out were deleting it — which
# took its words with it — or leaving it in, which put it in the Word file.
STATE_OUT = "out"
# A step waiting for the user to say yes: {"id": <shot id>, "at": <time>}. The
# delete window reads it, and the delete itself re-finds the step by id, so a
# list that moved underneath the window can never delete the wrong one.
CONFIRM = {"id": ""}
# Circled digits for the step numbers in the list. The number used to sit in
# the title as "01. " *and* again in the right-hand badge — twice for one fact.
# Now it is one mark, at the front of the row, where the eye lands first.
_CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"
# How much of a step's note the list row carries. The host elides the second
# line to the column width anyway (`PluginUiList.qml:272`), so this only keeps
# the JSON patch from hauling a whole essay around on every keystroke — and
# stays well under the host's own 500-character limit for a field.
SUB_LEN = 200
# The host's colours, as last told by the `appearance` message (nativeLook).
# The step chips are drawn in these, so they follow the user's theme instead of
# guessing a blue. Empty until the first appearance arrives — `chip.uri()` then
# falls back to a fixed accent.
LOOK = {}
# The newest clipboard picture, taken in by the 「粘贴剪贴板图片」 button at the
# bottom of the left pane. It used to be a global hotkey; the button does the
# same job without claiming a key combination, and `GRAB` below still keeps the
# last id taken so pressing it twice does not add the same picture twice.
LAST_SAVE = {"path": "", "at": 0.0}
# A `change` for the step that was just left, still in flight.
LATE = {"until": 0.0, "title": None, "note": None}
# The folder just auto-imported: recognises the stale change the host's old box
# writes back when the window tree is rebuilt (see _stale_folder_writeback).
FOLDER_IMPORTED = {"value": "", "prev": "", "at": 0.0}
# The rows last given to the host's list. A patch only goes out when they really
# differ: replacing the list's model resets its currentIndex to the first row.
ITEMS_CACHE = {"items": None}
# Which step the three text controls are showing, and what they hold. The host
# echoes every control's value back with every event; without this, text left
# over from a step that no longer exists looks exactly like a fresh edit.
BOXES = {"shot": None, "title": "", "note": "", "doc": None}
PLUGIN = None
# The edit opened in Win顺's annotation editor, by the session id the host gave
# us: `{session: {"id": step id, "project": where the project is written}}`.
# One at a time, because the editor only holds one picture (a second hand-off
# ends the first with `saved: false`).
EDITS = {}
# The steps waiting their turn in the annotation editor, one after another.
# A cached picture can be rebuilt from its project alone, but only the official
# editor can *draw* the annotations — so a cache folder that was cleared leaves
# pictures of bare screenshots, and the only honest fix is to hand each of them
# to the editor once more. `ids` is list order, `at` the next one to hand over,
# `misses` counts closed-without-完成 in a row (two and the queue stops, rather
# than opening seven windows in a row for someone who is closing them on
# purpose). `busy` keeps `_queue_next` from re-entering itself.
QUEUE = {"ids": [], "at": 0, "done": 0, "skipped": 0, "misses": 0,
         "stop": False, "busy": False}
# The last clipboard picture the 「粘贴剪贴板图片」 button took, so pressing it
# twice does not make the same screenshot two steps. Kept out of STATE on
# purpose: `shots.json` is the user's file, and this is not one of their
# settings.
GRAB = {"id": 0}
# What the preview asks for before it starts eating the window's spare height
# (`fill` on the node). Below this it keeps this height and the right pane
# scrolls; above it, every extra pixel of the window goes into the picture
# rather than into a blank strip under the buttons.
PREVIEW_H = 360


def _debug(text):
    winshun.debug("[step] " + str(text))


def _state_file():
    """The step list lives in the tutorial folder, beside the pictures.

    One folder, one tutorial: `<folder>\\data\\shots.json` carries the order,
    the step titles, the notes and the document title, so copying the folder
    hands the whole tutorial over. Until a folder is chosen the list has
    nowhere else to be and stays in the plugin's own data folder.

    Layout of `<folder>\\data`: shots.json (this list) + one `<root>.wsedit` per
    step (the picture and its annotations, in one file). The rendered pictures
    the window shows and Word gets live in the plugin's own `cache` folder,
    since the host only displays pictures from inside its data folder.
    """
    folder = STATE.get("folder") or ""
    if folder and os.path.isdir(folder):
        return os.path.join(folder, "data", "shots.json")
    return os.path.join(PLUGIN.data_dir, "shots.json") if PLUGIN.data_dir else ""


def _pointer_file():
    """Where the plugin remembers which folder was open last."""
    return os.path.join(PLUGIN.data_dir, "location.json") if PLUGIN.data_dir else ""


def _cache_dir():
    """Rendered pictures: preview and Word export read them, nothing else keeps them.

    The window may only show a picture inside the plugin's own data folder
    (`resolveSafeImage`), which is why the rendered copy lives here instead of
    beside the projects. It is derived: the project holds the picture and the
    annotations, so this folder can be emptied at any time and rebuilt.
    """
    d = os.path.join(PLUGIN.data_dir, "cache") if PLUGIN.data_dir else ""
    if d and not os.path.isdir(d):
        try:
            os.makedirs(d, exist_ok=True)
        except Exception as e:
            _debug("make cache folder failed: %r" % e)
    return d


def _docs_dir():
    """Where a step's project goes when no tutorial folder is open."""
    d = os.path.join(PLUGIN.data_dir, "docs") if PLUGIN.data_dir else ""
    if d and not os.path.isdir(d):
        try:
            os.makedirs(d, exist_ok=True)
        except Exception as e:
            _debug("make docs folder failed: %r" % e)
    return d


def _clip_root():
    return os.path.join(os.environ.get("LOCALAPPDATA", ""), "WinShun", "clipboard")


def _plain_name(name):
    """A file name we are willing to join under a folder.

    `shots.json` travels with the tutorial folder: it gets copied, handed to
    someone else, downloaded. Nothing in it is trusted, so `src`, `doc` and
    `render` are only ever plain names — no directory, no drive, no `..`, no
    leading dot. Anything else is dropped and the step is rebuilt instead.
    """
    if not isinstance(name, str):
        return ""
    name = name.strip()
    if not name or name in (".", ".."):
        return ""
    if name != os.path.basename(name) or ":" in name or name.startswith("."):
        return ""
    return name


def _src_path(shot):
    """The step's original picture: its name, joined under the open folder.

    Only the name is kept in `shots.json`, so a copy of the tutorial folder
    points at *its own* pictures, and a delete can only ever reach files that
    are right there.
    """
    name = _plain_name((shot or {}).get("src") or "")
    folder = STATE.get("folder") or ""
    return os.path.join(folder, name) if (folder and name) else ""


def _annot_dir(shot=None):
    """Where a step's `.wsedit` belongs: a `data` folder beside the pictures.

    The user picks a folder of screenshots once. Keeping the projects in
    `<that folder>\\data` means copying, backing up or handing the tutorial over
    carries the pictures and their annotations together. Steps imported from
    the clipboard *before that button was removed* have no folder of their own
    and stay in the plugin's `docs` folder — nothing new lands there.
    """
    folder = STATE.get("folder") or ""
    if folder and os.path.isdir(folder):
        return os.path.join(folder, "data")
    return _docs_dir()


def _doc_path(shot):
    """The step's project file, or "" when it has none yet."""
    name = _plain_name((shot or {}).get("doc") or "")
    if not name:
        return ""
    folder = _annot_dir(shot)
    if folder and not os.path.isdir(folder):
        try:
            os.makedirs(folder, exist_ok=True)
        except Exception as e:
            _debug("make project folder failed: %r" % e)
            return ""
    return os.path.join(folder, name)


def _doc_name(shot):
    """Where a new project goes: `<the picture's root name>.wsedit`."""
    stem = _root_stem((shot or {}).get("src") or (shot or {}).get("doc") or
                      (shot or {}).get("file") or "")
    return "%s.wsedit" % (stem or "step")


def _render_path(shot):
    """The rendered picture (base + annotations) this step shows and exports."""
    name = _plain_name((shot or {}).get("render") or "")
    if not name:
        return ""
    folder = _cache_dir()
    return os.path.join(folder, name) if folder else ""


def _tutorial_tag(folder):
    """A short, stable tag for a tutorial folder, so the shared cache stays sorted.

    One cache folder serves every tutorial the plugin ever opened. Naming a
    picture after `tag-root` is what lets pruning tell "mine, no longer used"
    from "another tutorial's, hands off" — without it, two tutorials holding
    pictures of the same name would fight over one file.
    """
    if not folder:
        return "00000000"
    return hashlib.sha1(os.path.normcase(folder).encode("utf-8")).hexdigest()[:8]


def _render_prefix(shot):
    """The head of this step's cached picture: `<tutorial tag>-<picture root>`."""
    folder = os.path.dirname(_annot_dir(shot)) or STATE.get("folder") or ""
    root = _root_stem((shot or {}).get("src") or (shot or {}).get("doc") or "") or "step"
    return "%s-%s" % (_tutorial_tag(folder), root)


def _remove_file(path):
    """Delete a file, waiting out the short lock Windows puts on it.

    The preview panel and the QML image cache hold a picture open for a moment
    after it is replaced; a plain os.remove() loses that race and the old file
    stays forever. Try a few times, then say so in the log.
    """
    if not path or not os.path.isfile(path):
        return True
    for attempt in range(3):
        try:
            os.remove(path)
            return True
        except FileNotFoundError:
            return True
        except OSError as e:
            if attempt == 2:
                _debug("could not delete %s: %r" % (path, e))
                return False
            time.sleep(0.1 * (attempt + 1))
    return False


def _copy_file(src, dst):
    """Copy a picture, waiting out Windows' short lock on a fresh file.

    The window holds the cached picture open for a moment (QML caches by URL)
    and a virus scanner can hold a file it has just seen, so a single copy2()
    now and then loses the race with "another program is using this file".
    Three tries over half a second is enough in practice.
    """
    last = None
    for attempt in range(3):
        try:
            shutil.copy2(src, dst)
            return True
        except OSError as e:
            last = e
            time.sleep(0.1 * (attempt + 1))
    _debug("copy %s -> %s failed: %r" % (os.path.basename(src),
                                         os.path.basename(dst), last))
    return False


# The last millisecond a cached picture was named after. Two renders in the same
# millisecond (a refresh over a list, a rebuild right after an edit) would get
# the same name and the second would quietly overwrite the first — the window
# keys pictures by URL, so that looks like "the picture did not change".
RENDER_STAMP = {"last": 0}


def _render_name(shot):
    """A name for a new cached picture that no earlier one has used."""
    stamp = int(time.time() * 1000)
    if stamp <= RENDER_STAMP["last"]:
        stamp = RENDER_STAMP["last"] + 1
    RENDER_STAMP["last"] = stamp
    return "%s-r%d.png" % (_render_prefix(shot), stamp)


def _put_render(shot, src):
    """Cache the rendered picture for this step, dropping the one it replaces.

    The file is always a real PNG. The editor hands back what it was given, so a
    step imported from a `.jpg` comes back as a JPEG — writing those bytes to a
    `.png` name leaves a JPEG with the wrong extension, and `pdf_writer` picks
    its parser by extension: that picture would silently drop out of the PDF.
    `wsedit.png_bytes_of` decodes it (GDI+) and encodes a PNG, and only when
    that fails does the file get copied as it came.

    A new file name every time: the host's QML image cache keys on the URL, so
    writing over the old path would keep showing the old picture.
    """
    folder = _cache_dir()
    if not folder:
        return False
    name = _render_name(shot)
    dst = os.path.join(folder, name)
    old = _render_path(shot)
    data = wsedit.png_bytes_of(src)
    if data:
        try:
            with open(dst, "wb") as f:
                f.write(data)
        except Exception as e:
            _debug("write render failed: %r" % e)
            return False
    elif not _copy_file(src, dst):
        _debug("render copied as it came: %s could not be decoded to PNG"
               % os.path.basename(src or ""))
        return False
    shot["render"] = name
    shot.pop("renderStale", None)  # a real render: every annotation is in it
    if old and os.path.normcase(old) != os.path.normcase(dst):
        _remove_file(old)
    return True


def _prune_renders():
    """Keep one cached picture per step, and every one a project still owns.

    Two things make a picture worth keeping: the list points at it, or a
    `.wsedit` in the folder still carries the picture it was drawn from (the
    editor is the only thing that can draw the annotations again, so it is not
    derivable). Everything else of this tutorial is a leftover of an edit and
    goes; anything tagged for another tutorial is left alone.
    """
    shots = STATE.get("shots") or []
    folder = _cache_dir()
    if not folder or not os.path.isdir(folder):
        return 0
    annot = _annot_dir({})
    tag = _tutorial_tag(os.path.dirname(annot) if annot else
                        STATE.get("folder") or "")
    kept = {os.path.normcase(s.get("render") or "") for s in shots if s.get("render")}
    claimed = set()  # heads of pictures some project in this folder still owns
    if annot and os.path.isdir(annot):
        try:
            for name in os.listdir(annot):
                if name.lower().endswith(".wsedit"):
                    claimed.add("%s-%s-r" % (tag, os.path.splitext(name)[0]))
        except Exception:
            pass
    ours = set(claimed)
    ours.add(tag + "-")
    for s in shots:
        ours.add(_render_prefix(s) + "-r")
    removed = 0
    try:
        names = os.listdir(folder)
    except Exception:
        return 0
    for name in names:
        if not name.lower().endswith(IMG_EXTS):
            continue
        if os.path.normcase(name) in kept:
            continue
        if not any(name.startswith(head) for head in ours):
            continue  # another tutorial's cache
        if any(name.startswith(head) for head in claimed):
            continue  # a project in the folder still needs it
        if _remove_file(os.path.join(folder, name)):
            removed += 1
    if removed:
        _debug("pruned %d cached pictures" % removed)
    return removed


def _remembered_location():
    """(the tutorial folder last open, what the folder box last said)."""
    pointer = _pointer_file()
    if pointer and os.path.isfile(pointer):
        try:
            with open(pointer, "r", encoding="utf-8") as f:
                saved = json.load(f) or {}
            if saved.get("folder") or saved.get("folderInput"):
                return saved.get("folder") or "", saved.get("folderInput") or ""
        except Exception as e:
            _debug("read location.json failed: %r" % e)
    return "", ""


def _read_state(path, into):
    """Load a shots.json into `into`, keeping its keys."""
    try:
        with open(path, "r", encoding="utf-8") as f:
            saved = json.load(f)
        if isinstance(saved, dict):
            into.update({k: saved[k] for k in into if k in saved})
    except Exception as e:
        _debug("load %s failed: %r" % (path, e))


def _load():
    global STATE
    STATE = {"shots": [], "selected": 0, "folder": "", "folderInput": "",
             "docTitle": "", "savedAt": 0.0}
    folder, folder_input = _remembered_location()
    STATE["folder"] = folder
    STATE["folderInput"] = folder_input or folder
    path = _state_file()
    if path and os.path.isfile(path):
        _read_state(path, STATE)
    if not isinstance(STATE.get("shots"), list):
        STATE["shots"] = []
    # Nothing in `shots.json` is trusted (it travels with the folder and can be
    # copied or handed over): only plain names survive, so neither a delete nor
    # a render can be pointed somewhere else by the file itself.
    for s in STATE["shots"]:
        if not isinstance(s, dict):
            continue
        s["src"] = _plain_name(s.get("src"))
        s["doc"] = _plain_name(s.get("doc"))
        s["render"] = _plain_name(s.get("render"))
    # A step lives as long as one of its files is there (see `_alive`); anything
    # else was deleted behind our back and only clutters the list.
    before = len(STATE["shots"])
    STATE["shots"] = [s for s in STATE["shots"] if _alive(s)]
    if len(STATE["shots"]) != before:
        _debug("dropped %d shots whose files are all gone" % (before - len(STATE["shots"])))
    if not STATE.get("folderInput"):
        STATE["folderInput"] = STATE.get("folder") or ""
    idx = int(STATE.get("selected") or 0)
    if idx < 0:
        idx = 0
    if idx >= len(STATE["shots"]):
        idx = max(0, len(STATE["shots"]) - 1)
    STATE["selected"] = idx
    _prune_renders()
    _save()


def _crop_box(path, base_png):
    """A project's `crop` as (x, y, width, height), whole picture when it has none.

    The field is `[x, y, width, height]` in canvas coordinates — *not* the two
    corners, which is what it looks like. A project with `[0, 0, 0, 0]` (or no
    crop at all) means the whole picture.
    """
    size = wsedit.base_size(base_png) or (0, 0)
    doc = wsedit.read_doc(path) or {}
    box = doc.get("crop") if isinstance(doc, dict) else None
    if isinstance(box, list) and len(box) >= 4:
        try:
            x, y, w, h = (int(v) for v in box[:4])
            if w > 0 and h > 0:
                return x, y, w, h
        except (TypeError, ValueError):
            pass
    return 0, 0, size[0], size[1]


def _rebuild_render(shot):
    """Recreate the cached picture from the project's `base.png`.

    Only the picture comes back this way, without the annotations burnt in:
    Win顺's editor is the only thing that can draw those. What it *can* get
    right is the geometry — the project's `crop`, which is what the editor would
    have exported — so a rebuilt picture is the same size as the real one, and
    the step says out loud that the ink is missing until the editor is opened
    once and finished.
    """
    path = _doc_path(shot)
    if not path:
        return False
    base = wsedit.read_base(path)
    if not base:
        return False
    folder = _cache_dir()
    if not folder:
        return False
    picture, width, height = wsedit.crop_picture(base, _crop_box(path, base))
    if not picture:
        return False
    name = _render_name(shot)
    try:
        with open(os.path.join(folder, name), "wb") as f:
            f.write(picture)
    except Exception as e:
        _debug("rebuild picture failed: %r" % e)
        return False
    shot["render"] = name
    # An unannotated project *is* its base picture, so only a project with
    # items leaves the render incomplete.
    shot["renderStale"] = bool(wsedit.item_count(path))
    _debug("rebuilt %s (%dx%d)" % (name, width, height))
    return True


def _switch_to(folder):
    """Open that folder's own tutorial *as it is on disk right now*.

    Saves the list that is open now under the folder it belongs to, then reads
    `<folder>\\data\\shots.json` — order, step titles and notes all come back.
    Returns how many steps that folder already had.

    This always re-reads, even when the folder is the one already open: "import
    this folder" has to mean *what is on disk now*. Returning early instead is
    how a list whose `data` folder had just been deleted came back to life —
    the copy in memory was written straight back out.
    """
    if not folder or not os.path.isdir(folder):
        return 0
    target = os.path.join(folder, "data", "shots.json")
    old = STATE.get("folder") or ""
    same = bool(old) and os.path.normcase(old) == os.path.normcase(folder)
    if same:
        # Nothing to save: this folder's list is the file. Writing the list in
        # memory over it is how "clear the list, import again" lost the titles
        # and notes — the view was shorter than the file on purpose.
        if not os.path.isfile(target):
            # The file behind the open list is gone: the user deleted `data`,
            # and whatever is still in memory is a ghost. Start over here.
            _debug("the list of %s is gone; starting that folder over" % folder)
    else:
        _save()  # the list that is open now stays with the folder it came from
    STATE.update({"shots": [], "selected": 0, "folder": folder,
                  "folderInput": folder, "docTitle": "", "savedAt": 0.0})
    path = _state_file()
    if path and os.path.isfile(path):
        _read_state(path, STATE)
    STATE["folder"] = folder
    STATE["folderInput"] = folder
    STATE["docTitle"] = STATE.get("docTitle") or ""
    if not isinstance(STATE.get("shots"), list):
        STATE["shots"] = []
    _prune_renders()
    STATE["shots"] = [s for s in STATE["shots"] if _alive(s)]
    state_selected = int(STATE.get("selected") or 0)
    STATE["selected"] = min(max(0, state_selected), max(0, len(STATE["shots"]) - 1))
    _save()
    _debug("opened %s: %d steps" % (folder, len(STATE["shots"])))
    return len(STATE["shots"])


def _write_json(path, data):
    """Write JSON so a half-written list is never left behind.

    Windows occasionally denies a file another process is scanning for a moment
    (the save right after creating `data` hits it), so retry briefly, then fall
    back to writing in place rather than losing the edit.
    """
    folder = os.path.dirname(path)
    if folder and not os.path.isdir(folder):
        os.makedirs(folder, exist_ok=True)
    last = None
    for attempt in range(3):
        tmp = "%s.%d.tmp" % (path, os.getpid())
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            os.replace(tmp, path)
            return True
        except OSError as e:
            last = e
            try:
                os.remove(tmp)
            except Exception:
                pass
            time.sleep(0.05 * (attempt + 1))
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        _debug("write %s failed: %r (retries hit %r)" % (path, e, last))
        return False


def _save(force=False):
    """Write the list where it belongs, and remember which folder that was.

    Returns the file it wrote, "" when there was nowhere to write,
    `SAVE_KEPT` when the list on screen was empty and the steps in the file
    were deliberately left where they are (see below), or `SAVE_BUSY` when the
    file could not be read and was therefore not touched.

    An empty list does not replace steps that are still alive in the file. That
    rule exists for one reason: the window used to have a 「清空列表」 button,
    which emptied the *view* without meaning to throw the words away, and a
    save right afterwards would have deleted every title and note in
    `shots.json`. That button is gone — 「暂不用」 does what it was pretending to
    do — so an empty list can now only mean one thing: the last step was
    deleted for real. `force=True` says exactly that, and is used only there.
    Everything else (the document title, the timestamp) is always written; only
    the steps come from the file. Steps whose picture, project and render are
    all gone are dead weight and do get dropped.
    """
    path = _state_file()
    if not path:
        return ""
    shots = STATE.get("shots") or []
    kept = []
    if not shots and not force:
        listed = _listed_on_disk(path)
        if listed is None:
            # The file is there but unreadable this instant. Writing now would
            # replace every title and note in it with an empty list, and there
            # is no second copy of those words anywhere.
            _debug("cannot read %s; left it alone" % os.path.basename(path))
            return SAVE_BUSY
        kept = [s for s in listed if _alive(s)]
    # Stamped into the file as well: the plugin exits on its own once the
    # window is closed (idleExitSec), so "written at 10:32" has to survive the
    # process that wrote it.
    STATE["savedAt"] = time.time()
    payload = dict(STATE, shots=kept) if kept else STATE
    if not _write_json(path, payload):
        return ""
    LAST_SAVE["path"] = path
    LAST_SAVE["at"] = STATE["savedAt"]
    _save_location()
    if kept:
        _debug("the list on screen is empty; left the %d steps in %s alone"
               % (len(kept), os.path.basename(path)))
        return SAVE_KEPT
    return path


def _save_location():
    """Remember the open folder and what the folder box shows, on their own.

    Kept apart from the list on purpose: typing a path into the folder box must
    not drag the current tutorial into that folder before the user imports.
    """
    pointer = _pointer_file()
    if not pointer:
        return
    _write_json(pointer, {"folder": STATE.get("folder") or "",
                          "folderInput": STATE.get("folderInput") or ""})


def _step_mark(number):
    """A step number as one circled glyph, for the front of a list row.

    The number used to be written twice — "01. " in the title and again in the
    right-hand badge. One fact, one mark, and it goes where the eye lands first.
    The font has circled digits up to 50; past that a plain "(51)" still reads.
    """
    if 1 <= number <= 20:
        return _CIRCLED[number - 1]
    if 21 <= number <= 35:
        return chr(0x3250 + number - 20)      # ㉑ … ㉟
    if 36 <= number <= 50:
        return chr(0x32B0 + number - 35)      # ㊱ … ㊿
    return "(%d)" % number


def _subtitle(shot, unused):
    """The row's second line: what the step says, or its file name when it says nothing.

    The host draws this as **one elided line** (`PluginUiList.qml:272`,
    `elide: Text.ElideRight`, no wrapMode), so a long note just ends in an
    ellipsis — nothing to measure, nothing to truncate by hand. What it does
    need is the opposite: newlines folded into spaces, because a note pasted out
    of Word arrives with hard breaks that would leave odd gaps in a one-liner.

    「暂时不用」 puts its words in **front**, not behind: eliding cuts the right
    side, so a suffix would vanish exactly on the long notes where the warning
    matters most.
    """
    note = " ".join((shot.get("note") or "").split())
    where = os.path.basename(shot.get("src") or "") or shot.get("doc") or ""
    text = note or where
    if unused:
        text = "不进文档 · %s" % text
    return text[:SUB_LEN]


def _items():
    """The list rows: a numbered chip in front, or three marks for 「暂时不用」.

    The number is the step's place in the *Word document*, so a step that is
    「暂时不用」 does not get one — otherwise the list would say 1, 2, 4, 5 while
    the document said 1, 2, 3, 4 with no way to match them up. Those rows sink
    to the bottom (`_regroup`) and say it three ways at once: an eye-slash icon,
    the words 「不进文档」 in front of the second line, and a 「不用」 badge. A
    dash on its own (the first attempt) was one quiet mark too few — it did not
    read as a state, and `badgeTone: muted` only greys the digits, the chip
    behind them stays.

    The second line is the step's note (its file name while there is none), so
    the list reads like the tutorial instead of like a folder listing; the
    editor patches it on every keystroke.

    The number itself is a drawn chip (`chip.uri`), not text: a row's title
    colour is fixed by the host's list, and a `badge` only colours its words,
    so a picture is the one way to get "the number sits in its own block". If
    GDI+ is unavailable the circled digit goes back into the title, which still
    reads, only plainer.
    """
    rows = []
    number = 0
    for i, s in enumerate(STATE.get("shots") or []):
        name = s.get("title") or ("步骤 %d" % (i + 1))
        row = {"id": "shot-%d" % i}
        if _wanted(s):
            number += 1
            mark = chip.uri(number, LOOK)
            if mark:
                row["icon"] = mark
                row["title"] = name
            else:
                row["title"] = "%s %s" % (_step_mark(number), name)
            row["subtitle"] = _subtitle(s, False)
        else:
            row["title"] = name
            row["subtitle"] = _subtitle(s, True)
            row["icon"] = "ph:eye-slash"
            row["badge"] = "不用"
            row["badgeTone"] = "warn"
        rows.append(row)
    return rows


def _index_of(shot):
    """Where a step sits in the list — by identity, since two rows can look alike."""
    for i, s in enumerate(STATE.get("shots") or []):
        if s is shot:
            return i
    return -1


def _new_id():
    """An id no step in the list has yet: `<ms>-<n>`, n counting up until free.

    Two imports in the same millisecond used to be able to hand out the same id
    (each counted its own steps from 0), and `_shot_by_id` then answered with
    the first of them — which is how a queued picture could be lent, edited and
    written back onto the wrong step.
    """
    taken = {s.get("id") for s in STATE.get("shots") or [] if isinstance(s, dict)}
    stamp = int(time.time() * 1000)
    n = 0
    while "%d-%d" % (stamp, n) in taken:
        n += 1
        if n > 9999:                      # a millisecond cannot hold that many
            stamp += 1
            n = 0
    return "%d-%d" % (stamp, n)


def _shot_by_id(sid):
    for s in STATE.get("shots") or []:
        if (s.get("id") or "") == sid:
            return s
    return None


def _select_shot(shot):
    """Make the list point at this step (used after anything reorders it)."""
    i = _index_of(shot)
    STATE["selected"] = i if i >= 0 else 0
    return i


def _regroup():
    """Keep every 「暂时不用」 step at the bottom, everything else in place.

    The partition is stable, so this only ever moves the rows that were just
    switched: the participating ones keep their order, and so do the unused
    ones among themselves. `_restore` uses that to put a step back near where
    it came from.
    """
    shots = STATE.get("shots") or []
    ordered = [s for s in shots if _wanted(s)] + [s for s in shots if not _wanted(s)]
    if ordered != shots:
        shots[:] = ordered


def _in_slot(shot, want):
    """Put `shot` back at position `want` among the steps that go into the Word."""
    shots = STATE.get("shots") or []
    i = _index_of(shot)
    if i >= 0:
        shots.pop(i)
    seen, pos = 0, len(shots)
    for k, s in enumerate(shots):
        if not _wanted(s) or seen == want:
            pos = k          # either the wanted slot, or the 「不用」 block's edge
            break
        seen += 1
    shots.insert(pos, shot)


def _retire(shot):
    """Mark a step 「暂时不用」: no number, no export, and it drops to the bottom."""
    shots = STATE.get("shots") or []
    i = _index_of(shot)
    # How many steps it sat below — 「启用」 uses this to come back near there.
    shot["slot"] = sum(1 for s in shots[:max(i, 0)] if _wanted(s))
    shot["state"] = STATE_OUT
    _regroup()
    _select_shot(shot)
    _save()


def _restore(shot):
    """Put a 「暂时不用」 step back among the ones that go into the export.

    "Near where it came from", not exactly: the steps around it may have moved
    or been deleted while it was out, so the remembered slot is only a wish —
    it is clamped to where participating steps actually are.
    """
    try:
        want = max(0, int(shot.get("slot") or 0))
    except (TypeError, ValueError):
        want = 0
    shot.pop("slot", None)
    shot["state"] = "in"
    _in_slot(shot, want)
    _regroup()
    _select_shot(shot)
    _save()


def _inside(path, root):
    """Is `path` a file *inside* `root` (not the folder itself, not a sibling)?"""
    if not path or not root:
        return False
    a = os.path.normcase(os.path.abspath(path))
    b = os.path.normcase(os.path.abspath(root)).rstrip("\\/")
    return a != b and a.startswith(b + os.sep)


def _delete_paths(shot):
    """What a real delete takes with it: (label, path, safe to delete).

    The folder a delete may reach into is the one open now (`STATE["folder"]`),
    never one read out of `shots.json`: a copy of a tutorial folder must not
    delete the pictures of the folder it was copied from, and a hand-edited
    `origin` must not point the delete at some other directory.
    """
    shot = shot or {}
    folder = STATE.get("folder") or ""
    src = _src_path(shot)
    data = _annot_dir(shot)
    doc_name = _plain_name(shot.get("doc") or "")
    doc = os.path.join(data, doc_name) if (data and doc_name) else ""
    return [
        ("原图", src, _inside(src, folder)),
        ("标注工程", doc, _inside(doc, data)),
        ("预览缓存", _render_path(shot), _inside(_render_path(shot), _cache_dir())),
    ]


def _delete_shot(shot):
    """Remove a step for real: the files, the cache, and the row in shots.json.

    Only files that sit inside the folder (or that folder's `data`, or the
    plugin's own cache) are touched — a path that somehow points elsewhere is
    reported instead of deleted. Returns (deleted labels, failed labels).
    """
    shots = STATE.get("shots") or []
    i = _index_of(shot)
    if i < 0:
        return [], []
    gone, failed = [], []
    for label, path, safe in _delete_paths(shot):
        if not path:
            continue
        if not os.path.isfile(path):
            gone.append(label)
            continue
        if not safe:
            _debug("not deleting %s, it is outside its folder: %s" % (label, path))
            failed.append("%s（不在教程文件夹里，没动）" % label)
            continue
        if _remove_file(path):
            gone.append(label)
        else:
            failed.append(label)
    shots.pop(i)
    _forget_edit(shot)     # its editor may still be open; nothing to sync into
    STATE["selected"] = min(i, len(shots) - 1) if shots else 0
    _save(force=True)
    _prune_renders()
    return gone, failed


def _confirm_body(shot):
    """The delete window: name the step, list every file, say it cannot be undone."""
    rows = []
    for label, path, safe in _delete_paths(shot):
        if not path:
            continue
        rows.append({"label": label, "mono": True, "copyable": True,
                     "value": path if safe else "%s（不在教程文件夹里，不会动）" % path})
    return [{
        "type": "column", "spacing": 12, "children": [
            {"type": "banner", "tone": "error", "title": "删除后不能撤销",
             "text": "不进回收站：下面这些文件直接删掉，清单里这一条也一起去掉。"},
            {"type": "text", "variant": "body",
             "text": "要删除的是「%s」。" % (shot.get("title") or "这一步")},
            {"type": "kv", "items": rows},
            {"type": "text", "variant": "caption", "tone": "muted",
             "text": "只删这一步。同一个文件夹里别的步骤、清单里别的标题和说明都不动。"
                     "要留着下次再用，就用「暂时不用」——那个不删任何文件。"},
        ]
    }]


def _open_confirm(plugin, shot):
    """Ask before deleting. A window, not a toast: this one has to be read."""
    if not plugin.capabilities.get("hostUi"):
        plugin.notify_user("当前 Win顺 版本不支持主程序渲染插件界面，无法确认删除")
        return False
    CONFIRM["id"] = shot.get("id") or ""
    try:
        answer = plugin.open_ui(
            "删除这一步？", _confirm_body(shot), id="confirm",
            width=560, height=400, minWidth=440, minHeight=300,
            resizable=False, scrollable=True, padding=14,
            footer={"actions": [
                {"type": "button", "text": "取消", "close": True},
                {"type": "button", "id": "doDelete", "text": "删除",
                 "icon": "ph:trash", "variant": "danger"},
            ]})
    except Exception as e:
        _debug("open confirm failed: %r" % e)
        return False
    if isinstance(answer, dict) and answer.get("error"):
        problem = answer["error"]
        problem = problem.get("message") if isinstance(problem, dict) else problem
        plugin.ui_notice("确认窗口没打开：%s" % (problem or "界面规格被拒绝"), "warn")
        return False
    _debug("open_confirm answer: %r" % (answer,))
    return True


def _current():
    shots = STATE.get("shots") or []
    idx = int(STATE.get("selected") or 0)
    if not shots:
        return None, -1
    if idx < 0:
        idx = 0
    if idx >= len(shots):
        idx = len(shots) - 1
    STATE["selected"] = idx
    return shots[idx], idx


def _alive(shot):
    """A step lives as long as any of its three files is there.

    The picture the user gave us counts as life. It is the one thing everything
    else can be rebuilt from, and a cache render that is momentarily missing
    (Windows letting go of it, a pruned cache) must not read as "deleted step":
    the titles and notes live only in `shots.json`, so a step dropped here loses
    its words for good. Only a step whose picture, project *and* render are all
    gone is really gone.
    """
    if not isinstance(shot, dict):
        return False
    for path in (_src_path(shot), _render_path(shot), _doc_path(shot)):
        if path and os.path.isfile(path):
            return True
    return False


def _wanted(shot):
    """Is this step part of the tutorial (as opposed to "not for now")?"""
    return (shot or {}).get("state") != STATE_OUT


def _participating():
    """The steps that go into the Word file, in list order."""
    return [s for s in STATE.get("shots") or [] if _wanted(s)]


def _usable(shot):
    """The cached render is what the window can show (hostUi rule)."""
    if not shot:
        return False
    path = _render_path(shot)
    if not path or not os.path.isfile(path) or os.path.islink(path):
        return False
    if os.path.getsize(path) > 8 * 1024 * 1024:
        return False
    return True


# -- 标注：把图交给 Win顺 自己的编辑器 ----------------------------------------
# Win顺 0.76 的 `picture_edit` 收一条路：给一张图（+ 它的项目），用户在官方
# 标注编辑器里点「完成」，成品图和项目直接写在插件指定的位置，回调
# `pictureEdited` 通知一声。不经剪贴板、不进历史、不用按快捷键、不用轮询。
#
# 四条硬规矩（都是宿主校验的，违反了就退回来一条英文错误）：
#   1. 图、项目、成品图、成品项目，四个路径都必须在插件自己的数据目录里；
#   2. 成品图必须以 .png/.jpg/.jpeg/.bmp 结尾，且和成品项目不是同一个文件；
#   3. 成品图不指定就覆盖进来的图，成品项目不指定就覆盖进来的项目；
#   4. 截图插件（winshun.capture）得开着，否则没人接。
# 所以这里全部在 `data\edit\` 里放副本：教程文件夹里的原图和 .wsedit 一个字节
# 都不动，等编辑器交回来再写回去。


def _edit_dir(plugin):
    """Where the lent picture and the editor's answer live (inside data_dir)."""
    root = getattr(plugin, "data_dir", "") or ""
    if not root:
        return ""
    folder = os.path.join(root, "edit")
    try:
        os.makedirs(folder, exist_ok=True)
    except Exception as e:
        _debug("make edit folder failed: %r" % e)
        return ""
    return folder


def _tool_error(answer):
    """The error inside a tool's answer as text; "" when it worked."""
    if not isinstance(answer, dict):
        return "没有回音" if answer is None else str(answer)
    error = answer.get("error")
    if not error:
        return ""
    if isinstance(error, dict):
        return str(error.get("message") or error.get("code") or error)
    return str(error)


def _edit_error_text(message):
    """Win顺's English refusal, said as the thing the user can do about it."""
    text = (message or "").strip()
    lowered = text.lower()
    for needle, said in (
            ("no plugin that edits pictures is on",
             "截图插件（winshun.capture）没开，先在插件库里打开它"),
            ("too old", "截图插件太旧，更新到 1.1.66 或更新"),
            ("not ready", "截图插件还没起来，过一会儿再试一次"),
            ("no such edit", "这次编辑已经结束了，重新点一次"),
            ("must be a picture file", "图片没能放进插件的数据目录"),
            ("must be different files", "插件内部出错：成品图和工程撞在同一个文件上"),
            ("must end in", "插件内部出错：成品图的格式不对"),
            ("must be paths in", "插件内部出错：结果路径不在数据目录里"),
    ):
        if needle in lowered:
            return said
    return text or "没有说明原因的失败"


def _editing(shot):
    """The session of the edit open on this step, or "" when there is none."""
    sid = (shot or {}).get("id")
    if not sid:
        return ""
    for session, edit in EDITS.items():
        if edit.get("id") == sid:
            return session
    return ""


def _edit_button(shot):
    """What the 「在编辑器中打开」 button says, and whether it is pressable.

    The editor holds one picture; a second hand-off ends the first. Saying so on
    the button is what keeps the user from trying (a notice alone comes and goes
    before they get back from the editor). While the queue is walking the list
    the button counts instead — "补图中 3/7…" — because that is the only thing
    the user wants to know at that moment.
    """
    if QUEUE["ids"]:
        total = len(QUEUE["ids"])
        at = min(max(QUEUE["at"], 1), total)
        return "补图中 %d/%d…" % (at, total), True
    busy = bool(_editing(shot))
    return ("编辑器里改着…" if busy else "在编辑器中打开"), busy


def _mark_edit_button(plugin, shot=None):
    """Push `_edit_button` onto the button without rebuilding the window."""
    if shot is None:
        shot = _current()[0]
    text, disabled = _edit_button(shot)
    try:
        plugin.ui_patch({"editShot": {"text": text, "disabled": disabled}}, id="main")
        plugin.ui_patch({"refreshAll": {
            "text": "停止补图" if _queue_running() else "全部刷新",
            "icon": "ph:stop" if _queue_running() else "ph:arrows-clockwise",
        }}, id="main")
    except Exception as e:
        _debug("patch edit button failed: %r" % e)


def _clean_edit(edit):
    """Drop the copies we lent the editor (the host deletes only its own)."""
    for key in ("lent", "lentProject", "result", "resultProject"):
        path = (edit or {}).get(key) or ""
        if path:
            _remove_file(path)


def _forget_edit(shot):
    """This step is going away: stop treating its edit as ours.

    The editor may still be open on it, and its answer may still arrive. With
    the bookkeeping gone that answer finds no step, so it can only be logged —
    it cannot put a picture onto a step that no longer exists.
    """
    sid = (shot or {}).get("id")
    if not sid:
        return
    for session in [k for k, v in EDITS.items() if v.get("id") == sid]:
        _clean_edit(EDITS.pop(session))


def _keep_project(shot, src):
    """Write the project the editor handed back onto the step's own `.wsedit`.

    The project holds the picture *and* every annotation, so it is the only
    thing the finished picture can be rebuilt from — it goes back to the
    tutorial's `data` folder, where copying the folder still carries the work.
    """
    if not shot.get("doc"):
        shot["doc"] = _doc_name(shot)   # a step that never had one gets its own
    dst = _doc_path(shot)
    if not dst:
        return False
    return _copy_file(src, dst)


def _open_in_editor(plugin, shot, quiet=False):
    """Lend this step's picture (and its project) to Win顺's annotation editor.

    Returns True when the editor took it — the caller may then wait for
    `on_picture_edited`. `quiet` is the queue's: it is one picture of several,
    so it says nothing itself and leaves the footer to whoever is counting.
    """
    if not shot:
        plugin.ui_notice("没有选中的步骤", "warn")
        return False
    if not plugin.capabilities.get("pictureEdit"):
        plugin.ui_notice("这个 Win顺 版本不能把图交给编辑器（要 0.76 或更新）", "warn")
        return False
    if EDITS:
        plugin.ui_notice("编辑器里还开着一张，先把它「完成」或关掉", "warn")
        return False
    folder = _edit_dir(plugin)
    if not folder:
        plugin.ui_notice("插件的数据目录不可用，打不开编辑器", "error")
        return False
    # What the editor starts from: the picture the window shows, or the original
    # when the cached one has gone missing (the project, when there is one,
    # decides the canvas anyway — it carries its own base).
    source = _render_path(shot) if _usable(shot) else _src_path(shot)
    if not source or not os.path.isfile(source):
        if not quiet:
            plugin.ui_notice("成品图和原图都不在了，请重新导入或点「全部刷新」", "warn")
        return False
    stamp = "%d" % int(time.time() * 1000)
    lent = os.path.join(folder, stamp + ".png")
    # The editor gets a real PNG. A step imported from a `.jpg` would otherwise
    # be handed over as a JPEG wearing a `.png` name: the editor and the PDF
    # writer both pick their parser by extension.
    data = wsedit.png_bytes_of(source)
    if data:
        try:
            with open(lent, "wb") as f:
                f.write(data)
        except Exception as e:
            _debug("lend the picture failed: %r" % e)
            data = None
    if not data and not _copy_file(source, lent):
        if not quiet:
            plugin.ui_notice("没打开编辑器：图片复制不过去（可能正被别的程序占着）", "error")
        return False
    project = _doc_path(shot)
    lent_project = ""
    if project and os.path.isfile(project):
        lent_project = os.path.join(folder, stamp + ".wsedit")
        if not _copy_file(project, lent_project):
            _remove_file(lent)
            if not quiet:
                plugin.ui_notice("没打开编辑器：标注工程复制不过去", "error")
            return False
    result = os.path.join(folder, stamp + "-done.png")
    # Always ask for a project back, even when we lent none: the editor writes
    # base.png and the annotations into it, so a step whose .wsedit went missing
    # comes back with a real one instead of a flat picture nobody can edit again.
    result_project = os.path.join(folder, stamp + "-done.wsedit")
    answer = plugin.edit_picture(lent, lent_project or None, result, result_project)
    error = _tool_error(answer)
    if error:
        for path in (lent, lent_project, result, result_project):
            if path:
                _remove_file(path)
        _debug("picture_edit refused: %r" % (answer,))
        if not quiet:
            plugin.ui_notice("没打开编辑器：%s" % _edit_error_text(error), "warn")
        return False
    session = str((answer or {}).get("session") or "")
    if not session:
        for path in (lent, lent_project):
            if path:
                _remove_file(path)
        _debug("picture_edit said nothing about a session: %r" % (answer,))
        if not quiet:
            plugin.ui_notice("没打开编辑器：Win顺 没有回话", "warn")
        return False
    EDITS[session] = {"id": shot.get("id"), "lent": lent,
                      "lentProject": lent_project, "result": result,
                      "resultProject": result_project, "at": time.time()}
    _debug("edit %s open for %r (project %s)" % (session, shot.get("title"),
                                                 "yes" if lent_project else "no"))
    _mark_edit_button(plugin, shot)
    if not quiet:
        plugin.ui_notice("编辑器已打开：标注完点「完成」（或 Ctrl+S），图会自己回来", "ok")
        plugin.notify_user("「%s」已在标注编辑器里打开。点「完成」或 Ctrl+S 就存回来，"
                           "关掉窗口等于不改。" % (shot.get("title") or "这一步"))
    return True


def on_picture_edited(result, plugin):
    """The editor is done with a picture we lent it: take the answer in.

    Win顺 writes the finished picture where we asked (`result`) and the project
    beside it, then says so here — so there is nothing to go looking for and
    nothing to poll. The picture becomes the step's cached render under a new
    name (the window keys pictures by URL), the project goes back into the
    tutorial's `data` folder, and the window is rebuilt around the new one.
    """
    if not isinstance(result, dict):
        _debug("pictureEdited with %r" % (result,))
        return
    session = str(result.get("session") or "")
    edit = EDITS.pop(session, None)
    if edit is None:
        # An edit from before a restart: the host cleared it and said so.
        _debug("pictureEdited for an edit we do not know: %r" % (session,))
        return
    shot = _shot_by_id(edit.get("id"))
    saved = bool(result.get("saved"))
    done = False
    try:
        if not saved:
            why = str(result.get("error") or "")
            _debug("pictureEdited: not saved (%s)" % (why or "closed"))
            if shot and not QUEUE["ids"]:
                plugin.ui_notice("「%s」没改：%s" % (
                    shot.get("title") or "这一步",
                    _edit_error_text(why) if why else "编辑器关掉时没点「完成」"), "info")
            return
        picture = result.get("file") or edit.get("result") or ""
        if not picture or not os.path.isfile(picture):
            _debug("pictureEdited: saved but the picture is not there: %r" % (picture,))
            if shot:
                plugin.ui_notice("编辑器说存好了，成品图却不见了——点「全部刷新」重建", "error")
            return
        if not shot:
            _debug("pictureEdited: the step is gone, the picture is dropped")
            return
        if not _put_render(shot, picture):
            plugin.ui_notice("成品图存不进缓存：点「全部刷新」重建这张", "error")
            return
        project = result.get("project") or ""
        kept = bool(project and os.path.isfile(project) and _keep_project(shot, project))
        if not kept:
            # Not fatal: the picture is already right. But the annotations on it
            # cannot be drawn a second time, so say it instead of smiling.
            _debug("pictureEdited: no project came back for %r" % (shot.get("id"),))
        shot["editAt"] = time.time()
        _save()
        done = True
        if QUEUE["ids"]:
            # One of several: the queue's own line ("补图 3/7: …") says where we
            # are, and a second notice would only push it off the footer.
            _refresh(plugin)
        else:
            plugin.ui_notice("「%s」存回来了%s" % (
                shot.get("title") or "这一步",
                "（%d×%d，改动留在标注工程里）" % (int(result.get("width") or 0),
                                                  int(result.get("height") or 0))
                if kept else "（这张的标注工程没存住，下次只能改图不能再改标注）"), "ok")
            _refresh(plugin)
    finally:
        _clean_edit(edit)
        try:
            _mark_edit_button(plugin, shot)
        except Exception as e:
            _debug("patch edit button failed: %r" % e)
        # Not a `return` above: the queue has to hear about every answer,
        # including the ones that came back empty-handed.
        _queue_advance(plugin, done)


# -- 批量补图：让编辑器把标注重新烧进成品图 ----------------------------------
#
# Why this exists at all: a cached picture is base + annotations *as the
# official editor drew them*, and nothing else in the plugin knows how to draw
# a rectangle, an arrow or a numbered disc. So when the cache folder is cleared
# (or a render is deleted by hand) a rebuild can only give the base back — the
# picture looks unfinished and the annotations are still sitting in the project.
# Handing the step back to the editor is the only way to get them onto pixels
# again, and doing that seven times by hand is exactly the kind of chore this
# queue is for: press 「全部刷新」 once, then press 「完成」 as each one opens.

def _queue_wanted():
    """The steps whose annotations are not on their picture, in list order.

    A step with no annotations needs nothing (a plain screenshot is already
    right), and one that shows a picture nobody rebuilt needs nothing either —
    that picture has the annotations burnt in already.
    """
    wanted = []
    for shot in STATE.get("shots") or []:
        if not isinstance(shot, dict) or not shot.get("id"):
            continue
        if not wsedit.item_count(_doc_path(shot)):
            continue
        if _usable(shot) and not shot.get("renderStale"):
            continue
        wanted.append(shot["id"])
    return wanted


def _queue_running():
    """True while there are still steps lined up (or one open)."""
    return bool(QUEUE["ids"]) and not QUEUE["stop"]


def _queue_start(plugin, ids=None):
    """Line up the steps that need the editor to draw their annotations back."""
    if QUEUE["ids"] or EDITS:
        return False
    ids = _queue_wanted() if ids is None else list(ids)
    if not ids:
        return False
    QUEUE.update({"ids": ids, "at": 0, "done": 0, "skipped": 0,
                  "misses": 0, "stop": False, "busy": False})
    _debug("queue: %d step(s) to hand back to the editor" % len(ids))
    return _queue_next(plugin)


def _queue_next(plugin):
    """Hand the next waiting step to the editor; False when the queue is over."""
    if QUEUE["busy"] or not QUEUE["ids"]:
        return False
    if QUEUE["stop"]:
        # 「停止补图」 was pressed: whatever is open finishes on its own, and
        # nothing new opens behind it.
        return _queue_finish(plugin)
    if EDITS:
        # One is open. Its answer lands in on_picture_edited, which calls back
        # in here — opening a second picture would end the first with
        # `saved: false` (CaptureEditor::openOwned does `if (m_open) end()`).
        return True
    QUEUE["busy"] = True
    try:
        while QUEUE["at"] < len(QUEUE["ids"]):
            total = len(QUEUE["ids"])
            shot = _shot_by_id(QUEUE["ids"][QUEUE["at"]])
            QUEUE["at"] += 1
            if not shot:
                continue                 # removed from the list while it waited
            if not wsedit.item_count(_doc_path(shot)):
                continue                 # nothing to draw any more
            if _usable(shot) and not shot.get("renderStale"):
                continue                 # already right: fixed in the meantime
            if _open_in_editor(plugin, shot, quiet=True):
                plugin.ui_notice("补图 %d/%d：「%s」——标注完点「完成」，会自动开下一张"
                                 % (QUEUE["at"], total,
                                    shot.get("title") or "这一步"))
                return True
            # Could not be opened (its picture is gone, the host refused it):
            # the reason is in the log, and the queue moves to the next one.
            QUEUE["skipped"] += 1
        return _queue_finish(plugin)
    finally:
        QUEUE["busy"] = False


def _queue_advance(plugin, done):
    """An answer is in: count it, then open the next picture."""
    if not QUEUE["ids"]:
        return False
    if done:
        QUEUE["done"] += 1
        QUEUE["misses"] = 0
    else:
        QUEUE["skipped"] += 1
        QUEUE["misses"] += 1
        if QUEUE["misses"] >= 2:
            # Two windows in a row closed without 完成 is someone saying "not
            # now" — opening five more would be rude.
            QUEUE["stop"] = True
            _debug("queue: two in a row came back untouched, stopping")
    return _queue_next(plugin)


def _queue_finish(plugin):
    """Say how the queue went, and put the buttons back."""
    total = len(QUEUE["ids"])
    done, skipped = QUEUE["done"], QUEUE["skipped"]
    left = max(0, total - QUEUE["at"])
    stopped = bool(QUEUE["stop"]) and left > 0
    QUEUE.update({"ids": [], "at": 0, "done": 0, "skipped": 0,
                  "misses": 0, "stop": False, "busy": False})
    _debug("queue: over (%d done, %d skipped, %d left)" % (done, skipped, left))
    try:
        _mark_edit_button(plugin)
    except Exception as e:
        _debug("patch edit button failed: %r" % e)
    if stopped:
        plugin.ui_notice("补图停下了：%d 步补好了，%d 步没补，还剩 %d 步——"
                         "再点「全部刷新」接着补" % (done, skipped, left), "warn")
    elif done and not skipped:
        plugin.ui_notice("补图完成：%d 步的标注都回到图上了" % done, "ok")
    elif done:
        plugin.ui_notice("补图完成：%d 步补好了，%d 步没补（那几步的图还是底图）"
                         % (done, skipped), "warn")
    elif skipped:
        plugin.ui_notice("补图：%d 步都没补上，标注还在工程里没丢" % skipped, "warn")
    return False


def _known_sources():
    """Which pictures are already steps, to import each one once.

    Recognised by file name: the list keeps no path any more (see
    `_src_path`), so a second 「导入文件夹」 of the open folder has to compare
    names — a copy of the folder happens to have the same names, which is
    exactly what "already a step" means there.
    """
    return {os.path.normcase(os.path.basename(s.get("src") or "").replace("/", os.sep))
            for s in STATE.get("shots") or [] if s.get("src")}


def _listed_on_disk(path=""):
    """The steps written in the file behind the list, right now.

    `shots.json` is the only copy of the titles and notes — the projects hold
    pictures and annotations, nothing else — so anything that writes the list
    has to look at what is already there before shortening it.

    Three answers, and telling them apart is the point: the steps, `[]` when
    there is no file or no steps in it, and **None** when the file exists but
    cannot be read this instant (a scanner holding it, a backup agent). None
    means "no idea what is in there" — writing over it would replace the words
    with an empty list, so `_save()` refuses instead.
    """
    path = path or _state_file()
    if not path or not os.path.isfile(path):
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f) or {}
    except Exception as e:
        _debug("read %s failed: %r" % (os.path.basename(path), e))
        return None
    shots = data.get("shots") if isinstance(data, dict) else None
    return shots if isinstance(shots, list) else []


def _import_folder(folder):
    """One folder, one tutorial: every picture becomes a step with its own project.

    Importing is *incremental and repeatable*, which is how pictures get added
    later: pick the folder once, and every later click only picks up what is
    new. Pictures already in the list are recognised by their path and skipped,
    so nothing is reordered, retitled or duplicated.

    New pictures are taken in **file-time order**, not name order: the newest
    screenshot belongs at the end of the tutorial, where the next step goes.
    Sorting names put `10.png` before `9.png` and every `Screenshot_…` after
    everything else, which is exactly wrong when the last thing you did was
    take a screenshot.
    """
    if not folder or not os.path.isdir(folder):
        return 0, 0, 0, 0, "文件夹不存在"
    opened = _switch_to(folder)
    STATE["folder"] = folder
    STATE["folderInput"] = folder
    if not _cache_dir():
        return 0, 0, 0, opened, "数据目录不可用"
    added, skipped = 0, 0
    known = _known_sources()
    try:
        names = [n for n in os.listdir(folder) if n.lower().endswith(IMG_EXTS)]
    except Exception as e:
        return 0, 0, 0, opened, "读取失败: %s" % e
    # File time, oldest first (a file we cannot stat sorts first, so it is at
    # least not silently dropped).
    def _aged(name):
        try:
            return (os.path.getmtime(os.path.join(folder, name)), name)
        except OSError:
            return (0.0, name)
    names.sort(key=_aged)
    # A picture deleted from the folder takes its step with it: re-importing is
    # also how the list is brought back in line with the folder. A step used to
    # stay forever because its project or cached render still "kept it alive";
    # now any step whose original picture is not in the folder any more is
    # dropped. The `.wsedit` project in `data\` is kept on purpose: put the same
    # picture back, import again, and the step returns with its annotations.
    present = {os.path.normcase(n) for n in names}
    kept, removed_shots = [], []
    for s in STATE.get("shots") or []:
        src_name = _plain_name(s.get("src") or "")
        if src_name and os.path.normcase(src_name) in present:
            kept.append(s)
        else:
            removed_shots.append(s)
    removed = len(removed_shots)
    if removed:
        STATE["shots"] = kept
        _debug("removed %d step(s) whose picture is gone: %s" % (
            removed, "、".join((s.get("title") or s.get("src") or "?") for s in removed_shots)))
        _regroup()
        idx = int(STATE.get("selected") or 0)
        if idx >= len(kept):
            STATE["selected"] = max(0, len(kept) - 1)
        _prune_renders()
    fresh = []
    for name in names:
        src = os.path.join(folder, name)
        if not os.path.isfile(src) or not name.lower().endswith(IMG_EXTS):
            continue
        key = os.path.normcase(name)
        if key in known:
            skipped += 1
            continue
        stem = os.path.splitext(name)[0]
        shot = {
            "id": _new_id(),
            "doc": "",
            "render": "",
            "src": name,
            "title": stem,
            "note": "",
            "state": "in",
            "mtime": os.path.getmtime(src),
        }
        # The project comes first: a step with no project could not be
        # annotated, and the picture would have to be imported again. A folder
        # that already has `<root>.wsedit` keeps it, annotations and all.
        how = _ensure_project(shot)
        if not how:
            _debug("no project for %s (unsupported picture format?)" % name)
        # Which picture to show, best first: what the editor drew last time and
        # is still in the cache, then the plain picture — which drops the
        # annotations, so the step says so out loud.
        #
        # The clipboard used to be a third source, because an edit's finished
        # picture came back through it. It does not any more: the editor writes
        # it straight into the cache from `on_picture_edited`, so nothing worth
        # hunting for is left in the history.
        reused = _existing_render(shot) if how == "kept" else ""
        if reused:
            # Already in the cache: adopt the file, don't copy it again.
            shot["render"] = os.path.basename(reused)
            _debug("%s: reusing the cached picture %s" % (name, shot["render"]))
        else:
            if how == "kept" and wsedit.item_count(_doc_path(shot)):
                # A project with annotations but no picture ever drawn from it:
                # the rebuild gets the geometry right (the project's `crop`), the
                # ink cannot come back without the editor.
                if not _rebuild_render(shot):
                    continue
                _debug("%s: base picture only; the annotations are not burnt in"
                       % name)
            elif not _put_render(shot, src):
                continue
        fresh.append(shot)
        known.add(key)
        added += 1
    if fresh:
        for shot in fresh:
            STATE["shots"].append(shot)
        # New pictures belong with the steps that go into the Word, so they land
        # *before* the 「暂时不用」 block, not after it.
        first_new = fresh[0]
        _regroup()
        _select_shot(first_new)
        STATE["folder"] = folder
        STATE["folderInput"] = folder
        _save()
    elif removed:
        _save()
    return added, skipped, removed, opened, ""


def _ensure_project(shot):
    """Give the step its `.wsedit` — *adopting* the one already in the folder.

    Adopting is the important half. A folder keeps its projects, so "clear the
    list and import again" has to find them again: writing a fresh empty one
    over the name is how a re-import wiped every annotation.

    Returns "kept" (an existing project of this very picture), "created" (a
    fresh empty one) or "" when the picture cannot be read.
    """
    folder = _annot_dir(shot)
    if not folder:
        return ""
    name = (shot or {}).get("doc") or _doc_name(shot)
    target = os.path.join(folder, name)
    src = _src_path(shot)
    png = wsedit.png_bytes_of(src) if src and os.path.isfile(src) else b""
    if os.path.isfile(target):
        base = wsedit.read_base(target)
        if not png or base == png:
            # Same picture (or nothing to compare against): the annotations in
            # there are this step's, keep them.
            shot["doc"] = name
            _debug("kept %s (%d annotations)" % (name, wsedit.item_count(target)))
            return "kept"
        if base is None:
            # Unreadable this moment (a scanner holding the file, a half-written
            # copy). "Cannot read" must not be mistaken for "another picture":
            # that branch renames a good project aside and writes an empty one,
            # which would quietly drop every annotation. Leave it alone.
            shot["doc"] = name
            _debug("%s cannot be read right now; left it as it is" % name)
            return "kept"
        # Same name, different picture: the old annotations belong to a picture
        # that is gone. Keep them aside rather than quietly destroy them.
        backup = "%s.replaced-%d.wsedit" % (os.path.splitext(name)[0],
                                            int(time.time()))
        try:
            os.replace(target, os.path.join(folder, backup))
            _debug("%s now holds another picture; old project kept as %s"
                   % (name, backup))
        except Exception as e:
            _debug("could not set the old project aside: %r" % e)
    if not png:
        return ""
    size = wsedit.base_size(png)
    if not size:
        return ""
    if not wsedit.write_project(target, png, size[0], size[1]):
        return ""
    shot["doc"] = name
    _debug("wrote %s (%dx%d, no annotations yet)" % (name, size[0], size[1]))
    return "created"


def _existing_render(shot):
    """A rendered picture of this step that is already in the cache folder.

    After a list is cleared the projects stay, and so does what the editor last
    drew from them — so this is the first place to look before re-rendering
    from the base picture (which loses the annotations).
    """
    folder = _cache_dir()
    if not folder or not os.path.isdir(folder):
        return ""
    head = _render_prefix(shot) + "-r"
    try:
        names = [n for n in os.listdir(folder)
                 if n.startswith(head) and n.lower().endswith(IMG_EXTS)]
    except Exception:
        return ""
    if not names:
        return ""
    # The name ends in milliseconds, so the lexically largest is the newest.
    return os.path.join(folder, max(names))


def _history_from_db(limit):
    """Recent clipboard pictures read straight from Win顺's database.

    `clipboard_history` needs the manifest's clipboard:read, which only takes
    effect after Win顺 re-reads the manifest. The history is a plain SQLite
    file the plugin may read as the user, so this keeps working either way.
    """
    import sqlite3

    db = os.path.join(_clip_root(), "clipboard.db")
    if not os.path.isfile(db):
        return []
    try:
        conn = sqlite3.connect("file:%s?mode=ro" % db, uri=True, timeout=2)
    except Exception as e:
        _debug("open clipboard.db failed: %r" % e)
        return []
    try:
        rows = conn.execute(
            "select id, created, used, width, height, source from clips "
            "where kind = 4 order by id desc limit ?", (limit,)).fetchall()
    except Exception as e:
        _debug("read clips failed: %r" % e)
        return []
    finally:
        conn.close()
    out = []
    for cid, created, used, width, height, source in rows:
        out.append({
            "id": int(cid or 0),
            "created": float(created or 0) / 1000.0,
            "used": float(used or 0) / 1000.0,
            "width": width, "height": height, "source": source,
        })
    return out


def _clip_image_file(clip_id):
    """Where Win顺 keeps the pixels of a clipboard picture, or ""."""
    if not clip_id:
        return ""
    root = _clip_root()
    for ext in IMG_EXTS:
        guess = os.path.join(root, "images", "%d%s" % (clip_id, ext))
        if os.path.isfile(guess):
            return guess
    return ""


def _grab_clipboard_picture(plugin):
    """Take the newest clipboard picture in as a step of this tutorial.

    Called only by the 「粘贴剪贴板图片」 button (before 0.3.3 there was also a
    global hotkey; the button does the same job without claiming a key). Since
    every call comes from a button press, the answer always goes into the window
    as a notice — there is no "no window open" case to handle.

    Two things are deliberate here.

    The picture is **copied into the tutorial folder** first, and only then
    imported. Letting it live in the clipboard store instead would tie the
    tutorial to Win顺's own cache: copied to another machine, or with the
    clipboard cleared, the step's picture would simply be missing. Once it is
    a file beside the others, it is an ordinary step — same project, same
    annotations, same export — and it survives the plugin not running.

    The name is built from the clock, because "the newest screenshot" has no
    meaningful name of its own, and a fixed name would overwrite yesterday's.
    """
    def say(text, kind="warn"):
        plugin.ui_notice(text, kind)

    folder = STATE.get("folder") or ""
    if not folder or not os.path.isdir(folder):
        say("先选一个教程文件夹，粘贴进来的图才有地方放")
        return
    entries = _history_images(8)
    if not entries:
        say("剪贴板里没有图片")
        return
    newest = entries[0]
    if int(newest["id"]) == int(GRAB["id"]):
        say("这张已经收过了：再截一张，或者选别的图复制")
        return
    src = _clip_image_file(newest["id"])
    if not src:
        say("找不到这张图的文件（剪贴板记录被清理过？）")
        return
    stamp = datetime.fromtimestamp(newest["created"] or time.time())
    base = os.path.join(folder, "截图-%s" % stamp.strftime("%m%d-%H%M%S"))
    target, n = base + ".png", 2
    while os.path.exists(target):
        target, n = "%s-%d.png" % (base, n), n + 1
    if not _copy_file(src, target):
        say("复制截图到教程文件夹失败")
        return
    added, skipped, _removed, opened, err = _import_folder(folder)
    if not added:
        say("加入失败：%s" % (err or "没有新图片"))
        return
    GRAB["id"] = int(newest["id"])
    shot, _i = _current()
    say("已加入「%s」，现在是第 %d 步"
        % ((shot or {}).get("title") or os.path.basename(target),
           sum(1 for s in STATE.get("shots") or [] if _wanted(s))), "ok")
    try:
        _refresh(plugin, full=True)
    except Exception as e:
        _debug("refresh after paste failed: %r" % e)


def _history_images(limit):
    """Recent clipboard pictures, newest first, with epoch-second timestamps."""
    try:
        answer = PLUGIN.tool("clipboard_history", kind="image", limit=limit)
    except Exception as e:
        _debug("clipboard_history failed: %r" % e)
        answer = None
    if isinstance(answer, dict) and not answer.get("error"):
        out = []
        for entry in answer.get("items") or []:
            try:
                cid = int(entry.get("id") or 0)
            except Exception:
                continue
            out.append({
                "id": cid,
                "created": _clip_time(entry, "copied"),
                "used": _clip_time(entry, "used"),
                "width": entry.get("width"), "height": entry.get("height"),
                "source": entry.get("source") or "",
            })
        return out
    if isinstance(answer, dict):
        _debug("clipboard_history refused: %r" % (answer.get("error"),))
    return _history_from_db(limit)


def _clip_time(entry, key):
    """An ISO 8601 field of a clipboard_history entry as epoch seconds."""
    raw = entry.get(key) or ""
    try:
        return datetime.fromisoformat(raw).timestamp()
    except Exception:
        return 0.0


def _root_stem(path):
    """A picture's own name, without the `-edited-<ms>` tails edits pile up.

    Each edit has to land on a new file name (the host's QML image caches by
    URL), but taking the name from the current file made those tails stack up:
    `shot-edited-1-edited-2-edited-3.png`. Always re-derive from the root.
    """
    stem = os.path.splitext(os.path.basename(path or ""))[0]
    return re.sub(r"(?:-edited-\d+)+$", "", stem) or stem



# One whole-list refresh at a time; `busy` also tells the window not to ask twice.
REFRESH = {"busy": False}


def _refresh_all():
    """Rebuild every step's picture that has gone missing.

    One job is left, and it is per-picture work: when the cached picture is
    gone (`_usable` false — its file deleted, the cache folder cleared) the
    step is rebuilt from its own project, which still holds the base picture.
    A step that already shows a picture is left alone: re-deriving it would
    only churn file names (the host's QML caches by URL, so every render lands
    on a fresh name).

    Edits no longer need pulling back: the annotation editor hands its result
    straight to `on_picture_edited`, so there is nothing waiting in the
    clipboard to go looking for.
    Returns (rebuilt, unbuilt, inkless) — `inkless` counts the rebuilt ones
    whose project still holds annotations, which a rebuild cannot draw.
    """
    shots = [s for s in (STATE.get("shots") or []) if isinstance(s, dict)]
    if not shots:
        return 0, 0, 0
    rebuilt = unbuilt = inkless = 0
    for shot in shots:
        if _usable(shot):
            continue
        try:
            if _rebuild_render(shot):
                rebuilt += 1
                if shot.get("renderStale"):
                    inkless += 1
            else:
                unbuilt += 1        # no project to rebuild from
        except Exception as e:
            unbuilt += 1
            _debug("refresh all: rebuild failed for %r: %r" % (shot.get("id"), e))
    if rebuilt:
        _save()
        try:
            _prune_renders()
        except Exception as e:
            _debug("refresh all: prune failed: %r" % e)
    return rebuilt, unbuilt, inkless


def _refresh_all_note(rebuilt, unbuilt, inkless, total):
    """The one line the footer shows after a whole-list refresh.

    Never empty: a refresh that changed nothing should still say so, otherwise
    the button looks broken ("我点了，什么都没发生").
    """
    bits = []
    if rebuilt:
        bits.append("重建了 %d 步的成品图" % rebuilt)
    if inkless:
        bits.append("%d 步的成品图只剩底图（标注还在工程里），正一张张交给编辑器重画"
                    % inkless)
    if unbuilt:
        bits.append("%d 步没有可用的标注工程" % unbuilt)
    if not bits:
        return "全部 %d 步都是最新的" % total
    text = "全部刷新：" + "；".join(bits)
    if not unbuilt:
        text += "（共 %d 步）" % total
    return text


def _refresh_all_async(plugin, quiet=False):
    """Run `_refresh_all` off the protocol thread, then show the window again.

    Two callers, both of them waiting on work that scales with the number of
    steps: the 「全部刷新」 button, and the end of an import (the pictures just
    dropped in are new steps whose renders may be missing). Doing it inline would
    hold the click for as long as the folder is large — one project read per step
    — so it goes on its own thread. Only one runs at a time: `busy` keeps a
    second click from starting a second pass over the same list.

    `quiet` keeps the "正在刷新" line away (used right after an import, whose own
    notice says more); the result is still reported.
    """
    if REFRESH["busy"]:
        _debug("refresh all: one is still running, not starting another")
        return False
    REFRESH["busy"] = True
    if not quiet:
        plugin.ui_notice("正在刷新 %d 步…" % len(STATE.get("shots") or []))
    threading.Thread(target=_refresh_all_job, args=(plugin, quiet),
                     name="refresh-all", daemon=True).start()
    return True


def _refresh_all_job(plugin, quiet=False):
    """The other half of `_refresh_all_async`: the work, then the window.

    `REFRESH["busy"]` stays up until the very end, queue included: a press of
    「全部刷新」 is not over when the pictures are rebuilt — the first one still
    has to be handed to the editor, and a second press there would line up a
    queue on top of a queue.
    """
    total = len(STATE.get("shots") or [])
    try:
        try:
            rebuilt, unbuilt, inkless = _refresh_all()
        except Exception as e:
            _debug("refresh all failed: %r" % e)
            plugin.ui_notice("全部刷新失败：%s" % e, "error")
            return
        try:
            # No `values`: the user may be typing a note while this runs, and the
            # boxes already show the current step (the import refreshed them).
            _refresh(plugin, full=True, push_values=False)
        except Exception as e:
            _debug("refresh all: repaint failed: %r" % e)
        note = _refresh_all_note(rebuilt, unbuilt, inkless, total)
        changed = rebuilt or unbuilt
        if quiet and not changed:
            # Right after an import: its own notice says the folder was taken in,
            # and "全部都是最新的" would only push that line off the screen.
            _debug("refresh all: %d steps, nothing to report (import notice stands)" % total)
            return
        tone = "warn" if inkless else ("ok" if rebuilt else ("warn" if unbuilt else "info"))
        plugin.ui_notice(note, tone)
        _debug("refresh all: %d rebuilt (%d inkless), %d unbuilt of %d"
               % (rebuilt, inkless, unbuilt, total))
        # The rebuild could only put the base back where a project holds
        # annotations, and no one else but the editor can draw those. Pressing
        # 「全部刷新」 is the user asking for exactly that, so line them up now —
        # from this thread is fine (winshun.py queues a tool call from any
        # thread), and only up front: an import's quiet pass must not start
        # opening windows.
        #
        # Not `if inkless`: a step rebuilt by an earlier pass is `_usable` now,
        # so a second press rebuilds nothing and `inkless` is 0 — yet its
        # picture is still the bare base. `_queue_start` asks the whole list.
        if not quiet:
            try:
                _queue_start(plugin)
            except Exception as e:
                _debug("refresh all: could not start the queue: %r" % e)
    finally:
        REFRESH["busy"] = False


def _body():
    """The window: a folder and its steps on the left, the open step on the right.

    Two panes and *no* whole-window scrolling (`scrollable=False` in
    `_open_window`), so the list and the panes fill the window and resizing
    means something. The first cut of this window was a column of fixed heights
    (570 / 540 / 380) inside a scroll area: whatever the window size, it looked
    like a small form floating in a big page, and three paragraphs of grey text
    sat under the buttons competing with them. The explanations now live in
    「用法」(`_help_body`), a separate window, and what stays here is one line
    that changes what you do next.

    The picture is the one thing that grows. Both panes `fill`, and inside the
    right one only the preview does — so a taller window buys a bigger picture
    instead of a blank strip under the buttons, and a shorter one takes the
    pixels back from the picture, never from the controls.
    """
    shot, idx = _current()
    if _usable(shot):
        preview = {"type": "image", "id": "preview", "source": _render_path(shot),
                   "fit": "contain", "height": PREVIEW_H, "radius": 8, "fill": True}
    elif shot:
        # The project still holds the picture, so this is rebuildable rather
        # than lost: say which button does it.
        rebuilt = bool(_doc_path(shot)) and os.path.isfile(_doc_path(shot))
        preview = {"type": "empty", "icon": "ph:image-broken", "height": PREVIEW_H,
                   "fill": True,
                   "title": "成品图不在缓存里",
                   "text": ("点「全部刷新」从标注工程重建（只有底图，标注要去编辑器里再存一次）"
                            if rebuilt else "这一步没有标注工程，请重新导入这个文件夹")}
    else:
        preview = {"type": "empty", "icon": "ph:images", "height": PREVIEW_H, "fill": True,
                   "title": "还没有步骤",
                   "text": "在左边选一个装着截图的文件夹，再点「导入文件夹」"}
    return [{
        "type": "split",
        "ratio": 0.36,
        "minFirst": 260,
        "minSecond": 420,
        "fill": True,
        "first": {"type": "column", "fill": True, "spacing": 10, "children": [
            {"type": "row", "align": "center", "spacing": 8, "children": [
                {"type": "text", "variant": "caption", "tone": "muted", "text": "文件标题"},
                {"type": "input", "id": "docTitle", "fill": True, "clearable": True,
                 "placeholder": "给这个教程起个名字（导出时用）",
                 "value": STATE.get("docTitle") or "", "live": True},
            ]},
            {"type": "folder", "id": "srcFolder", "fill": True, "label": "",
             "placeholder": "选一个装着截图的文件夹（选完自动导入）",
             "value": STATE.get("folderInput") or STATE.get("folder", "")},
            {"type": "list", "id": "shotList", "fill": True, "searchable": True,
             "searchPlaceholder": "按标题筛选步骤…",
             "items": _items(), "selected": "shot-%d" % idx if idx >= 0 else "",
             "emptyText": "还没有步骤：选一个装着截图的文件夹，图片会自动变成步骤"},
            {"type": "row", "children": [
                {"type": "text", "id": "listInfo", "variant": "caption", "tone": "muted",
                 "text": _list_info()},
                {"type": "spacer"},
                # Picking the folder imports it now; this is only for the
                # second time — new pictures dropped into the same folder, or
                # the same folder picked again.
                {"type": "button", "id": "reimportFolder", "text": "重新导入",
                 "icon": "ph:arrows-clockwise", "variant": "subtle"},
                {"type": "text", "id": "saveInfo", "variant": "caption", "tone": "faint",
                 "text": _save_info(), "align": "right"},
            ]},
            {"type": "row", "children": [
                {"type": "button", "id": "moveUp", "text": "上移", "icon": "ph:arrow-up"},
                {"type": "button", "id": "moveDown", "text": "下移", "icon": "ph:arrow-down"},
                {"type": "button", "id": "toggleWanted",
                 "text": "启用" if (shot and not _wanted(shot)) else "暂时不用",
                 "icon": "ph:eye" if (shot and not _wanted(shot)) else "ph:eye-slash",
                 "variant": "subtle"},
                {"type": "button", "id": "removeShot", "text": "删除",
                 "icon": "ph:trash", "variant": "subtle"},
            ]},
            {"type": "button", "id": "pasteShot", "text": "粘贴剪贴板图片", "fill": True,
             "icon": "ph:clipboard-text"},
        ]},
        "second": {"type": "column", "fill": True, "spacing": 10, "children": [
            preview,
            {"type": "card", "title": "这一步", "spacing": 8, "padding": 12, "children": [
                {"type": "input", "id": "shotTitle", "label": "步骤标题", "live": True,
                 "clearable": True, "value": (shot or {}).get("title", "")},
                {"type": "textarea", "id": "shotNote", "label": "说明文字（写进 Word）",
                 "live": True, "minLines": 3, "maxLines": 5,
                 "value": (shot or {}).get("note", "")},
            ]},
            {"type": "row", "children": [
                # The editor holds one picture at a time, so the button says so
                # instead of letting a second hand-off end the first (`_editing`),
                # and counts while the queue walks the list (`_edit_button`).
                {"type": "button", "id": "editShot",
                 "text": _edit_button(shot)[0],
                 "icon": "ph:pencil-simple", "variant": "primary",
                 "disabled": _edit_button(shot)[1]},
                # 全部刷新 is also the way to start, and to stop, the queue of
                # pictures waiting to be handed back to the editor.
                {"type": "button", "id": "refreshAll",
                 "text": "停止补图" if _queue_running() else "全部刷新",
                 "icon": "ph:stop" if _queue_running() else "ph:arrows-clockwise"},
            ]},
        ]},
    }]


def _help_body():
    """What 「用法」 shows: the words that used to crowd the working window."""
    return [{
        "type": "column", "spacing": 12, "children": [
            {"type": "section", "title": "三步走", "children": [
                {"type": "text", "variant": "body", "text":
                    "1. 左栏最上面填「文件标题」（就是 Word 文档的标题），下面选截图文件夹 →"
                    "「导入文件夹」：这个文件夹就是一个教程，"
                    "每张图慢慢成了一步。文件夹是空的也能先选上，以后往里放图，"
                    "再点一次「导入文件夹」只会把新图接在末尾（按文件时间排，不按名字）。\n"
                    "2. 选中一步，在右边填标题和说明。顺序用列表底下的「上移 / 下移」。"
                    "列表每行的第二行就是这一步的说明（只显示一行，长了会省略，"
                    "改说明时列表跟着变）；还没写说明的步骤显示文件名。"
                    "这次不想用的点「暂时不用」：它自动沉到列表最后、没有序号、"
                    "标着「不用」、不进导出的文档（Word 和 PDF 都不进），"
                    "随时点「启用」放回它原来那几个步骤附近。"
                    "「删除」是真删除：会弹一个确认窗口，列清楚要删哪些文件。\n"
                    "3. 点页脚的「导出 Word」或「导出 PDF」，文档就放在这个文件夹里并自动打开。"
                    "两种格式的内容一样，每一步排成「标题 → 说明 → 图片」：标题 18 号，说明 14 号直排。"},
            ]},
            {"type": "section", "title": "刚截的图怎么进来", "children": [
                {"type": "text", "variant": "body", "text":
                    "复制一张图（截图工具、Win+Shift+S 都行），然后点左下角的"
                    "「粘贴剪贴板图片」：剪贴板里最新那张图被复制进当前教程文件夹，"
                    "当成新的一步接在末尾，列表当场就更新。\n"
                    "图是**先落进文件夹**再入清单的，所以它和手工放进去的图完全一样："
                    "跟着教程一起备份、换台机器也在、重新导入认得回来。"},
                {"type": "text", "variant": "caption", "tone": "muted", "text":
                    "同一张图连按两次不会重复收。这个插件是常驻的（关掉窗口也还在跑），"
                    "因为编辑器把图交回来的时候，得有人还在那儿接。"},
            ]},
            {"type": "section", "title": "标注：借 Win顺 自己的编辑器", "children": [
                {"type": "text", "variant": "body", "text":
                    "选中一步，点「在编辑器中打开」：Win顺 自带的标注编辑器直接起来，"
                    "打开的是这一步的原图，上一次的箭头、方框、文字都在原来的位置。"
                    "画完点编辑器里的「完成」（Enter 或 Ctrl+S 也行），图和标注就存回来了——"
                    "不用按键、不用管剪贴板、也不用再点别的。关掉窗口等于这一次不改。\n"
                    "一次只能开一张：还开着一张的时候，这个按钮会说「编辑器里改着…」。"
                    "要改另一步，先把手上这张「完成」或关掉。"},
                {"type": "text", "variant": "caption", "tone": "muted", "text":
                    "这条链路要 Win顺 0.76 或更新，还要截图插件（winshun.capture）开着——"
                    "标注编辑器是它的。"},
                {"type": "text", "variant": "body", "text":
                    "成品图（带标注的那张，Word 和 PDF 用的就是它）是派生物，"
                    "存在插件的缓存里；真正的家是标注工程，"
                    "所以「全部刷新」能从工程把成品图重新画一张出来——"
                    "代价是：只有工程里还留着的东西才画得回来。"},
                {"type": "text", "variant": "caption", "tone": "muted", "text":
                    "「全部刷新」不看当前选中的是哪一步：成品图缺了的从标注工程重建，其余的一个都不动。"
                    "导入文件夹之后它也会自己在后台跑一遍，不用你点。"},
            ]},
            {"type": "section", "title": "文件都在哪", "children": [
                {"type": "kv", "items": [
                    {"label": "每一步的标注工程", "value": "<截图文件夹>\\data\\<图片名>.wsedit",
                     "mono": True, "copyable": True},
                    {"label": "清单（标题、说明、顺序）", "value": "<截图文件夹>\\data\\shots.json",
                     "mono": True, "copyable": True},
                    {"label": "成品图（可重建）", "value": "插件数据目录\\cache\\", "mono": True},
                ]},
                {"type": "text", "variant": "caption", "tone": "muted", "text":
                    "一个步骤只有一个 .wsedit，图片和标注都在这一个 ZIP 里，改多少次都不会攒出多份；"
                    "成品图是派生物，删了能重建。清单是标题和说明唯一的家——"
                    "所以「暂时不用」只改清单里的一个标记（文字都在、文件一个不动），"
                    "而「删除」会先问你，再把清单这一条、原图、标注工程和预览缓存一起删掉。"},
            ]},
            {"type": "section", "title": "几个说明", "children": [
                {"type": "text", "variant": "caption", "tone": "muted", "text":
                    "· 同一个文件名换了另一张图时，旧标注不会被偷偷删掉，会改名成 "
                    "<图片名>.replaced-<毫秒>.wsedit 留在原处。\n"
                    "· 导入按原图路径去重：同一个文件夹重复导入不会重复；"
                    "把图片改名或复制一份再导入会当成新步骤。\n"
                    "· 图片在 Word 里按正文宽度（A4、1 英寸页边距）等比缩放，竖长图再压到一页高度内。"},
            ]},
        ]
    }]


def _open_help(plugin):
    """The 「用法」 window: everything that explains, nothing that works."""
    if not plugin.capabilities.get("hostUi"):
        plugin.notify_user("当前 Win顺 版本不支持主程序渲染插件界面")
        return
    try:
        answer = plugin.open_ui("截图步骤管理 · 用法", _help_body(), id="help",
                                width=660, height=580, minWidth=480, minHeight=360,
                                scrollable=True, padding=14,
                                footer={"actions": [{"type": "button", "text": "关闭", "close": True}]})
        _debug("open_help answer: %r" % (answer,))
    except Exception as e:
        _debug("open help failed: %r" % e)


def _footer():
    return {"actions": [
        {"type": "button", "id": "help", "text": "用法", "icon": "ph:question", "variant": "subtle"},
        {"type": "button", "id": "saveNow", "text": "保存", "icon": "ph:floppy-disk"},
        {"type": "button", "id": "exportWord", "text": "导出 Word", "icon": "ph:file-text",
         "variant": "primary"},
        {"type": "button", "id": "exportPdf", "text": "导出 PDF", "icon": "ph:file-pdf"},
        {"type": "button", "id": "closeWindow", "text": "关闭", "close": True},
    ]}


def _list_info():
    """The count under the list: how many steps go into the document."""
    shots = STATE.get("shots") or []
    used = sum(1 for s in shots if _wanted(s))
    out = len(shots) - used
    if not shots:
        return "还没有步骤"
    if out:
        return "共 %d 步，进文档 %d 步（%d 步「不用」在最后）" % (len(shots), used, out)
    return "共 %d 步" % len(shots)


def _save_info():
    """Where the list is written, shown under the shot list."""
    path = _state_file()
    if not path:
        return "清单暂存不可用"
    folder = os.path.basename(os.path.dirname(os.path.dirname(path))) or ""
    tail = os.path.join(os.path.basename(os.path.dirname(path)), os.path.basename(path))
    where = ("%s\\%s" % (folder, tail)) if folder else tail
    when = LAST_SAVE.get("at") or STATE.get("savedAt") or 0
    if when:
        return "清单存在 %s（%s 写入）" % (where, datetime.fromtimestamp(when).strftime("%H:%M:%S"))
    return "清单存在 %s" % where


def _open_window(plugin):
    _debug("open_window: hostUi=%r capabilities=%r" % (plugin.capabilities.get("hostUi"), plugin.capabilities))
    try:
        answer = plugin.open_ui(
            "截图步骤管理",
            _body(),
            id="main",
            # No whole-window scrolling: the two panes fill the window and each
            # scrolls itself, which is what makes the list grow when the window
            # does (the host lays out `fill` nodes only in this mode). 780 rather
            # than 700 because the right pane also holds the step card and two
            # rows of buttons: anything shorter and the picture fights them for
            # the same pixels.
            width=1040, height=780, minWidth=880, minHeight=640,
            resizable=True, scrollable=False, padding=14, rememberSize=True,
            footer=_footer(),
        )
        _debug("open_ui answer: %r" % (answer,))
        if isinstance(answer, dict) and answer.get("error"):
            # The host validates every node against its allowlist; a rejected
            # spec otherwise shows up as "nothing happened".
            problem = answer["error"]
            problem = problem.get("message") if isinstance(problem, dict) else problem
            plugin.notify_user("窗口没打开：%s" % (problem or "界面规格被拒绝"))
            return
        _boxes_belong_to(_current()[0])
        # The rows just went out inside _body(): record them as what the host's
        # list holds, or the first select after opening would think the list
        # changed and patch it (resetting the host's currentIndex to row 0).
        ITEMS_CACHE["items"] = _items()
    except Exception as e:
        _debug("open_ui exception: %r" % e)
        plugin.notify_user("打开窗口失败: %s" % e)


def _boxes_belong_to(shot):
    """Record which step the three text controls are now showing."""
    BOXES.update(shot=shot, title=(shot or {}).get("title", ""),
                 note=(shot or {}).get("note", ""),
                 doc=STATE.get("docTitle") or "")


def _refresh(plugin, full=False, push_values=True):
    """Re-render the window, then make the text boxes show the current step.

    The boxes are part of the state the host echoes back with *every* event, so
    leaving them showing a previous step is not merely cosmetic: the next click
    would take that text and stamp it on whatever step is selected now. After an
    import that is how a brand-new screenshot came back carrying the old
    tutorial's title. Always push the values, full rebuild or not.

    `push_values=False` is for a refresh that came from outside a click — the
    edit watcher pulling in a result while the user is typing their notes. The
    step's words did not change there, and pushing them back would overwrite
    half-typed text.
    """
    shot, idx = _current()
    items = _items()
    selected = "shot-%d" % idx if idx >= 0 else ""
    if full:
        plugin.update_ui(id="main", body=_body(), footer=_footer())
        ITEMS_CACHE["items"] = items
    else:
        patch = {
            "listInfo": {"text": _list_info()},
            "saveInfo": {"text": _save_info()},
        }
        if items != ITEMS_CACHE.get("items"):
            # Rows changed (import / delete / move / retire): only then is the
            # list patched. A plain step switch leaves the rows as they were —
            # the highlight follows controller.values["shotList"], which the
            # host's list click already updated, so its model is left alone.
            # Patching it anyway made the host replace the model and reset its
            # currentIndex to the first row.
            patch["shotList"] = {"items": items, "selected": selected}
            ITEMS_CACHE["items"] = items
        if _usable(shot):
            patch["preview"] = {"source": _render_path(shot)}
        plugin.ui_patch(patch, id="main")
    if not push_values:
        _boxes_belong_to(shot)
        return
    plugin.update_ui(id="main", values={
        "shotTitle": (shot or {}).get("title", ""),
        "shotNote": (shot or {}).get("note", ""),
        "docTitle": STATE.get("docTitle") or "",
    })
    _boxes_belong_to(shot)



def _decode_with_gdiplus(src):
    """Decode a picture into premultiplied BGRA with Windows' own GDI+.

    No third-party library: gdiplus.dll ships with Windows, and locking onto a
    Format32bppPARGB surface hands back exactly what the host's
    QImage::Format_ARGB32_Premultiplied holds (BGRA, little-endian). Returns
    (width, height, row bytes, pixels top-down).
    """
    import ctypes
    from ctypes import wintypes

    class StartupInput(ctypes.Structure):
        _fields_ = [("version", ctypes.c_uint32),
                    ("callback", ctypes.c_void_p),
                    ("suppressBackgroundThread", wintypes.BOOL),
                    ("suppressExternalCodecs", wintypes.BOOL)]

    class BitmapData(ctypes.Structure):
        _fields_ = [("width", ctypes.c_uint32), ("height", ctypes.c_uint32),
                    ("stride", ctypes.c_int), ("format", ctypes.c_int),
                    ("scan0", ctypes.c_void_p), ("reserved", ctypes.c_void_p)]

    pargb = 0x000E200B  # PixelFormat32bppPARGB
    gdiplus = ctypes.WinDLL("gdiplus")
    token = ctypes.c_void_p()
    startup = StartupInput(1, None, False, False)
    if gdiplus.GdiplusStartup(ctypes.byref(token), ctypes.byref(startup), None) != 0:
        raise OSError("GdiplusStartup failed")
    image = ctypes.c_void_p()
    bitmap = ctypes.c_void_p()
    data = BitmapData()
    locked = False
    try:
        if gdiplus.GdipLoadImageFromFile(ctypes.c_wchar_p(src), ctypes.byref(image)) != 0:
            raise OSError("GdipLoadImageFromFile failed")
        boxed_w, boxed_h = ctypes.c_uint32(), ctypes.c_uint32()
        gdiplus.GdipGetImageWidth(image, ctypes.byref(boxed_w))
        gdiplus.GdipGetImageHeight(image, ctypes.byref(boxed_h))
        width, height = boxed_w.value, boxed_h.value
        if not width or not height:
            raise OSError("picture has no size")
        if gdiplus.GdipCreateBitmapFromScan0(width, height, 0, pargb, None,
                                             ctypes.byref(bitmap)) != 0:
            raise OSError("GdipCreateBitmapFromScan0 failed")
        graphics = ctypes.c_void_p()
        if gdiplus.GdipGetImageGraphicsContext(bitmap, ctypes.byref(graphics)) != 0:
            raise OSError("GdipGetImageGraphicsContext failed")
        gdiplus.GdipSetCompositingMode(graphics, 1)  # SourceCopy: no blending
        if gdiplus.GdipDrawImageRectI(graphics, image, 0, 0, width, height) != 0:
            raise OSError("GdipDrawImageRectI failed")
        gdiplus.GdipDeleteGraphics(graphics)
        area = (ctypes.c_int * 4)(0, 0, width, height)
        if gdiplus.GdipBitmapLockBits(bitmap, area, 1, pargb, ctypes.byref(data)) != 0:
            raise OSError("GdipBitmapLockBits failed")
        locked = True
        step = abs(data.stride)
        raw = ctypes.string_at(data.scan0, step * height)
        if data.stride < 0:  # bottom-up
            raw = b"".join(raw[y * step:(y + 1) * step] for y in range(height - 1, -1, -1))
        row = width * 4
        pixels = b"".join(raw[y * step:y * step + row] for y in range(height))
        return width, height, row, pixels
    finally:
        if locked:
            gdiplus.GdipBitmapUnlockBits(bitmap, ctypes.byref(data))
        if bitmap:
            gdiplus.GdipDisposeImage(bitmap)
        if image:
            gdiplus.GdipDisposeImage(image)
        gdiplus.GdiplusShutdown(token)


def _decode_with_pillow(src):
    """The same decode through Pillow, for a Windows where GDI+ refused."""
    from PIL import Image

    with Image.open(src) as opened:
        opened.load()
        rgba = opened.convert("RGBA")
    # "RGBa" 是 Pillow 的预乘模式，正好对上 QImage 的 Premultiplied。
    pre = rgba.convert("RGBa")
    r, g, b, a = pre.split()
    # ARGB32 在小端机上的内存顺序是 B, G, R, A。
    pixels = Image.merge("RGBA", (b, g, r, a)).tobytes()
    width, height = rgba.size
    return width, height, width * 4, pixels


def _import_notice(added, skipped, opened, err, removed=0):
    """What the footer says after an import: how many, how many repeats, and how
    many steps were dropped because their picture is no longer in the folder."""
    if added:
        text = "已导入 %d 张" % added
        if opened:
            text = "已打开该文件夹的教程（%d 步），新导入 %d 张" % (opened, added)
        if skipped:
            text += "，跳过 %d 张已导入的" % skipped
    elif skipped:
        if opened:
            text = "已打开该文件夹的教程（%d 步），%d 张图片都已经在列表里了" % (
                opened, skipped)
        else:
            text = "%d 张图片都已经在列表里了" % skipped
    elif opened:
        text = "已打开该文件夹的教程（%d 步），没有新图片" % opened
    else:
        # No pictures, no tutorial: this is not a failure, it is the normal way
        # to *start* an empty folder. Say what to do next instead of leaving the
        # user to guess whether the click worked.
        if err:
            return err
        return ("这个文件夹现在是当前教程（还没有图片）：把截图放进 %s，"
                "再点一次「导入文件夹」，新图会按时间顺序接在末尾" % (os.path.basename(STATE.get("folder") or "") or "它"))
    if removed:
        text += "；清掉了 %d 个图片已被删除的步骤" % removed
    stale = sum(1 for s in STATE.get("shots") or [] if s.get("renderStale"))
    if stale:
        text += ("；%d 步只显示了底图——在那个文件夹里它们本来就有标注，"
                 "选中后点「在编辑器中打开」再点「完成」，标注就烧进成品图了" % stale)
    out = sum(1 for s in STATE.get("shots") or [] if not _wanted(s))
    if out:
        text += "；%d 步标着「暂时不用」，不会导出" % out
    return text


def on_query(q, plugin):
    _debug("query: cmd=%s trigger=%s text=%s" % (q.command, q.trigger, q.text))
    return [winshun.item("open", "截图步骤管理", "打开截图步骤管理窗口")]


def _reload_if_stale():
    """Reload when the list in memory no longer matches the file behind it.

    Two cases: nothing loaded yet, and — the one that bit — a list still in
    memory whose `data\\shots.json` has been deleted while the plugin kept
    running. Showing those steps is showing ghosts, and the next save would
    write them back out.
    """
    path = _state_file()
    if not STATE.get("shots"):
        _load()
    elif path and not os.path.isfile(path):
        _debug("the list behind the window is gone; reloading from scratch")
        _load()


def on_action(a, plugin):
    global PLUGIN
    PLUGIN = plugin
    _reload_if_stale()
    _open_window(plugin)
    return [winshun.hide()]


def on_show_settings(plugin):
    """Not reachable since 0.3.3 — `plugin.json` has no `settingsWindow` any more
    (`Host::requestSettings()` answers "插件没有设置窗口"). Kept because opening
    the main window is the sane answer if a manifest ever asks for it again."""
    global PLUGIN
    PLUGIN = plugin
    _reload_if_stale()
    _open_window(plugin)


def on_initialized(plugin):
    global PLUGIN
    PLUGIN = plugin
    _debug("initialized: dataDir=%s capabilities=%r" % (plugin.data_dir, plugin.capabilities))
    _take_look(plugin)
    _load()
    _debug("loaded %d shots" % len(STATE.get("shots") or []))
    # 历史读取：工具要 clipboard:read，被拒就走数据库兜底。
    _debug("clipboard history probe: %r" % (_history_images(3),))


def _take_look(plugin):
    """Remember the host's colours so the step chips match the theme."""
    native = (getattr(plugin, "appearance", None) or {}).get("nativeLook") or {}
    if native:
        LOOK.clear()
        LOOK.update(native)
    return LOOK


def on_appearance(appearance, plugin):
    """The user changed theme, style or accent: the chips are drawn again.

    Each row carries its own PNG, so a repaint is the only way the numbers take
    the new colour — `chip.uri()` drops its cache by itself, the window needs
    to be re-rendered for the new strings to be used.
    """
    before = chip.theme_key(LOOK)
    _take_look(plugin)
    if chip.theme_key(LOOK) == before:
        return
    _debug("appearance changed; redrawing the step chips")
    try:
        if PLUGIN is not None:
            _refresh(PLUGIN, full=True, push_values=False)
    except Exception as e:
        _debug("chip redraw failed: %r" % e)


def on_settings(values, plugin):
    """No settings survive in 0.3.3 — the hotkey went, everything else is fixed.

    Kept as a hook so an older manifest still talking to this build does not
    blow up; it only logs.
    """
    global PLUGIN
    PLUGIN = plugin
    if values:
        _debug("settings: %r" % (sorted(values.keys()),))


def on_shutdown(plugin):
    # An edit still open is the host's to end: it clears the session and says
    # `saved: false`, which lands in on_picture_edited before the process goes.
    # The queue goes with it — nothing is left waiting, so nothing is left open.
    QUEUE.update({"ids": [], "at": 0, "done": 0, "skipped": 0,
                  "misses": 0, "stop": False, "busy": False})
    _save()


def _apply_edits(values, shot=None):
    """Put what the boxes say onto the step those boxes are actually showing.

    The host sends every control's current value with *every* event, so the text
    the user typed is available even when its own `change` has not arrived yet —
    which is exactly what happens when they click another row: `select`
    overtakes the 120 ms debounce that emits `change`.

    What that snapshot is *not* is "the user just typed this". It is whatever
    the control held, and after an import, a switch or a delete it still holds
    the step that is gone. So the text only counts when the boxes are known to
    belong to the step we are about to write (BOXES, kept by _refresh) — that
    is the difference between "edits land on the right step" and "a fresh
    import inherits the previous tutorial's titles".
    """
    if not values:
        return
    target = shot if shot is not None else _current()[0]
    if target is not None and target is BOXES.get("shot"):
        if values.get("shotTitle") is not None:
            target["title"] = str(values["shotTitle"])
        if values.get("shotNote") is not None:
            target["note"] = str(values["shotNote"])
    if values.get("docTitle") is not None and BOXES.get("doc") is not None:
        STATE["docTitle"] = str(values["docTitle"])


def _export_rows(shots):
    """What the writers get: one dict per step, plus what went wrong.

    A step whose picture is missing still gets its heading and note — losing the
    words because a cache file vanished would be worse than a document with a
    gap in it.
    """
    rows, missing, stale = [], 0, 0
    for s in shots:
        path = _render_path(s)
        if not path or not os.path.isfile(path):
            missing += 1
            path = ""
        elif s.get("renderStale"):
            stale += 1
        rows.append({"title": s.get("title"), "note": s.get("note"), "file": path})
    return rows, missing, stale


def _replace_atomically(out_path, build):
    """Run `build(tmp_path)` and move the result onto `out_path`.

    Writing straight at `out_path` is what used to bite: `zipfile.ZipFile(path,
    "w")` truncates the file the moment it opens it, so exporting while Word had
    the .docx open left a 0-byte file *and* a Word window still showing the
    previous export — which reads exactly like "the step I marked 「暂时不用」
    is still in the document". Building beside it and renaming means the old
    file stays whole until the new one is complete, and a locked target fails
    with PermissionError instead of destroying it.

    The rename itself retries: a just-written file is briefly held by Defender
    or a backup agent (the same reason `_copy_file`/`_remove_file` retry), and
    losing an export to that would look like a bug too.
    """
    folder = os.path.dirname(out_path) or "."
    tmp = os.path.join(folder, "%s.%d.tmp" % (os.path.basename(out_path), os.getpid()))
    try:
        build(tmp)
        for attempt in range(6):
            try:
                os.replace(tmp, out_path)
                return out_path
            except PermissionError:
                if attempt == 5:
                    raise
                time.sleep(0.1 * (attempt + 1))
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    return out_path


def _export_name(title, ext, folder):
    """A file name for the export: the document title, made safe.

    Never over an earlier export: the user may have opened that .docx and worded
    it their own way, and a second 「导出」 must not throw that away. Exporting
    the same title again lands as `标题 (2).docx`, and the footer says which
    file it went to.
    """
    base = "".join("_" if c in '\\/:*?"<>|' else c for c in (title or ""))
    base = base.strip(" .") or "截图教程"
    name = base + ext
    if not folder:
        return name
    n = 2
    while os.path.exists(os.path.join(folder, name)):
        name = "%s (%d)%s" % (base, n, ext)
        n += 1
    return name


def _export(plugin, pdf=False):
    """Write the tutorial out as .docx or .pdf — same steps, same colours."""
    shots = _participating()
    if not shots:
        skipped_out = len(STATE.get("shots") or [])
        plugin.ui_notice(
            "没有可导出的截图" + ("（%d 步都标着「暂时不用」）" % skipped_out
                             if skipped_out else ""), "warn")
        return
    rows, missing, stale = _export_rows(shots)
    # The document title is what the export is called and what it is titled, so
    # an empty one is said out loud instead of writing 「截图教程」 behind the
    # user's back: 「未命名.docx」 is a file nobody can find again.
    title = (STATE.get("docTitle") or "").strip()
    if not title:
        plugin.ui_notice("先在左上角填「文件标题」——导出的文档名和文档标题都用它", "warn")
        return
    out_dir = STATE.get("folder") or plugin.data_dir
    name = _export_name(title, ".pdf" if pdf else ".docx", out_dir)
    out_path = os.path.join(out_dir or ".", name)

    def build(tmp):
        if pdf:
            import pdf_writer                       # lazy: see the note below
            pdf_writer.write_pdf(tmp, title, rows)
        else:
            write_docx(tmp, title, rows)

    try:
        _replace_atomically(out_path, build)
    except PermissionError:
        plugin.ui_notice(
            "导出失败：%s 正被别的程序打开（Word / PDF 阅读器？），先关掉它再点一次" % name,
            "error")
        return
    except ImportError as e:
        # vendor/fpdf missing or broken must not take the whole plugin down,
        # so pdf_writer is imported here rather than at the top of the file.
        _debug("pdf export unavailable: %r" % e)
        plugin.ui_notice("PDF 导出不可用：%s" % e, "error")
        return
    except Exception as e:
        _debug("export failed: %r" % e)
        plugin.ui_notice("导出失败: %s" % e, "error")
        return

    total = len(rows)
    note = ""
    left_out = len(STATE.get("shots") or []) - total
    if left_out > 0:
        note += "；另有 %d 步标着「暂时不用」，没有导出" % left_out
    if missing or stale:
        bits = []
        if missing:
            bits.append("%d 张缺成品图" % missing)
        if stale:
            bits.append("%d 张只有底图（标注没烧进去）" % stale)
        note += ("；" + "、".join(bits)
                 + "——选中那一步点「在编辑器中打开」再点「完成」，再导出一次就全了")
    plugin.notify_user("已导出 %d 步: %s%s" % (total, out_path, note))
    try:
        plugin.tool("open_item", path=out_path)
    except Exception as e:
        _debug("open_item failed: %r" % e)


def _stale_folder_writeback(plugin, folder):
    """Is this `srcFolder` change the old box writing back its previous text?

    Picking a folder (or typing one and pressing Enter) makes the plugin rebuild
    the window: the list has to reload and the box has to show the folder just
    picked. While the old tree is torn down, its folder box emits `editingFinished`
    with the text it was showing *before* — the host sends that as a normal
    `change`, tens of milliseconds after the real one, carrying the previous
    folder. Taken as a pick it imports that folder again and puts the window
    right back where it started.

    It is recognisable: it arrives inside a short window after the import, its
    value is exactly the folder that was open before, and the state is still on
    the folder just imported. When it is that, put the controller's value back
    to the folder that was imported (so the new box shows it too) and import
    nothing. A real second pick cannot happen that fast — the folder dialog has
    to be opened again.
    """
    last = FOLDER_IMPORTED
    if (last["at"] and time.monotonic() - last["at"] < 2.0
            and folder == last["prev"] and folder != last["value"]
            and (STATE.get("folderInput") or "") == last["value"]):
        _debug("srcFolder: ignoring stale write-back %r, keeping %r"
               % (folder, last["value"]))
        plugin.update_ui(id="main", values={"srcFolder": last["value"]})
        return True
    return False


def on_ui_event(ev, plugin):
    global PLUGIN
    PLUGIN = plugin
    _debug("ui/event: type=%s id=%s" % (ev.get("type"), ev.get("id")))
    typ = ev.get("type") or ""
    cid = ev.get("id") or ""
    values = ev.get("values") or {}

    if cid == "srcFolder" and values.get("srcFolder") is not None:
        # Picking the folder *is* the import: the picker hands over a path (or
        # the user types one and presses Enter), and the pictures become steps
        # right away — there is no 「导入文件夹」 button any more. An empty box
        # (the clear button) only forgets the folder; it imports nothing.
        folder = values["srcFolder"] or ""
        if _stale_folder_writeback(plugin, folder):
            return
        prev = STATE.get("folderInput") or ""
        _debug("srcFolder change: %r (was %r)" % (folder, prev))
        STATE["folderInput"] = folder
        _save_location()
        if folder and os.path.isdir(folder):
            added, skipped, removed, opened, err = _import_folder(folder)
            FOLDER_IMPORTED.update(value=folder, prev=prev, at=time.monotonic())
            _refresh(plugin, full=True)
            plugin.ui_notice(_import_notice(added, skipped, opened, err, removed),
                             "ok" if (added or removed) else "warn")
            # A freshly imported folder often already has annotated projects in
            # it: pull their pictures back in the background, without making the
            # user wait for the import to finish twice.
            if added:
                _refresh_all_async(plugin, quiet=True)
        return

    if ev.get("windowId") == "confirm":
        # The only thing that window can do is answer the question.
        if typ == "click" and cid == "doDelete":
            shot = _shot_by_id(CONFIRM.get("id") or "")
            CONFIRM["id"] = ""
            plugin.close_ui(id="confirm")
            if not shot:
                plugin.ui_notice("这一步已经不在列表里了，没有删任何东西", "warn")
                _refresh(plugin, full=True)
                return
            gone, failed = _delete_shot(shot)
            _refresh(plugin, full=True)
            what = "、".join(gone)
            text = "已删除「%s」：" % (shot.get("title") or "")
            text += ("%s都删了，清单里也去掉了这一条" % what) if what \
                else "清单里的一行去掉了"
            if failed:
                text += "。这些没删成（可能还被别的程序占着）：%s，可以稍后手动删" \
                        % "、".join(failed)
            plugin.ui_notice(text, "warn" if failed else "ok")
        return

    if typ == "change" and cid == "docTitle" and "docTitle" in values:
        STATE["docTitle"] = values["docTitle"]
        _save()

    if typ == "select" and cid == "shotList":
        # 1) the text in the boxes belongs to the step that is still selected
        _apply_edits(values)
        before = _current()[0] or {}
        # 2) only now move the selection
        item = ev.get("item") or {}
        iid = item.get("id", "")
        if iid.startswith("shot-"):
            try:
                STATE["selected"] = int(iid[5:])
                _save()
            except ValueError:
                pass
        # 3) a `change` still in flight carries the *previous* step's text;
        #    it must not land on the step the user just opened.
        LATE.update(until=time.time() + 0.6,
                    title=before.get("title"), note=before.get("note"))
        # A whole-window rebuild, not _refresh(plugin): ANY ui_patch bumps the
        # host's patchSeq, which re-evaluates PluginUiList.allItems into a fresh
        # JS array, reassigns the ListView model and resets its currentIndex to
        # row 0 — even a patch that only touches preview or listInfo. A rebuilt
        # tree's list syncs its selection from controller.values["shotList"] in
        # Component.onCompleted, so it opens on the step just clicked.
        _refresh(plugin, full=True)
        return

    if typ == "click":
        # Whatever is still sitting in the boxes belongs to the current step;
        # take it before any button moves, removes or exports it.
        _apply_edits(values)
        if cid == "reimportFolder":
            folder = values.get("srcFolder") or STATE.get("folderInput") or STATE.get("folder", "")
            added, skipped, removed, opened, err = _import_folder(folder)
            _refresh(plugin, full=True)
            plugin.ui_notice(_import_notice(added, skipped, opened, err, removed),
                             "ok" if (added or removed) else "warn")
            # A freshly imported folder often already has annotated projects in
            # it: pull their pictures back in the background, without making the
            # user wait for the import to finish twice.
            if added:
                _refresh_all_async(plugin, quiet=True)
            return
        if cid == "pasteShot":
            # The newest clipboard picture becomes the last step. It lands in
            # the tutorial folder first, so it is an ordinary step from then on.
            try:
                _grab_clipboard_picture(plugin)
            except Exception as e:
                _debug("paste failed: %r" % e)
                plugin.ui_notice("粘贴失败：%s" % e, "warn")
            return
        if cid in ("moveUp", "moveDown"):
            shots = STATE.get("shots") or []
            i = int(STATE.get("selected") or 0)
            j = i - 1 if cid == "moveUp" else i + 1
            # Only within its own group: 「暂时不用」 rows live at the bottom, so
            # letting one swap with a participating step would put it back up
            # there and undo the split.
            if 0 <= i < len(shots) and 0 <= j < len(shots) \
                    and _wanted(shots[i]) == _wanted(shots[j]):
                shots[i], shots[j] = shots[j], shots[i]
                STATE["selected"] = j
                _save()
                _refresh(plugin)
            return
        if cid == "toggleWanted":
            shot, i = _current()
            if not shot:
                plugin.ui_notice("没有选中的步骤", "warn")
                return
            if _wanted(shot):
                slot = sum(1 for s in (STATE.get("shots") or [])[:max(i, 0)] if _wanted(s))
                _retire(shot)
                _refresh(plugin)
                plugin.ui_notice(
                    "「%s」暂时不进导出文档（Word 和 PDF）：它沉到列表最后（没有序号、标着「不用」），"
                    "标注和文字都留着，随时点「启用」放回来" % (shot.get("title") or ""), "ok")
                _debug("retired %r at slot %d" % (shot.get("title"), slot))
            else:
                _restore(shot)
                _refresh(plugin)
                plugin.ui_notice("「%s」回到教程里了，排在它原来那几个步骤附近"
                                 % (shot.get("title") or ""), "ok")
            return
        if cid == "removeShot":
            shot, i = _current()
            if not shot:
                plugin.ui_notice("没有选中的步骤", "warn")
                return
            # Ask first, and say exactly which files go. The delete itself runs
            # from the confirm window, which re-finds the step by id — the list
            # may have changed while the question was on screen.
            _open_confirm(plugin, shot)
            return
        if cid == "editShot":
            shot, i = _current()
            _open_in_editor(plugin, shot)
            return
        if cid == "help":
            _open_help(plugin)
            return
        if cid == "saveNow":
            # Live edits already save themselves, and _apply_edits() above has
            # already taken whatever was still sitting in the boxes. This only
            # has to write, and to say out loud where it went.
            path = _save()
            _refresh(plugin)
            if path == SAVE_KEPT:
                plugin.ui_notice(
                    "列表是空的，没有写盘：data\\shots.json 里原有的步骤和说明都还在，"
                    "重新导入文件夹就能拿回来", "warn")
            elif path == SAVE_BUSY:
                plugin.ui_notice(
                    "没写盘：data\\shots.json 这一刻打不开（可能被杀毒软件或备份占着），"
                    "里面的步骤和说明原样还在，过一会儿再点「保存」", "warn")
            elif path:
                plugin.ui_notice("已保存：%d 步 → %s" % (len(STATE.get("shots") or []), path), "ok")
            else:
                plugin.ui_notice("保存失败：清单位置不可用，请先选截图文件夹", "error")
            return
        if cid in ("exportWord", "exportPdf"):
            _export(plugin, pdf=(cid == "exportPdf"))
            return
        if cid == "refreshAll":
            # Every step, not just the selected one: finished pictures missing
            # from the cache get rebuilt. Off the protocol thread — 20 steps
            # means 20 projects.
            if _queue_running():
                # Mid-queue, the same button is the way out: the picture open
                # right now is left alone (nothing can close it from here), the
                # queue simply stops after it.
                QUEUE["stop"] = True
                _mark_edit_button(plugin)
                plugin.ui_notice("这张「完成」之后就不往下开了", "info")
                return
            if not (STATE.get("shots") or []):
                plugin.ui_notice("列表是空的，先导入一个文件夹", "warn")
                return
            if not _refresh_all_async(plugin):
                plugin.ui_notice("正在刷新，等这一遍跑完", "info")
            return

    if typ == "change":
        shot, i = _current()
        if not shot:
            return
        if cid in ("shotTitle", "shotNote"):
            # Ignore a delayed event that still carries the text of the step the
            # user just switched away from — _apply_edits already saved it there.
            if time.time() < LATE["until"]:
                key = "title" if cid == "shotTitle" else "note"
                if values.get(cid) == LATE.get(key):
                    _debug("dropped a change belonging to the previous step: %s" % cid)
                    return
            LATE["until"] = 0.0
        _apply_edits(values, shot)
        _save()
        # 打字期间不再 patch shotList：宿主每换一次 items（JS 数组换了引用）
        # 就把 ListView 的 model 重设一遍，currentIndex 被归零；它的
        # syncCurrentIndex 跑在那之前，而 controller.values 没变也不会再触发
        # onSelectedIdChanged，所以哪怕补了 selected 也不会纠回来。列表的标题和
        # 说明副标题改为在切步骤 / 点按钮 / 重开窗口时随 _refresh 一起更新。


winshun.serve(
    on_query,
    on_action=on_action,
    name="step",
    on_initialized=on_initialized,
    on_settings=on_settings,
    on_appearance=on_appearance,
    on_show_settings=on_show_settings,
    on_ui_event=on_ui_event,
    on_picture_edited=on_picture_edited,
    on_shutdown=on_shutdown,
)
