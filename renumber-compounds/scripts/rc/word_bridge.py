"""Word automation for the two things only Word and ChemDraw can do.

1. Edit the captions of ChemDraw drawings embedded in a DOCX, so that ChemDraw itself rewrites
   the stored drawing and both preview pictures (see references/word-chemdraw-notes.md).
2. Open a DOCX the way an author would, notice any repair or warning dialog, export a PDF.

Rules kept here:
- Word is always a new, private, invisible instance (DispatchEx). The author's Word is never touched.
- Only documents opened here are closed; only the instance started here is quit.
- A ChemDraw server that appears while an embedded object is activated is hidden, and quit after
  Word has quit, but only when it holds nothing except the objects activated here.
  A ChemDraw process that was already running is never hidden, quit or killed.
- The clipboard is not used.
"""
from __future__ import annotations

import threading
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Dict, List, Optional, Sequence

from .chemdraw_bridge import chemdraw_pids

WD_FORMAT_DOCX = 12
WD_EXPORT_PDF = 17
OLE_SHAPE_TYPES = (1, 2)          # wdInlineShapeEmbeddedOLEObject, wdInlineShapeLinkedOLEObject
DIALOG_CLASSES = ("#32770", "NUIDialog")   # NUIDialog: Word's own message boxes


class WordUnavailable(RuntimeError):
    """Word could not be started or driven. The message says why."""


class EmbeddedEditError(RuntimeError):
    """An embedded drawing was not what the plan expected. Nothing was saved."""


def _win32():
    try:
        import pythoncom
        import pywintypes
        import win32com.client
        import win32con
        import win32gui
        import win32process
    except ImportError as exc:
        raise WordUnavailable("pywin32 is not installed, so Word cannot be driven: %s" % exc)
    return pythoncom, pywintypes, win32com.client, win32con, win32gui, win32process


def cap_text(cap) -> str:
    """Text of a live ChemDraw caption. ChemDraw returns UTF-8 bytes read as cp1252."""
    raw = str(cap.Text)
    try:
        return raw.encode("cp1252").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return raw


class _Session:
    def __init__(self, word, pid):
        self.word = word
        self.pid = pid
        self.dialogs: List[str] = []        # text of every dialog Word or our ChemDraw server showed
        self.watch_pids = {pid}
        self.servers = []                    # ChemDraw Application objects this session hid
        self.server_pids = set()
        self.baseline_chemdraw = chemdraw_pids()
        self.version = ""
        self.build = ""


@contextmanager
def word_session():
    """A private, invisible Word. Dialogs it shows are closed and recorded in session.dialogs."""
    pythoncom, pywintypes, client, win32con, win32gui, win32process = _win32()
    pythoncom.CoInitialize()
    word = None
    stopped = threading.Event()
    thread = None
    session = None
    try:
        try:
            word = client.DispatchEx("Word.Application")
        except Exception as exc:
            raise WordUnavailable("Word could not be started: %s" % exc)
        word.Visible = False
        word.DisplayAlerts = -1              # wdAlertsAll: a repair prompt must be observable
        blank = word.Documents.Add(Visible=False)
        try:
            pid = win32process.GetWindowThreadProcessId(blank.Windows.Item(1).Hwnd)[1]
        finally:
            blank.Close(0)
        session = _Session(word, pid)
        try:
            session.version, session.build = str(word.Version), str(word.Build)
        except Exception:
            pass
        seen = set()

        def observe(hwnd, _):
            try:
                if (win32process.GetWindowThreadProcessId(hwnd)[1] not in session.watch_pids
                        or not win32gui.IsWindowVisible(hwnd)):
                    return True
                cls = win32gui.GetClassName(hwnd)
                if not (cls in DIALOG_CLASSES or cls.startswith("bosa_sdm_")):
                    return True
                if hwnd not in seen:
                    seen.add(hwnd)
                    labels = [win32gui.GetWindowText(hwnd)]

                    def label(child, __):
                        if win32gui.GetClassName(child) == "Static":
                            labels.append(win32gui.GetWindowText(child))
                        return True
                    try:
                        win32gui.EnumChildWindows(hwnd, label, None)
                    except pywintypes.error:
                        pass
                    session.dialogs.append(" ".join(x for x in labels if x) or cls)
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            except pywintypes.error:
                pass                          # the window went away while we looked at it
            return True

        def watch():
            while not stopped.wait(0.15):
                try:
                    win32gui.EnumWindows(observe, None)
                except pywintypes.error:
                    pass

        thread = threading.Thread(target=watch, daemon=True)
        thread.start()
        yield session
    finally:
        stopped.set()
        if thread is not None:
            thread.join()
        if word is not None:
            try:
                word.Quit(0)
            except Exception:
                pass
        word = None
        if session is not None:
            session.word = None
            _quit_servers(session)
        pythoncom.CoUninitialize()


def _quit_servers(session) -> None:
    """Quit ChemDraw servers this session hid. Call only after Word has quit."""
    while session.servers:
        app = session.servers.pop()
        try:
            app.Quit()
        except Exception:
            pass
    deadline = time.monotonic() + 15
    while time.monotonic() < deadline and (chemdraw_pids() & session.server_pids):
        time.sleep(0.25)
    session.leftover_chemdraw = sorted(chemdraw_pids() & session.server_pids)


@contextmanager
def _document(session, path, read_only):
    doc = session.word.Documents.Open(FileName=str(Path(path).resolve()), ConfirmConversions=False,
                                      ReadOnly=read_only, AddToRecentFiles=False, Visible=False,
                                      OpenAndRepair=False, NoEncodingDialog=True)
    try:
        yield doc
    finally:
        try:
            doc.Close(0)
        except Exception:
            pass


def _ole_shapes(doc) -> list:
    """Inline OLE objects of the main text, in document order: the same order as the inline
    w:object elements of word/document.xml that are not inside a text box."""
    shapes = doc.InlineShapes
    return [shapes.Item(i) for i in range(1, shapes.Count + 1) if int(shapes.Item(i).Type) in OLE_SHAPE_TYPES]


def _activate(session, shape, activated_count):
    """Activate an embedded ChemDraw object and return its live document. Hides a server we caused."""
    _, _, _, _, _, win32process = _win32()
    prog = str(shape.OLEFormat.ProgID or "")
    if not prog.lower().startswith("chemdraw"):
        raise EmbeddedEditError("object is %r, not a ChemDraw drawing" % prog)
    ole = shape.OLEFormat
    ole.Activate()
    live = ole.Object
    app = live.Application
    try:
        hwnd = int(app.MainWindow or 0)
        pid = win32process.GetWindowThreadProcessId(hwnd)[1] if hwnd else None
    except Exception:
        pid = None
    if pid is not None and pid not in session.baseline_chemdraw:
        # A server that appeared for this activation. Treat it as ours only while it holds
        # nothing but the objects activated in this session.
        try:
            foreign = int(app.Documents.Count) > activated_count + 1
        except Exception:
            foreign = True
        if not foreign:
            session.watch_pids.add(pid)
            session.server_pids.add(pid)
            try:
                app.Visible = False
            except Exception:
                pass
            if not any(a is app for a in session.servers):
                session.servers.append(app)
    return live


def _captions(live) -> list:
    caps = live.Captions
    return [caps.Item(i) for i in range(1, caps.Count + 1)]


def _styles(cap) -> list:
    styles = cap.Styles
    return [(int(styles.Item(i).StartChar), int(styles.Item(i).Face)) for i in range(1, styles.Count + 1)]


def _edit_caption(cap, text: str, edits: Sequence[dict]) -> dict:
    """Apply edits [{start, end, new}] (positions in the original text) to one live caption."""
    edits = sorted(edits, key=lambda e: e["start"])
    for a, b in zip(edits, edits[1:]):
        if a["end"] > b["start"]:
            raise EmbeddedEditError("overlapping edits in caption %r" % text)
    styles = _styles(cap)
    for pos, _ in styles:
        for e in edits:
            if e["start"] < pos < e["end"]:
                raise EmbeddedEditError("the label %r in caption %r changes formatting part way through"
                                        % (text[e["start"]:e["end"]], text))
    new_text, wanted = text, []
    for e in reversed(edits):
        new_text = new_text[:e["start"]] + e["new"] + new_text[e["end"]:]
    for pos, face in styles:
        shift = sum(len(e["new"]) - (e["end"] - e["start"]) for e in edits if e["end"] <= pos)
        wanted.append((pos + shift, face))
    cap.Text = new_text
    # Setting Text leaves the style boundaries where they were. Move the ones that grow from the
    # end backwards, then the ones that shrink from the start forwards, so they never cross.
    for j in reversed(range(len(styles))):
        if wanted[j][0] > styles[j][0]:
            cap.Styles.Item(j + 1).StartChar = wanted[j][0]
    for j in range(len(styles)):
        if wanted[j][0] < styles[j][0]:
            cap.Styles.Item(j + 1).StartChar = wanted[j][0]
    after_text, after_styles = cap_text(cap), _styles(cap)
    if after_text != new_text:
        raise EmbeddedEditError("caption reads %r after the edit, expected %r" % (after_text, new_text))
    if after_styles != wanted:
        raise EmbeddedEditError("formatting boundaries of %r are %r after the edit, expected %r"
                                % (new_text, after_styles, wanted))
    return {"before": text, "after": new_text, "styles_before": styles, "styles_after": after_styles}


def edit_embedded(source: Path, target: Path, objects: Dict[int, dict]) -> dict:
    """Edit captions of embedded ChemDraw drawings in `source` and save the result as `target`.

    objects: {ordinal: {"captions": [every caption text the scan read in this object],
                        "edits": [{"caption": full original caption text, "start", "end", "new"}]}}
    `ordinal` is the 1-based position among the inline OLE objects of the main text.
    Every object is checked against "captions" before anything is changed; a mismatch raises
    EmbeddedEditError and nothing is saved. `source` is never written.
    """
    source, target = Path(source), Path(target)
    if source.resolve() == target.resolve():
        raise EmbeddedEditError("source and target are the same file")
    report = {"objects": {}, "dialogs": [], "leftover_chemdraw": []}
    with word_session() as session:
        report["word"] = {"version": session.version, "build": session.build}
        with _document(session, source, False) as doc:
            shapes = _ole_shapes(doc)
            done = 0
            for ordinal in sorted(objects):
                spec = objects[ordinal]
                if not 1 <= ordinal <= len(shapes):
                    raise EmbeddedEditError("the document has %d inline OLE objects, the plan names object %d"
                                            % (len(shapes), ordinal))
                live = _activate(session, shapes[ordinal - 1], done)
                done += 1
                caps = _captions(live)
                texts = [cap_text(c) for c in caps]
                if sorted(texts) != sorted(spec["captions"]):
                    raise EmbeddedEditError("object %d holds captions %r, the scan read %r"
                                            % (ordinal, sorted(texts), sorted(spec["captions"])))
                by_caption: Dict[str, list] = {}
                for e in spec["edits"]:
                    by_caption.setdefault(e["caption"], []).append(e)
                results = []
                for caption, edits in by_caption.items():
                    hits = [c for c, t in zip(caps, texts) if t == caption]
                    if not hits:
                        raise EmbeddedEditError("object %d has no caption %r" % (ordinal, caption))
                    for cap in hits:          # identical captions get identical edits
                        results.append(_edit_caption(cap, caption, edits))
                report["objects"][ordinal] = results
            if session.dialogs:
                raise EmbeddedEditError("Word or ChemDraw showed a message: %s" % "; ".join(session.dialogs))
            doc.SaveAs2(FileName=str(target.resolve()), FileFormat=WD_FORMAT_DOCX, AddToRecentFiles=False)
        report["dialogs"] = list(session.dialogs)
    report["leftover_chemdraw"] = getattr(session, "leftover_chemdraw", [])
    return report


def proof(docx: Path, pdf: Optional[Path] = None, read_objects: Sequence[int] = ()) -> dict:
    """Open `docx` read-only in a private Word. Report dialogs, counts and Word's build.

    pdf: export a PDF proof there. read_objects: ordinals of inline OLE objects to activate and
    read back (captions as ChemDraw holds them), which is what a double-click would open.
    Nothing is saved.
    """
    out = {"file": str(docx), "opened": False, "dialogs": [], "pdf": None, "objects": {}, "leftover_chemdraw": []}
    with word_session() as session:
        out["word"] = {"version": session.version, "build": session.build}
        try:
            with _document(session, docx, True) as doc:
                out["opened"] = True
                out["paragraphs"] = int(doc.Paragraphs.Count)
                shapes = _ole_shapes(doc)
                out["inline_ole_objects"] = len(shapes)
                if pdf is not None:
                    doc.ExportAsFixedFormat(OutputFileName=str(Path(pdf).resolve()), ExportFormat=WD_EXPORT_PDF,
                                            OpenAfterExport=False)
                    out["pdf"] = str(pdf)
                done = 0
                for ordinal in read_objects:
                    try:
                        live = _activate(session, shapes[ordinal - 1], done)
                        done += 1
                        out["objects"][ordinal] = {"captions": [cap_text(c) for c in _captions(live)]}
                    except Exception as exc:
                        out["objects"][ordinal] = {"error": str(exc)}
        except Exception as exc:
            out["error"] = str(exc)
        out["dialogs"] = list(session.dialogs)
    out["leftover_chemdraw"] = getattr(session, "leftover_chemdraw", [])
    return out
