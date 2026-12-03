"""ChemDraw and OLE helpers.

This is the only module in the skill that talks to ChemDraw. Everything else reads CDXML text.

Rules it keeps (see references/word-chemdraw-notes.md):
- A ChemDraw process that was running before the call is never quit and never hidden.
  Only documents this module opened are closed.
- A ChemDraw process this module started is hidden and is quit before the call returns.

The open-save-close conversion follows the approach of cdxml_toolkit's COM converter
(MIT, see references/THIRD_PARTY.md). No toolkit code is imported here.
"""
from __future__ import annotations

import csv
import hashlib
import io
import os
import shutil
import struct
import subprocess
import tempfile
from contextlib import contextmanager
from pathlib import Path
from typing import Iterable, List, Optional, Sequence

CDX_MAGIC = b"VjCD0100"


class BridgeUnavailable(RuntimeError):
    """ChemDraw could not be used. The message says why."""


# ---------------------------------------------------------------- OLE and EMF, no application needed

def ole_streams(ole_bytes: bytes) -> dict:
    """Stream name -> bytes for an OLE compound file (word/embeddings/oleObjectN.bin)."""
    import olefile

    ole = olefile.OleFileIO(io.BytesIO(ole_bytes))
    try:
        return {"/".join(parts): ole.openstream(parts).read() for parts in ole.listdir(streams=True, storages=False)}
    finally:
        ole.close()


def ole_cdx(ole_bytes: bytes) -> Optional[bytes]:
    """The ChemDraw drawing (CDX bytes) stored in an embedded object, or None if there is none."""
    try:
        data = ole_streams(ole_bytes).get("CONTENTS")
    except Exception:
        return None
    return data if data and data[:8] == CDX_MAGIC else None


def emf_text(data: bytes) -> List[str]:
    """Strings drawn by an EMF picture, in drawing order.

    Reads EMR_EXTTEXTOUTW (84) and EMR_SMALLTEXTOUT (108) records. ChemDraw draws each
    caption style run as its own record, so "12a, 91%" with a bold label arrives as two strings.
    Accepts a bare EMF or a stream that carries one after a short header (the EPRINT stream).
    """
    if data[40:44] != b" EMF":
        start = data.find(b" EMF") - 40
        if start < 0:
            return []
        data = data[start:]
    out, pos = [], 0
    while pos + 8 <= len(data):
        rtype, size = struct.unpack_from("<II", data, pos)
        if size < 8:
            break
        if rtype == 84:
            n, off = struct.unpack_from("<II", data, pos + 44)
            out.append(data[pos + off: pos + off + 2 * n].decode("utf-16-le", "replace"))
        elif rtype == 108:
            n, opts = struct.unpack_from("<II", data, pos + 16)
            begin = pos + 36 + (0 if opts & 0x100 else 16)
            out.append(data[begin:begin + n].decode("latin-1") if opts & 0x200
                       else data[begin:begin + 2 * n].decode("utf-16-le", "replace"))
        pos += size
    return out


# ---------------------------------------------------------------- ChemDraw

def chemdraw_pids() -> set:
    """Process ids of every running ChemDraw.exe."""
    try:
        text = subprocess.run(["tasklist", "/FI", "IMAGENAME eq ChemDraw.exe", "/FO", "CSV", "/NH"],
                              capture_output=True, text=True, timeout=30).stdout
    except Exception:
        return set()
    pids = set()
    for row in csv.reader(io.StringIO(text)):
        if len(row) > 1 and row[0].lower() == "chemdraw.exe" and row[1].isdigit():
            pids.add(int(row[1]))
    return pids


@contextmanager
def chemdraw_session():
    """Yield a ChemDraw Application object.

    If ChemDraw was already running, that instance is used as it is: its visibility is not
    changed and it is left running. If this call started ChemDraw, it is hidden and quit on exit.
    """
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:  # not Windows, or pywin32 missing
        raise BridgeUnavailable("pywin32 is not installed, so ChemDraw cannot be driven: %s" % exc)
    before = chemdraw_pids()
    pythoncom.CoInitialize()
    app = None
    try:
        try:
            app = win32com.client.Dispatch("ChemDraw.Application")
        except Exception as exc:
            raise BridgeUnavailable("ChemDraw could not be started: %s" % exc)
        started = bool(chemdraw_pids() - before)
        if started:
            try:
                app.Visible = False
            except Exception:
                pass
        try:
            yield app
        finally:
            if started:
                try:
                    app.Quit()
                except Exception:
                    pass
    finally:
        app = None
        pythoncom.CoUninitialize()


def _sanitise(cdxml: str) -> str:
    """Drop control characters that are illegal in XML 1.0."""
    return "".join(ch for ch in cdxml if ch in "\t\n\r" or ord(ch) >= 0x20)


def convert_files(pairs: Sequence[tuple]) -> None:
    """Open each source in ChemDraw and save it as the target. pairs: (source_path, target_path).

    The target's extension picks the format (.cdxml or .cdx). One ChemDraw session serves all pairs.
    """
    if not pairs:
        return
    with chemdraw_session() as app:
        for source, target in pairs:
            doc = app.Documents.Open(os.path.abspath(str(source)))
            try:
                doc.SaveAs(os.path.abspath(str(target)))
            finally:
                doc.Close()
    for _, target in pairs:
        if not os.path.exists(str(target)):
            raise BridgeUnavailable("ChemDraw did not write %s" % target)


def cdx_to_cdxml(blobs: Iterable[bytes], cache_dirs: Sequence[os.PathLike] = (),
                 write_cache: Optional[os.PathLike] = None) -> List[str]:
    """CDXML text for each CDX blob.

    A blob whose SHA-256 is found as <sha>.cdxml in one of cache_dirs (or write_cache) is not
    sent to ChemDraw. New conversions are stored in write_cache when it is given.
    Raises BridgeUnavailable when a conversion is needed and ChemDraw cannot do it.
    """
    blobs = list(blobs)
    dirs = [Path(d) for d in cache_dirs] + ([Path(write_cache)] if write_cache else [])
    results: List[Optional[str]] = [None] * len(blobs)
    missing = {}
    for i, blob in enumerate(blobs):
        sha = hashlib.sha256(blob).hexdigest()
        for d in dirs:
            hit = d / (sha + ".cdxml")
            if hit.is_file():
                results[i] = hit.read_text(encoding="utf-8")
                break
        else:
            missing.setdefault(sha, []).append(i)
    if missing:
        # ChemDraw is unreliable with non-ASCII paths. The system temp folder normally has none.
        work = Path(tempfile.mkdtemp(prefix="rc_cdx_"))
        try:
            pairs = []
            for sha, idxs in missing.items():
                src = work / (sha[:16] + ".cdx")
                src.write_bytes(blobs[idxs[0]])
                pairs.append((src, work / (sha[:16] + ".cdxml")))
            convert_files(pairs)
            for (sha, idxs), (_, out) in zip(missing.items(), pairs):
                text = _sanitise(Path(out).read_text(encoding="utf-8", errors="replace"))
                if write_cache:
                    Path(write_cache).mkdir(parents=True, exist_ok=True)
                    (Path(write_cache) / (sha + ".cdxml")).write_text(text, encoding="utf-8")
                for i in idxs:
                    results[i] = text
        finally:
            shutil.rmtree(work, ignore_errors=True)
    return [r for r in results]  # every slot is filled or an exception was raised


def drawn_key(records: Iterable[str]) -> str:
    """Everything a picture draws as text, in drawing order, without whitespace.

    Two pictures of the same drawing give the same key even when ChemDraw splits the
    strings differently."""
    return "".join("".join(records).split())


def render_text(blobs: Iterable[bytes]) -> List[List[str]]:
    """For each CDX blob: the strings ChemDraw draws when it renders that drawing now.

    Used to check that the preview picture Word shows was made from the drawing stored behind it:
    drawn_key(emf_text(preview)) must equal drawn_key(render_text([cdx])[0]).
    """
    blobs = list(blobs)
    if not blobs:
        return []
    work = Path(tempfile.mkdtemp(prefix="rc_emf_"))
    try:
        pairs = []
        for i, blob in enumerate(blobs):
            src = work / ("d%03d.cdx" % i)
            src.write_bytes(blob)
            pairs.append((src, work / ("d%03d.emf" % i)))
        convert_files(pairs)
        return [emf_text(Path(out).read_bytes()) for _, out in pairs]
    finally:
        shutil.rmtree(work, ignore_errors=True)
