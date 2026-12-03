from __future__ import annotations

from contextlib import contextmanager
from datetime import datetime, timezone
from hashlib import sha256
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory


ACCEPTED = {".docx", ".cdxml"}
UNSUPPORTED = {".cdx", ".doc", ".docm", ".pdf", ".pptx", ".ppt", ".rtf", ".odt",
               ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".svg", ".wmf", ".emf"}


def inputs(paths, workspace):
    paths = [Path(p).resolve() for p in paths]
    for p in paths:
        if not p.exists():
            raise ValueError("Input does not exist: %s" % p)
    root = Path(os.path.commonpath([str(p if p.is_dir() else p.parent) for p in paths]))
    ws = Path(workspace).resolve() if workspace else root / ".renumber"
    files = set()
    for source in paths:
        folder = source.is_dir()
        parent = source if folder else source.parent
        revision = (parent / "record" / "register.json").is_file()
        if source == ws or ws in source.parents or (not revision and any(
                p.name.lower().startswith("renumbered") for p in (parent, *parent.parents))):
            continue
        for p in (source.iterdir() if folder else [source]):
            if p.name.startswith("~$") or p.is_dir() or p.resolve() == ws:
                continue
            if not folder or p.suffix.lower() in ACCEPTED | UNSUPPORTED:
                files.add(p)
    if not files:
        raise ValueError("No input documents or drawings were found")
    return root, ws, sorted(files, key=lambda p: (p.as_posix().casefold(), p.as_posix()))


def digest(data):
    return sha256(data).hexdigest()


def json_bytes(record):
    return (json.dumps(record, ensure_ascii=False, indent=2, sort_keys=True, allow_nan=False) + "\n").encode("utf-8")


def now():
    return datetime.now(timezone.utc).isoformat()


def read(ws, name, default=None):
    path = ws / name
    if default is not None and not path.exists():
        return default
    return json.loads(path.read_bytes())


def manifest(root, files, newest_mtime):
    # Date the source snapshot reproducibly, even when scanning into a fresh workspace.
    created = datetime.fromtimestamp(newest_mtime, timezone.utc).isoformat(timespec="seconds")
    return dict(schema=1, created=created, tool=dict(name="renumber-compounds", version="0.1.0"),
                root=root.as_posix(), files=files)


@contextmanager
def locked(ws):
    if not ws.is_dir():
        raise ValueError("No workspace at %s; run scan first." % ws)
    # Keep the lock file at a stable name. The OS releases the lock even if a
    # process is killed between writing the staging tree and publishing it.
    guard = ws / ".scan-publishing"
    if guard.is_dir():
        raise ValueError("Workspace is busy: %s. Inspect the previous publisher at %s." % (ws, guard))
    with guard.open("a+b") as handle:
        try:
            if os.name == "nt":
                import msvcrt
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise ValueError("Workspace is busy: %s (%s)." % (ws, exc)) from exc
        yield


def write_files(ws, files):
    """Publish a command's changes together while its caller holds the workspace lock."""
    with TemporaryDirectory(dir=str(ws), prefix=".publishing-") as tmp:
        tmp = Path(tmp)
        prior = {}
        for name, data in files.items():
            path = ws / name
            prior[name] = path.read_bytes() if path.exists() else None
            if data is not None:
                (tmp / name).write_bytes(data)
        done = []
        try:
            for name, data in files.items():
                if data is None:
                    (ws / name).unlink(missing_ok=True)
                else:
                    (tmp / name).replace(ws / name)
                done.append(name)
        except OSError:
            for name in reversed(done):
                if prior[name] is None:
                    (ws / name).unlink()
                else:
                    (tmp / name).write_bytes(prior[name])
                    (tmp / name).replace(ws / name)
            raise


def decode_scan(manifest_bytes, occurrence_bytes):
    occurrences = json.loads(occurrence_bytes)
    if occurrences["manifest_sha256"] != digest(manifest_bytes):
        raise ValueError("The occurrence list does not match the saved manifest; rescan the inputs")
    return json.loads(manifest_bytes), occurrences


def home_bytes(ws):
    """The workspace's own location, written by scan."""
    return (Path(ws).resolve().as_posix() + "\n").encode("utf-8")


def check_home(ws):
    # A copied or moved workspace still names the folder it was scanned from.
    # Acting on it would read, and publish a revision beside, the other papers.
    path = Path(ws) / "home"
    if path.is_file():
        made = path.read_text("utf-8").strip()
        here = Path(ws).resolve().as_posix()
        if made.casefold() != here.casefold():
            raise ValueError("This workspace was made at %s and is now at %s. It still refers to the files it was "
                             "scanned from. Run scan on the files here to start again." % (made, here))


def read_workspace(ws):
    check_home(ws)
    return decode_scan((ws / "manifest.json").read_bytes(), (ws / "occurrences.json").read_bytes())
