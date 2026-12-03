"""Apply planned edits to the original byte ranges in a standalone CDXML file."""

from __future__ import annotations

import codecs
from collections import defaultdict
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
import re
from xml.parsers import expat
from xml.sax.saxutils import escape

from lxml import etree

from .store import digest


class WriteRefused(ValueError):
    """The writer cannot apply the plan to this source or target."""


INVALID_XML_CHAR = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


# Both file writers use the same preflight and exclusive output creation.
def _check_target(source, target):
    if source.resolve() == target.resolve():
        raise WriteRefused(f"{target}: target equals source")
    if target.exists() or target.is_symlink():
        raise WriteRefused(f"{target}: target already exists")


def _publish(target, data):
    try:
        stream = target.open("xb")
    except FileExistsError as exc:
        raise WriteRefused(f"{target}: target already exists") from exc
    try:
        with stream:
            stream.write(data)
    except BaseException:
        target.unlink()
        raise
    return digest(data)


def _checked_edits(location, text, edits):
    """Validate against the original passage, then order its edits right to left."""
    for edit in edits:
        if edit["context"] != text:
            raise WriteRefused(f"{location}: context differs: expected {edit['context']!r}, found {text!r}")
        start, end = edit["start"], edit["end"]
        if type(start) is not int or type(end) is not int or not 0 <= start < end <= len(text):
            raise WriteRefused(f"{location}: invalid span [{start!r}:{end!r}] for {len(text)} characters")
        if text[start:end] != edit["old"]:
            raise WriteRefused(f"{location}: span [{start}:{end}] expected {edit['old']!r}, "
                               f"found {text[start:end]!r}")
        parts = edit["new_parts"]
        if any(not isinstance(p.get("text"), str) or type(p.get("label")) is not bool for p in parts):
            raise WriteRefused(f"{location}: each replacement part must have text and a label flag")
        if not parts or "".join(part["text"] for part in parts) != edit["new"]:
            raise WriteRefused(f"{location}: new_parts do not spell the planned replacement {edit['new']!r}")
        if INVALID_XML_CHAR.search(edit["new"]):
            raise WriteRefused(f"{location}: replacement contains a character XML cannot represent")
    ordered = sorted(edits, key=lambda edit: edit["start"], reverse=True)
    for right, left in zip(ordered, ordered[1:]):
        if left["end"] > right["start"]:
            raise WriteRefused(f"{location}: overlapping spans [{left['start']}:{left['end']}] "
                               f"and [{right['start']}:{right['end']}]")
    return ordered


@dataclass
class _Chunk:
    """One unbuffered Expat text event and its half-open range in the UTF-8 view."""

    text: str
    begin: int
    cdata: bool
    end: int = 0

    def boundary(self, index):
        # Expat reports a character reference or normalized newline as its own
        # event. The following event marks its exact end despite the unescaping.
        if index == len(self.text):
            return self.end
        return self.begin + len(self.text[:index].encode("utf-8"))


def _file_encoding(data):
    # Use an explicit byte order so encoding a replacement never inserts a BOM.
    for codec, bom in (("utf-32-le", codecs.BOM_UTF32_LE), ("utf-32-be", codecs.BOM_UTF32_BE),
                       ("utf-16-le", codecs.BOM_UTF16_LE), ("utf-16-be", codecs.BOM_UTF16_BE)):
        if data.startswith((bom, "<".encode(codec))):
            return codec
    # libxml2 recognizes XML encoding declarations, including legacy multibyte codecs.
    events = etree.iterparse(BytesIO(data), events=("start",), resolve_entities=False, no_network=True)
    _, root = next(events)
    return root.getroottree().docinfo.encoding or "UTF-8"


def _text_chunks(data, wanted, filename):
    parser = expat.ParserCreate("UTF-8", namespace_separator="}")
    stack = []
    objects = {}
    pending = None
    cdata = False
    text_index = 0

    def finish():
        nonlocal pending
        if pending is not None:
            pending.end = parser.CurrentByteIndex
            pending = None

    def start(tag, attrs):
        nonlocal text_index
        finish()
        if not stack and tag != "CDXML":
            raise WriteRefused(f"{filename}: expected a CDXML root element")
        chunks = None
        if tag == "t" and not any(name == "n" for name, _ in stack):
            text_index += 1
            address = attrs.get("id", text_index)
            if address in wanted:
                if address in objects:
                    raise WriteRefused(f"{filename}: duplicate text_id {address!r}")
                chunks = objects[address] = []
        elif tag == "s" and stack and stack[-1][0] == "t":
            chunks = stack[-1][1]
        stack.append((tag, chunks))

    def end(tag):
        finish()
        stack.pop()

    def characters(text):
        nonlocal pending
        finish()
        tag, chunks = stack[-1]
        if tag == "s" and chunks is not None:
            pending = _Chunk(text, parser.CurrentByteIndex, cdata)
            chunks.append(pending)

    def set_cdata(active):
        nonlocal cdata
        finish()
        cdata = active

    def other_markup(raw):
        finish()
        if raw.startswith("&") and stack and stack[-1][1] is not None:
            raise WriteRefused(f"{filename}: unexpanded entity {raw} in selected drawing text")

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.CharacterDataHandler = characters
    parser.StartCdataSectionHandler = lambda: set_cdata(True)
    parser.EndCdataSectionHandler = lambda: set_cdata(False)
    # Keep the lexical boundaries of comments and entities. No external DTD is loaded.
    parser.DefaultHandler = other_markup
    parser.Parse(data, True)
    return objects


def _patches(chunks, edit):
    replacement = escape(edit["new"], {'"': "&quot;", "'": "&apos;", "\r": "&#13;"})
    offset = 0
    for chunk in chunks:
        left = max(0, edit["start"] - offset)
        right = min(len(chunk.text), edit["end"] - offset)
        if left < right:
            insert = replacement
            if chunk.cdata and insert:
                insert = "]]>" + insert + "<![CDATA["
            yield chunk.boundary(left), chunk.boundary(right), insert
            replacement = ""
        offset += len(chunk.text)
        if offset >= edit["end"]:
            break


def _source_offsets(data, encoding, cuts):
    """Translate only selected UTF-8 boundaries, retaining the original byte spellings."""
    offsets = {}
    decoder = codecs.getincrementaldecoder(encoding)()
    pos = 0
    for i in range(len(data)):
        chars = decoder.decode(data[i:i + 1])
        if chars:
            pos += len(chars.encode("utf-8"))
            if pos in cuts:
                offsets[pos] = i + 1
                if len(offsets) == len(cuts):
                    break
    return offsets


def _splice(data, patches):
    # Work backwards against the snapshot, copying each untouched gap once.
    pieces = []
    stop = len(data)
    for start, end, replacement in sorted(patches, reverse=True):
        pieces.extend((data[end:stop], replacement))
        stop = start
    pieces.append(data[:stop])
    return b"".join(reversed(pieces))


def write_cdxml(source: Path, edits: list, target: Path) -> dict:
    """Write a new drawing, keeping the original encoding, markup and style runs."""
    source, target = Path(source), Path(target)
    _check_target(source, target)
    grouped = defaultdict(list)
    for edit in edits:
        where = edit["where"]
        if where["kind"] != "cdxml":
            raise WriteRefused(f"{source.name}: cannot apply a {where['kind']!r} edit to standalone CDXML")
        address = where.get("text_id")
        if address is None and type(where.get("text_index")) is int and where["text_index"] > 0:
            address = where["text_index"]
        elif not isinstance(address, str) or not address:
            raise WriteRefused(f"{source.name}: missing drawing text_id")
        grouped[address].append(edit)

    data = source.read_bytes()
    try:
        encoding = _file_encoding(data)
        utf8 = codecs.lookup(encoding).name == "utf-8"
        view = data if utf8 else data.decode(encoding).encode("utf-8")
        objects = _text_chunks(view, grouped, source.name)
    except (expat.ExpatError, etree.XMLSyntaxError, LookupError, UnicodeError, StopIteration) as exc:
        raise WriteRefused(f"{source.name}: could not read CDXML: {exc}") from exc
    patches = []
    for text_id, group in grouped.items():
        location = f"{source.name}, text_id {text_id!r}"
        if text_id not in objects:
            raise WriteRefused(f"{location}: no such standalone text object (atom labels are excluded)")
        chunks = objects[text_id]
        text = "".join(chunk.text for chunk in chunks)
        for edit in _checked_edits(location, text, group):
            patches.extend(_patches(chunks, edit))

    utf8_edits = [(a, b, s.encode("utf-8")) for a, b, s in patches]
    revised = _splice(view, utf8_edits)
    if not utf8 and patches:
        cuts = {pos for start, end, _ in patches for pos in (start, end)}
        offsets = _source_offsets(data, encoding, cuts)
        if cuts != offsets.keys():
            raise WriteRefused(f"{source.name}: edit crosses an indivisible character in {encoding}")
        try:
            raw = _splice(data, [(offsets[a], offsets[b], s.encode(encoding)) for a, b, s in patches])
            # A stateful encoding may depend on a shift sequence outside an edit.
            if raw.decode(encoding).encode("utf-8") != revised:
                raise WriteRefused(f"{source.name}: edit changes surrounding text in {encoding}")
        except UnicodeError as exc:
            raise WriteRefused(f"{source.name}: replacement cannot be encoded as {encoding}: {exc}") from exc
        revised = raw
    checksum = _publish(target, revised if patches else data)
    return {"file": source.name, "edits": len(edits), "sha256": checksum}
