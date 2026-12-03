from __future__ import annotations

from collections import Counter, defaultdict
import os
from pathlib import Path
from zipfile import BadZipFile

from lxml import etree

from . import chemdraw_bridge as bridge
from . import approval, classify, decisions, mapping, store
from .cdxml_reader import read_cdxml
from .docx_reader import read_docx
from .labels import natural_key


class Inventory:
    def __init__(self):
        self.occurrences, self.drawings, self.items = [], [], []
        self.drawn, self.from_text = set(), set()
        self.links = []

    def item(self, kind, file, where, detail, repair):
        self.items.append(dict(id="i%03d" % (len(self.items) + 1), kind=kind, file=file,
                               where=where, detail=detail, repair=repair))

    def candidates(self, file, p):
        candidates = []
        for token in p.tokens():
            c = classify.candidate(p, token)
            if "suffixed" in c.flags and c.format["bold"] and not classify.protection(c):
                end = token.suffix_in(p.text).end()
                self.item("unparsed_label", file, dict(p.where, start=token.start, end=end),
                          "Unparsed bold label %r in %r." % (p.text[token.start:end], p.text),
                          "Spell out the intended labels or mark this expression for manual editing.")
            candidates.append(c)
        return candidates

    def record(self, file, c, decision):
        cls, rule, reason = decision
        t, p = c.token, c.passage
        self.occurrences.append(dict(id="o%04d" % (len(self.occurrences) + 1), file=file, where=p.where,
                                     context=p.text, start=t.start, end=t.end, text=t.text, members=t.members,
                                     format=c.format, flags=sorted(c.flags), structure=p.structure,
                                     **{"class": cls, "rule": rule, "reason": reason}))

    def drawing(self, file, where, data):
        drawing = read_cdxml(data, where)
        labels = defaultdict(dict)
        for position, p in enumerate(drawing.texts, 1):
            if p.where["text_id"] is None:
                p.where["text_index"] = position
            classed = [(c, classify.drawing_class(c)) for c in self.candidates(file, p)]
            # A legend, a table column or a reagent line is not the caption of the nearest structure.
            names_structure = classify.structure_caption(p, sum(d[0] == "reference" for _, d in classed))
            for c, decision in classed:
                if where["kind"] == "embedded" and where["inline_ordinal"] is None:
                    c.flags.add("not_editable_object")
                    outcome = (("uncertain", "U3", "The drawing is marked not_editable_object.")
                               if decision[0] == "reference" else decision)
                else:
                    outcome = decision
                self.record(file, c, outcome)
                if decision[0] == "reference":
                    self.drawn.update(c.token.labels)
                    if p.structure and names_structure:
                        for label in c.token.labels:
                            labels[p.structure["fragment_id"]][label] = p.text
                            if p.structure["smiles"]:
                                self.links.append((label, p.structure["smiles"], file, p.where))
        structures = []
        for frag in drawing.structures:
            attached = labels[frag.id]
            label = next(iter(attached)) if len(attached) == 1 else None
            structures.append(dict(fragment_id=frag.id, smiles=frag.smiles, label=label, caption=attached.get(label)))
        text_objects = [dict(text_id=p.where["text_id"], text=p.text,
                             bold_runs=[[s.start, s.end] for s in p.segments if s.format.bold and s.start < s.end])
                        for p in drawing.texts]
        self.drawings.append(dict(file=file, where=where, structures=structures, texts=len(drawing.texts),
                                  text_objects=text_objects, warnings=drawing.warnings))

    def document(self, file, doc, pending):
        for deletion in doc.deletions:
            where, text = deletion.where, deletion.text
            labels = list(dict.fromkeys(t.text for t in deletion.tokens()
                                        if not classify.protection(classify.candidate(deletion, t))))
            if labels:
                quote = text if len(text) <= 200 else text[:199] + "…"
                self.item("tracked_deletion", file, where, 'Deleted text "%s" contains %s.' % (quote, ", ".join(labels)),
                          "Review and resolve the deletion in Word before rescanning.")
        if doc.revisions:
            self.item("tracked_changes", file, {}, "Tracked changes include %d insertions and %d deletions." %
                      (doc.revisions["insertions"], doc.revisions["deletions"]), "Review the revisions in Word.")
        if doc.protected:
            self.item("protected_document", file, {}, "The document enforces Word editing protection.",
                      "Ask the author for an editable copy.")
        for picture in doc.pictures:
            linked = picture["linked"]
            self.item("linked_object" if linked else "picture", file, picture["where"],
                      "%s picture %s may contain unreadable labels." %
                      ("A linked" if linked else "A pasted", picture["target"] or "(unknown target)"),
                      "Supply the original editable drawing or check its labels manually.")
        for obj in doc.objects:
            where, prog = obj["where"], obj["prog_id"]
            if prog.casefold().startswith("equation."):
                continue
            if obj["linked"]:
                self.item("linked_object", file, where, "This OLE object is linked to an external source.",
                          "Supply the source drawing or embed an editable copy.")
                continue
            chem = prog.casefold().startswith("chemdraw")
            if chem and not obj["inline"]:
                self.item("floating_object", file, where, "The ChemDraw object is floating.",
                          "Set the object's wrapping to In Line with Text in Word.")
            blob = bridge.ole_cdx(obj["data"]) if chem and obj["data"] else None
            if blob is None:
                self.item("unknown_object", file, where, "Object %r has no recognized editable ChemDraw data." % prog,
                          "Supply the original CDXML or check this object manually.")
            else:
                pending.append((file, dict(where, cdx_sha256=store.digest(blob)), blob))

    def conflicts(self):
        for index, kind in ((0, "duplicate_label"), (1, "two_labels_one_structure")):
            groups = defaultdict(list)
            for link in self.links:
                groups[link[index]].append(link)
            for key, links in groups.items():
                values = sorted({link[1 - index] for link in links})
                if len(values) > 1:
                    _, _, file, where = links[0]
                    matches = [dict(file=f, where=w, label=label, smiles=smiles) for label, smiles, f, w in links]
                    self.item(kind, file, dict(where, matches=matches), "%s is associated with %s." % (key, ", ".join(values)),
                              "Check these structures and confirm their labels before mapping.")

    def text(self, docs):
        queue = []
        has_drawings = bool(self.drawings)
        for file, doc in docs:
            for p in doc.passages:
                for c in self.candidates(file, p):
                    protected = classify.protection(c)
                    decision = None
                    if protected:
                        if protected[0] == "P1" and classify.prose_citation(c):
                            continue
                        decision = ("protected", *protected)
                    elif c.meaningful_bold:
                        # Bold references can be resolved against the drawings before plain mentions.
                        decision = classify.document_class(c, self.drawn, self.drawn, has_drawings, None)
                        self.from_text.update(c.token.labels)
                    queue.append((file, c, decision))
        universe = self.drawn | self.from_text
        omitted = 0
        for file, c, decision in queue:
            if decision is None:
                decision = classify.document_class(c, self.drawn, universe, has_drawings, None)
            if decision:
                self.record(file, c, decision)
        kept = []
        for o in self.occurrences:
            if (not o["format"]["bold"] and not (o["class"] == "uncertain" and "suffixed" in o["flags"])
                    and any(l not in universe for l in (o["members"] or [o["text"]]))):
                omitted += 1
            else:
                o["id"] = "o%04d" % (len(kept) + 1)
                kept.append(o)
        self.occurrences = kept
        self.not_listed = {"plain_numbers_outside_universe": omitted}

    def result(self, manifest_sha):
        return dict(schema=1, manifest_sha256=manifest_sha,
                    labels=dict(from_drawings=sorted(self.drawn, key=natural_key),
                                from_text=sorted(self.from_text, key=natural_key),
                                universe=sorted(self.drawn | self.from_text, key=natural_key)),
                    occurrences=self.occurrences, drawings=self.drawings, items=self.items, not_listed=self.not_listed)


def embedded(inventory, pending, caches, write_cache, no_chemdraw):
    blobs = {where["cdx_sha256"]: blob for _, where, blob in pending}
    texts, errors = {}, {}
    unavailable = "cache miss with --no-chemdraw"
    if blobs and not no_chemdraw:
        try:
            converted = bridge.cdx_to_cdxml(blobs.values(), caches, write_cache)
            if len(converted) != len(blobs):
                raise bridge.BridgeUnavailable("ChemDraw returned an incomplete conversion batch")
            texts.update(zip(blobs, converted))
        except (bridge.BridgeUnavailable, OSError, UnicodeError) as exc:
            unavailable = str(exc)
    # The bridge has no cache-only switch. This also recovers hits that its batch
    # could not return when an unrelated uncached object needed unavailable ChemDraw.
    for sha in blobs.keys() - texts.keys():
        for directory in [*caches, write_cache]:
            try:
                texts[sha] = (directory / (sha + ".cdxml")).read_text(encoding="utf-8")
                break
            except FileNotFoundError:
                continue
            except (OSError, UnicodeError) as exc:
                errors[sha] = str(exc)
                break
    for file, where, _ in pending:
        sha = where["cdx_sha256"]
        if sha in texts:
            try:
                inventory.drawing(file, where, texts[sha])
                continue
            except (etree.XMLSyntaxError, ValueError) as exc:
                errors[sha] = str(exc)
        inventory.item("embedded_unreadable", file, where,
                       "Cannot read the embedded drawing: %s." % errors.get(sha, unavailable),
                       "Supply its SHA-256-named CDXML cache file or rescan with ChemDraw available.")


def scan(paths, workspace=None, cdx_cache=(), no_chemdraw=False):
    root, ws, files = store.inputs(paths, workspace)
    caches = [Path(cdx_cache)] if isinstance(cdx_cache, (str, os.PathLike)) else [Path(d) for d in cdx_cache]
    caches.extend(Path(d) for d in os.environ.get("RENUMBER_CDX_CACHE", "").split(os.pathsep) if d)
    inv, manifest_files, docs, pending = Inventory(), [], [], []
    newest = max(p.stat().st_mtime for p in files)
    for path in files:
        file, ext = path.relative_to(root).as_posix(), path.suffix.lower()
        try:
            data = path.read_bytes()
            manifest_files.append(dict(file=file, kind=ext.lstrip("."), sha256=store.digest(data), size=len(data)))
            if ext == ".cdxml":
                inv.drawing(file, {"kind": "cdxml"}, data)
            elif ext == ".docx":
                doc = read_docx(data)
                docs.append((file, doc))
                inv.document(file, doc, pending)
                if path.with_name("~$" + path.name).is_file():
                    inv.item("open_in_word", file, {}, "A Word owner file is present; the document may have unsaved edits.",
                             "Save and close the document in Word, then scan again.")
            else:
                repair = ("open in ChemDraw, save as CDXML, scan again" if ext == ".cdx" else
                          "Supply an editable DOCX or CDXML version, or review the file manually.")
                inv.item("unsupported_file", file, {}, "The scanner does not read %s files." % ext, repair)
        except (OSError, BadZipFile, etree.XMLSyntaxError, KeyError, ValueError, RuntimeError) as exc:
            raise ValueError("%s: %s" % (file, exc)) from exc
    embedded(inv, pending, caches, ws / "cache" / "cdx", no_chemdraw)
    inv.conflicts()
    inv.text(docs)
    manifest = store.manifest(root, manifest_files, newest)
    raw = store.json_bytes(manifest)
    result = inv.result(store.digest(raw))
    ws.mkdir(parents=True, exist_ok=True)
    with store.locked(ws):
        previous = store.read(ws, "occurrences.json", {"occurrences": [], "items": []})
        records, messages = decisions.reconcile(previous, result, store.read(ws, "decisions.json", decisions.empty()))
        mapped = store.read(ws, "mapping.json", mapping.empty())
        prior = ws if (ws / "register.json").is_file() else root / "record"
        book = mapping.register(result, mapping.table(mapped), store.read(prior, "register.json", {}))
        # Bind the stable IDs used by this plan to the hashed scan snapshot.
        result["register_ids"] = {r["label"]: r["id"] for r in book["rows"]}
        approval.publish_change(ws, "scan", {"manifest.json": raw, "occurrences.json": store.json_bytes(result),
                                "decisions.json": store.json_bytes(records), "mapping.json": store.json_bytes(mapped),
                                "register.json": store.json_bytes(book),
                                "home": store.home_bytes(ws)})
        for message in messages:
            print(message)
    return ws, manifest, result


def summary(ws, manifest, result):
    counts = Counter((o["file"], o["class"]) for o in result["occurrences"])
    for entry in manifest["files"]:
        file = entry["file"]
        print(file + ": " + ", ".join("%d %s" % (counts[file, c], c) for c in ("reference", "protected", "uncertain")))
    print("%d items; %s; %s" % (len(result["items"]), ws / "manifest.json", ws / "occurrences.json"))
