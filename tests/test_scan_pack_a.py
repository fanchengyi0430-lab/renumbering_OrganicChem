from __future__ import annotations

from collections import Counter
import keycheck
from hashlib import sha256
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys

import pytest
import yaml
from rdkit import Chem

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "renumber-compounds/scripts"
PACK = ROOT / "fixtures/pack_a"
BUILD = PACK / "build"
CACHE = BUILD / "cdx_cache"
sys.path.insert(0, str(SCRIPTS))
from rc import chemdraw_bridge, scan
from test_docx_reader import NS, package, para, run


def cli(*args):
    return subprocess.run([sys.executable, str(SCRIPTS / "renumber.py"), *map(str, args)],
                          capture_output=True, text=True, encoding="utf-8",
                          env=dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONDONTWRITEBYTECODE="1"))


def hashes(files):
    return {p.name: sha256(p.read_bytes()).hexdigest() for p in files}


def check_drawing_links(result, pack, key):
    # Both packs have the same chemistry. Their keys specify labels independently per copy.
    spec = yaml.safe_load((PACK / "spec.yaml").read_text(encoding="utf-8"))
    compounds = {c["id"]: Chem.MolToSmiles(Chem.MolFromSmiles(c["smiles"])).split(".") for c in spec["compounds"]}
    places = {}
    if "drawings" in key:
        for d in key["drawings"]:
            if d["standalone"]:
                places[d["standalone"], None] = d["container"]
            for obj in d["embedded"]:
                places[obj["file"], obj["object"]] = d["container"]
    else:
        for d in spec["drawings"].values():
            places[d["file"], None] = d["file"]
        for doc in spec["documents"].values():
            ids = [b["embed"] for b in doc["body"] if "embed" in b]
            for ordinal, eid in enumerate(ids, 1):
                places[doc["file"], ordinal] = spec["drawings"][spec["embedded"][eid]["drawing"]]["file"]
    assert Counter((d["file"], d["where"].get("object")) for d in result["drawings"]) == Counter(places.keys())
    for d in result["drawings"]:
        container = places[d["file"], d["where"].get("object")]
        labels = [(e["text"], compounds[e["location"]["compound"]]) for e in key["entries"]
                  if e["container"] == container and e["kind"] == "c" and e["location"]["story"] == "caption"]
        actual = d["structures"]
        assert Counter(s for _, parts in labels for s in parts) == Counter(
            s for obj in actual for s in (obj["smiles"] or "").split("."))
        for label, parts in labels:
            assert sum(obj["label"] == label and obj["smiles"] in parts for obj in actual) == 1
        assert all(any(label == obj["label"] and obj["smiles"] in parts for label, parts in labels)
                   for obj in actual if obj["label"] is not None)


def scan_pack_report(pack, base):
    build, cache = pack / "build", pack / "build/cdx_cache"
    sources = sorted(p for p in build.iterdir() if p.suffix.lower() in (".cdx", ".cdxml", ".docx"))
    source_folder = base / "sources"
    source_folder.mkdir()
    originals = hashes(sources)
    copies = [Path(shutil.copy2(src, source_folder)) for src in sources]
    before = hashes(copies)
    cache_before = hashes(cache.glob("*.cdxml"))
    work = base / "scan"
    def launch(ws):
        call = cli("scan", source_folder, "--no-chemdraw", "--cdx-cache", cache, "--workspace", ws)
        assert call.returncode == 0, call.stderr
        return (ws / "occurrences.json").read_bytes()
    first = launch(work)
    again = launch(work)
    fresh = launch(base / "fresh")
    result = json.loads(first)
    report = keycheck.compare(pack, work / "occurrences.json")
    metrics = dict(report["metrics"], uncertain=report["uncertain"], hard_failures=report["hard_failures"],
                   not_listed=result["not_listed"], items=Counter(i["kind"] for i in result["items"]),
                   occurrence_classes=Counter(o["class"] for o in result["occurrences"]),
                   standalone=sum(d["where"]["kind"] == "cdxml" for d in result["drawings"]),
                   embedded=sum(d["where"]["kind"] == "embedded" for d in result["drawings"]))
    path = ROOT / "records/scratch" / ("scan_%s_metrics.json" % pack.name)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(metrics, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(pack.name, json.dumps(report["metrics"]), json.dumps(report["uncertain"], ensure_ascii=True))
    assert report["hard_failures"] == {}, {k:report[k] for k in report["hard_failures"]}
    assert not report["items_unexpected"]
    assert first == again == fresh
    assert originals == before == hashes(copies) == hashes(sources)
    assert cache_before == hashes(cache.glob("*.cdxml"))
    raw = (work / "manifest.json").read_bytes()
    assert result["manifest_sha256"] == sha256(raw).hexdigest()
    assert {e["file"]:e["sha256"] for e in json.loads(raw)["files"]} == before
    check_drawing_links(result, pack, json.loads((build / "answer_key.json").read_bytes()))
    return metrics, result


def test_pack_a_acceptance(tmp_path):
    metrics, result = scan_pack_report(PACK, tmp_path)
    assert (metrics["standalone"], metrics["embedded"]) == (4, 5)
    assert not result["items"]


def test_cache_misses_are_individual_and_native_is_optional(tmp_path, monkeypatch):
    doc = Path(shutil.copy2(BUILD / "manuscript.docx", tmp_path))
    cache = tmp_path / "readonly"
    cache.mkdir()
    import zipfile
    with zipfile.ZipFile(doc) as z:
        sha = sha256(chemdraw_bridge.ole_cdx(z.read("word/embeddings/oleObject1.bin"))).hexdigest()
    shutil.copy2(CACHE / (sha + ".cdxml"), cache)
    monkeypatch.setenv("RENUMBER_CDX_CACHE", str(cache))
    calls = []
    def unavailable(blobs, dirs, write_cache):
        calls.append(sum(not (cache / (sha256(b).hexdigest() + ".cdxml")).is_file() for b in blobs))
        raise chemdraw_bridge.BridgeUnavailable("desktop unavailable in test")
    monkeypatch.setattr(chemdraw_bridge, "cdx_to_cdxml", unavailable)
    for offline in (True, False):
        _, _, result = scan.scan([doc], tmp_path / "workspace", no_chemdraw=offline)
        assert len(result["drawings"]) == 1 and len(result["items"]) == 2
        assert {i["kind"] for i in result["items"]} == {"embedded_unreadable"}
        assert {i["where"]["object"] for i in result["items"]} == {2, 3}
        assert calls == ([] if offline else [2])


def test_bridge_reads_warm_cache_without_native_conversion(tmp_path, monkeypatch):
    doc = Path(shutil.copy2(BUILD / "si.docx", tmp_path))
    def unexpected_native_call(*args):
        pytest.fail("An all-cached scan attempted native conversion")
    monkeypatch.setattr(chemdraw_bridge, "convert_files", unexpected_native_call)
    _, _, result = scan.scan([doc], cdx_cache=CACHE)
    assert len(result["drawings"]) == 2 and not result["items"]


def test_cli_status_refusal_and_file_discovery(tmp_path):
    doc = tmp_path / "paper.docx"
    doc.write_bytes(package(para(run("yield 7%"))))
    (tmp_path/"unconverted.cdx").write_bytes(b"unconverted")
    (tmp_path/("~$"+doc.name)).write_bytes(b"owner")
    ignored = tmp_path / "renumbered-old"
    ignored.mkdir()
    (ignored / "preview.pdf").write_bytes(b"proof")
    ws = tmp_path / ".renumber"
    ok = cli("scan", tmp_path, "--no-chemdraw")
    assert ok.returncode == 0 and "0 protected" in ok.stdout and "2 items" in ok.stdout
    result = json.loads((ws / "occurrences.json").read_bytes())
    assert {i["kind"] for i in result["items"]} == {"open_in_word", "unsupported_file"}
    state = cli("status", "--workspace", ws)
    assert state.returncode == 0 and "paper.docx: hash matches" in state.stdout
    assert "Open items: 2\nMapping: version 0, 0 rows\nPreview: absent\nApproval: absent" in state.stdout
    before = hashes([ws / "occurrences.json", ws / "manifest.json"])
    doc.write_bytes(b"not a Word package")
    refusal = cli("scan", doc, "--no-chemdraw")
    assert refusal.returncode == 2 and "paper.docx" in refusal.stderr
    assert before == hashes([ws / "occurrences.json", ws / "manifest.json"])
    (ws / "manifest.json").write_bytes(b"{}")
    assert cli("status", "--workspace", ws).returncode == 2


def test_nontext_items(tmp_path):
    picture = '<w:drawing><wp:anchor><pic:pic><a:blip r:embed="im"/></pic:pic></wp:anchor></w:drawing>'
    linked = '<w:pict><v:shape><v:imagedata r:link="external"/></v:shape></w:pict>'
    def obj(prog, kind, absolute=False):
        return ('<w:object><v:shape style="%s"><v:imagedata r:id="im"/></v:shape>'
                '<o:OLEObject ProgID="%s" Type="%s" r:id="external"/></w:object>'
                % ("position:absolute" if absolute else "", prog, kind))
    body = para('<w:r>' + picture + linked + obj("Equation.3","Embed") + obj("Paint","Embed") +
                obj("ChemDraw.Document.6","Link") + obj("ChemDraw_x64.Document.6.0","Embed", True) + '</w:r>')
    body += para('<w:ins>'+run("edited")+'</w:ins><w:del><w:r><w:delText>formerly 7</w:delText></w:r></w:del>')
    body += para(run("7′ 7·HCl 7a,b 7a/b 7-d3", "<w:b/>"))
    settings = '<w:settings %s><w:documentProtection w:enforcement="on"/></w:settings>' % NS
    f = tmp_path / "objects.docx"
    f.write_bytes(package(body, [("settings", "protection.xml", settings)]))
    _, _, res = scan.scan([f], no_chemdraw=True)
    counts = Counter(i["kind"] for i in res["items"])
    assert counts == dict(picture=1, linked_object=2, unknown_object=2, floating_object=1,
                          tracked_changes=1, tracked_deletion=1, unparsed_label=4, protected_document=1)
    assert [o["members"] for o in res["occurrences"] if o["text"] == "7a,b"] == [["7a", "7b"]]
    assert [i["where"]["object"] for i in res["items"] if i["kind"] == "floating_object"] == [4]


def test_text_only_universe_is_collected_before_plain_mentions(tmp_path):
    a, b = (tmp_path / f for f in ("a.docx", "b.docx"))
    a.write_bytes(package(para(run("Compound TS9 was isolated. Unknown 15."))))
    b.write_bytes(package(para(run("see "), run("TS9", "<w:b/>"), run(" and Scheme "), run("15", "<w:b/>"))))
    _, _, result = scan.scan([a, b], no_chemdraw=True)
    assert result["labels"] == dict(from_text=["TS9"], from_drawings=[], universe=["TS9"])
    assert [(o["text"], o["rule"]) for o in result["occurrences"]] == [("TS9","U2"), ("TS9","R2"), ("15","P3")]
