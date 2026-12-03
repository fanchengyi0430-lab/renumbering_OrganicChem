"""Lead's M4 run with the real Word and ChemDraw.

    .venv\\Scripts\\python.exe tests\\m4_native.py [--out records/scratch/m4_native]

Takes a fresh copy of Pack A through scan, the fixture's stated decision, the
series swap 7 <-> 12, preview, approval, apply and verify. Then:

  1. checks the revision with tests/check_pack_a.py, which shares no code with the skill;
  2. confirms the source files still have their bytes;
  3. seeds the `stale_preview` blocker (fixtures/blockers/spec.yaml): puts the original
     preview picture back under the edited Scheme 2 object, and expects verify to
     fail at V8 naming manuscript.docx;
  4. restores the file and expects verify to report complete again;
  5. confirms that no Word process and no new ChemDraw process is left.

Not collected by pytest (no test_ prefix): it starts the applications.
"""
from __future__ import annotations

import argparse
import contextlib
import hashlib
import io
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "renumber-compounds" / "scripts"))
import renumber  # noqa: E402

PACK = REPO / "fixtures" / "pack_a" / "build"
SWAP = "7a=12a,7b=12b,7c=12c,12a=7a,12b=7b,12c=7c"


def run(*argv):
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = renumber.main([str(a) for a in argv])
    text = (out.getvalue() + err.getvalue()).strip()
    print("$ renumber.py %s\n%s\n[exit %d]\n" % (" ".join(str(a) for a in argv), text, code))
    return code, text


def processes(name):
    rows = subprocess.run(["tasklist", "/FO", "CSV", "/NH", "/FI", "IMAGENAME eq " + name],
                          capture_output=True, text=True).stdout
    return sorted(int(m) for m in re.findall(r'^"[^"]+","(\d+)"', rows, flags=re.M))


def previews(path):
    """Preview picture of each embedded object, in document order: (part name, bytes)."""
    out = []
    with zipfile.ZipFile(path) as z:
        rels = {}
        for tag in re.findall(r"<Relationship\b[^>]*>", z.read("word/_rels/document.xml.rels").decode("utf8")):
            rels[re.search(r'Id="([^"]+)"', tag).group(1)] = re.search(r'Target="([^"]+)"', tag).group(1)
        for obj in re.findall(r"<w:object\b.*?</w:object>", z.read("word/document.xml").decode("utf8"), flags=re.S):
            img = re.search(r'<v:imagedata[^>]*r:id="([^"]+)"', obj)
            if img and "<o:OLEObject" in obj:
                name = "word/" + rels[img.group(1)]
                out.append((name, z.read(name)))
    return out


def seed_stale_preview(original, revised):
    swap = {}
    for n, ((_, old), (name, new)) in enumerate(zip(previews(original), previews(revised)), 1):
        if old != new:
            swap[name] = old
            print("object %d: %s replaced with the original document's preview" % (n, name))
    tmp = revised.with_suffix(".tmp")
    with zipfile.ZipFile(revised) as zin, zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            zout.writestr(info, swap.get(info.filename, zin.read(info.filename)), compress_type=info.compress_type)
    tmp.replace(revised)
    return len(swap)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=REPO / "records" / "scratch" / "m4_native")
    args = ap.parse_args()
    root = args.out.resolve()
    if root.exists():
        shutil.rmtree(root)
    root.mkdir(parents=True)
    names = sorted(p.name for p in PACK.iterdir() if p.suffix in (".docx", ".cdxml"))
    for n in names:
        shutil.copy2(PACK / n, root / n)
    before = {n: hashlib.sha256((root / n).read_bytes()).hexdigest() for n in names}
    word0, chem0 = processes("WINWORD.EXE"), processes("ChemDraw.exe")
    print("before: Word %s, ChemDraw %s\n" % (word0, chem0))
    ws = root / ".renumber"
    results = []

    def expect(label, ok):
        results.append((label, bool(ok)))
        print("%s  %s\n" % ("ok  " if ok else "FAIL", label))

    code, _ = run("scan", root, "--cdx-cache", PACK / "cdx_cache")
    expect("scan", code == 0)
    code, _ = run("decide", "--where", "class=uncertain,label=9", "--as", "edit", "--by", "author", "--yes",
                  "--reason", "fixture statement: both plain 9s refer to compound 9", "--workspace", ws)
    expect("decide", code == 0)
    code, _ = run("map", "--swap", "7", "12", "--workspace", ws)
    expect("map", code == 0)
    code, text = run("preview", "--workspace", ws)
    expect("preview: 63 edits, nothing unresolved", code == 0 and "63 edits, 0 unresolved" in text)
    code, _ = run("approve", "--by", "Test Author (fixture)", "--statement",
                  "Fixture approval for the M4 run: swap series 7 and 12.", "--workspace", ws)
    expect("approve", code == 0)
    code, text = run("apply", "--workspace", ws)
    expect("apply", code == 0)
    rev = Path(re.search(r"Applied to (.+?)\. Run verify", text).group(1))
    code, text = run("verify", "--workspace", ws)
    expect("verify: complete, all eleven checks passed", code == 0 and text.count(": passed") == 11 and "complete" in text.splitlines()[0])
    code, text = run("apply", "--workspace", ws)
    expect("second apply says already applied", code == 0 and "already applied" in text)

    check = subprocess.run([sys.executable, str(REPO / "tests" / "check_pack_a.py"), str(rev), "--swap", SWAP, "--ranges"],
                           capture_output=True, text=True, encoding="utf-8")
    print("\n".join(check.stdout.strip().splitlines()[-3:]) + "\n")
    expect("independent checker on the revision: PASS", check.returncode == 0 and "RESULT: PASS" in check.stdout)
    control = subprocess.run([sys.executable, str(REPO / "tests" / "check_pack_a.py"), str(root), "--swap", SWAP, "--ranges"],
                             capture_output=True, text=True, encoding="utf-8")
    expect("independent checker on the unchanged sources: FAIL (control)", control.returncode != 0)
    expect("source files unchanged", before == {n: hashlib.sha256((root / n).read_bytes()).hexdigest() for n in names})
    expect("proof PDFs written", all((rev / "proof" / n).is_file() for n in ("manuscript.pdf", "si.pdf")))

    revised = rev / "manuscript.docx"
    keep = revised.read_bytes()
    expect("stale preview seeded in one object", seed_stale_preview(root / "manuscript.docx", revised) == 1)
    code, text = run("verify", "--workspace", ws)
    v8 = [line for line in text.splitlines() if line.startswith("V8")]
    expect("stale preview: verify stops, V8 failed and names manuscript.docx",
           code != 0 and "not complete" in text and v8 and "failed" in v8[0] and "manuscript.docx" in text)
    expect("stale preview: no completion register", not (rev / "record" / "register.json").exists())
    revised.write_bytes(keep)
    code, text = run("verify", "--workspace", ws)
    expect("after restoring the file: complete again", code == 0 and text.count(": passed") == 11)

    word1, chem1 = processes("WINWORD.EXE"), processes("ChemDraw.exe")
    print("after: Word %s, ChemDraw %s\n" % (word1, chem1))
    expect("no Word or ChemDraw process left behind", word1 == word0 and chem1 == chem0)

    failed = [label for label, ok in results if not ok]
    print("RESULT: %s (%d checks%s)" % ("FAIL" if failed else "PASS", len(results), ", failed: " + "; ".join(failed) if failed else ""))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
