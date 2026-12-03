"""Smoke test: can this Python start Word and reach ChemDraw, and leave both as it found them?

Run:  .venv\\Scripts\\python.exe tests\\smoke_com.py
"""
import subprocess
import sys

import pythoncom
import win32com.client


def running(image):
    out = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {image}", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True).stdout
    return [line.split(",")[1].strip('"') for line in out.splitlines() if image.lower() in line.lower()]


def main():
    pythoncom.CoInitialize()
    word_before = running("WINWORD.EXE")
    cd_before = running("ChemDraw.exe")
    print("before: Word pids", word_before, "ChemDraw pids", cd_before)

    # Word: always our own instance, never the author's.
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    print("Word version", word.Version, "build", word.Build)
    doc = word.Documents.Add()
    doc.Range(0, 0).InsertAfter("compound 7 gave 7% yield")
    print("Word text:", doc.Range().Text.strip())
    doc.Close(False)
    word.Quit()

    # ChemDraw: may attach to an instance that is already running. Never quit one we did not start.
    cd = win32com.client.Dispatch("ChemDraw.Application")
    n_docs = cd.Documents.Count
    print("ChemDraw open documents:", n_docs)
    d = cd.Documents.Add()
    print("ChemDraw new document object:", type(d).__name__, "documents now", cd.Documents.Count)
    d.Close(False)
    print("ChemDraw documents after close:", cd.Documents.Count)
    if not cd_before:
        cd.Quit()

    print("after: Word pids", running("WINWORD.EXE"), "ChemDraw pids", running("ChemDraw.exe"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
