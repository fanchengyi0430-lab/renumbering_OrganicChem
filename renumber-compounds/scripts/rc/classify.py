from __future__ import annotations

import re
from dataclasses import dataclass

from rdkit.Chem import GetPeriodicTable

from .labels import BASE, DASH, ISOTOPE_SUFFIX, RANGE, SHORTHAND, SINGLE, Passage, Token, family_number


LONG_UNITS = ("% ‰ min mins sec secs hr hrs °C ºC mg kg μg mL μL mmol μmol mol ppm Hz MHz nm μm mm cm Å mM μM "
              "atm bar psi kcal kJ equiv. equiv eq × step steps times fold -fold -membered cycles runs examples "
              "days hours minutes weeks").split()
# Word writes the micro sign (U+00B5) as often as the Greek letter mu (U+03BC).
LONG_UNITS += [u.replace("\u03bc", "\u00b5") for u in LONG_UNITS if u.startswith("\u03bc")]
SHORT_UNITS = "h s d g L M N K W V x".split()
UNIT = re.compile(r"[ \t\u00a0]*(?:mol\s*%|wt\s*%|" +
                  "|".join(map(re.escape, sorted(LONG_UNITS, key=len, reverse=True))) + r")(?![^\W\d_])")
SHORT_UNIT = re.compile(r"[ \t\u00a0]+(?:" + "|".join(SHORT_UNITS) + r")(?![^\W\d_])")
PLAIN_UNIT = re.compile(r"[ \t\u00a0]*(?:mmHg|Torr|mbar|rpm)(?![^\W\d_])")
LOCATOR = (r"(?<![^\W_])(?:schemes?|tables?|figures?|figs?\.|charts?|equations?|eqs?\.?|entr(?:y|ies)|"
           r"refs?\.?|references?|sections?|pages?|pp?\.|steps?|method|procedure|part|chapter|runs?|"
           r"cycle|lane|peak|position|notes?)\s+")
LIST_SEPARATOR = r"(?:\s*,\s*(?:(?:and|or)\s+)?|\s+(?:and|or)\s+)"
LIST_PREFIX = rf"(?:(?:{SHORTHAND.pattern}|{RANGE}|{SINGLE})(?i:{LIST_SEPARATOR}))*$"
LOCATOR_LIST = re.compile("(?i:" + LOCATOR + ")" + LIST_PREFIX)
HYPHEN = r"[" + re.escape(DASH) + "]"
LOCANT = r"\d+[a-z]?[′']?"
# 4,5,6,6a-tetrahydro..., 2-(...), and a locant with indicated hydrogen: pyrazol-1(3aH)-yl.
LOCANT_END = re.compile(r"(?:,\s*" + LOCANT + r")*(?:" + HYPHEN + r"(?:[^\W\d_]|\(|\[)|\(" + LOCANT +
                        r"(?:," + LOCANT + r")*H\))")
DESCRIPTOR = r"[0-9A-Za-z,.′'" + re.escape(DASH) + "]*"
# cyclopropa[3,4]cyclopenta[1,2-c]pyrazole, bicyclo[3.1.0]hexane: brackets inside one chemical name.
FUSION_LEFT = re.compile(r"[^\W\d_]\[" + DESCRIPTOR + r"\Z")
FUSION_RIGHT = re.compile(DESCRIPTOR + r"\](?=[^\W\d_])")
CYCLO_LEFT = re.compile(r"[\[(](?:\d+\+)*\Z")
CYCLO_RIGHT = re.compile(r"(?:\+\d+)*[\])]")
CONTENTS_LINE = re.compile(r"\A[^\t]*[^\W\d_]{3}[^\t]*(?:\t|[.·…]{3,})[ \u00a0]*\Z")
VOLUME_LEFT = re.compile(r"(?<!\d)(?:19|20)\d{2},\s*\Z")
VOLUME_RIGHT = re.compile(r",\s*\d+")
HEADING_LABEL_LEFT = re.compile(r"\(\s*\Z")
HEADING_LABEL_RIGHT = re.compile(r"\s*\)\s*[.:;]?\s*\Z")
RATIO_LEFT = re.compile(r"(?<![^\W_])[0-9]+:\Z")
RATIO_RIGHT = re.compile(r":[0-9]+(?![^\W_])")
ELEMENTS = [GetPeriodicTable().GetElementSymbol(i) for i in range(1, 119)]
ATOM_POSITION = re.compile(r"(?<![^\W_])(?:" + "|".join(ELEMENTS) + ")" + HYPHEN + r"\Z")
CITATION = re.compile(r"^\s*(?:\(\d+\)|\[\d+\]|\d+\.).*\b(?:19|20)\d{2}\b", re.S)
QUANTITY = re.compile(r"(?:[=<>≤≥~≈±δ×]|(?<![^\W_])(?:pH|m/z|ca\.|J))\s*$")
COLUMN = re.compile(r"^(?:entry|no\.?|#|yield|time|temp\.?|T|mass|amount|equiv\.?|loading|conv\.?|ee|er|dr|ratio)"
                    r"(?=\W|$)", re.I)
BRACKET_UNIT = re.compile(r"\(\s*(?:(?:mol|wt)\s*%|%|°C|" +
                          "|".join(map(re.escape, LONG_UNITS + SHORT_UNITS)) + r")\s*\)")
LIST_NUMBER = re.compile(r"^\s*(?:\(([1-9]\d{0,2})\)|([1-9]\d{0,2})[.)])\s+")
FIELD_TYPES = {"PAGE", "NUMPAGES", "SEQ", "TOC", "PAGEREF", "DATE"}
STEREO = r"(?:\((?:S|R|±|\+|−|-)\)|rac|ent)" + HYPHEN
PREFIX = re.compile(r"(?:" + STEREO + r"|[^\W\d_]+" + HYPHEN + r")$")
STEREO_ONLY = re.compile(r"^\s*" + STEREO + "$")
CUE = re.compile(r"\b(compounds?|products?|intermediates?|substrates?|ligand|catalyst|complex)\s*$", re.I)
PAREN_CUE = re.compile(r"([^\W\d_]+)\s*\(\s*$")
# "32 29% yield" under a structure: a label, then the yield, with nothing but a space between them.
YIELD_NEXT = re.compile(r"[ \t ]+[0-9]+(?:\.[0-9]+)?\s*%")
# A line that states an amount belongs to a reagent over the arrow, not to the nearest structure.
AMOUNT = re.compile(r"\bequiv|mol\s*%")
PROSE_WORD = re.compile(r"(?<![^\W_])[A-Za-z]?[a-z]{2,}\Z")


@dataclass
class Candidate:
    passage: Passage
    token: Token
    format: dict
    flags: set
    instructions: set

    @property
    def meaningful_bold(self):
        p = self.passage
        if not self.format["bold"] or p.heading:
            return False
        if p.where.get("story") == "table" and p.where["row"] > 1:
            label = re.escape(self.token.text)
            if re.fullmatch(r"\s*(?:" + label + r"|\(\s*" + label + r"\s*\))[.,;:!?]*\s*", p.cell_text):
                return not p.row_all_bold
        return not p.all_bold


def protective_header(c):
    header = c.passage.column_header.strip()
    return header if COLUMN.search(header) or BRACKET_UNIT.search(header) else ""


def candidate(passage, token):
    segments = passage.covering(token.start, token.end)
    formats = [s.format for s in segments]
    bolds = {f.bold for f in formats}
    fmt = dict(bold=bolds == {True}, mixed=len(bolds) > 1,
               italic=bool(formats) and all(f.italic for f in formats),
               superscript=any(f.superscript for f in formats), subscript=any(f.subscript for f in formats))
    flags = {flag for s in segments for flag in s.flags}
    if token.unparsed_range:
        flags.add("unparsed_range")
    if PREFIX.search(passage.text[:token.start]):
        flags.add("prefixed")
    if token.suffix_in(passage.text):
        flags.add("suffixed")
    return Candidate(passage, token, fmt, flags, {i for s in segments for i in s.instructions})


def prose_citation(c):
    """A plain superscript on a prose word is a citation marker outside the compound inventory."""
    if c.format["bold"] or c.format["mixed"] or not c.format["superscript"] or not c.token.text.isdecimal() or c.flags:
        return False
    word = PROSE_WORD.search(c.passage.text, 0, c.token.start)
    return word is not None and all(not (s.format.bold or s.format.superscript or s.format.subscript)
                                    for s in c.passage.covering(*word.span()))


def protection(c):
    p, t, fmt = c.passage, c.token, c.format
    header = protective_header(c)
    if header:
        if c.meaningful_bold:
            return None  # U4 has priority for a bold number in a measurement column.
        return "P8", "The column heading %r identifies a measurement or index." % header
    before, after = p.text[:t.start], p.text[t.end:]
    if fmt["superscript"] or fmt["subscript"]:
        return "P1", "The token contains superscript or subscript text."
    plain = not (fmt["bold"] or fmt["mixed"])
    if UNIT.match(after) or (not fmt["bold"] and SHORT_UNIT.match(after)) or (plain and PLAIN_UNIT.match(after)):
        return "P2", "A unit or counting word follows the token."
    if LOCATOR_LIST.search(before):
        return "P3", "A locator word introduces this number or its list."
    if LOCANT_END.match(after) and not re.match(ISOTOPE_SUFFIX, after):
        return "P4", "The number is a hyphenated chemical-name locant."
    if FUSION_LEFT.search(before) and FUSION_RIGHT.match(after):
        return "P4", "The number is inside a ring descriptor of a chemical name."
    if (t.text.isdecimal() and CYCLO_LEFT.search(before) and CYCLO_RIGHT.match(after)
            and (before.endswith("+") or after.startswith("+"))):
        return "P13", "The number is part of a cycloaddition descriptor such as [3+2]."
    if (t.text.isdecimal() and not after.strip() and CONTENTS_LINE.search(before) and not c.meaningful_bold):
        return "P14", "The number ends a contents line: a page number."
    if before.endswith((")", "]")):
        return "P5", "The number directly follows a closing formula bracket."
    if p.in_references or CITATION.search(p.text):
        return "P6", "The paragraph belongs to a reference list or is a dated citation."
    if plain and t.text.isdecimal():
        if VOLUME_LEFT.search(before) and VOLUME_RIGHT.match(after):
            return "P6", "The number follows a year in a journal citation: a volume."
        if RATIO_LEFT.search(before) or RATIO_RIGHT.match(after):
            return "P11", "The number is part of a numeric ratio."
        if ATOM_POSITION.search(before):
            return "P12", "An element symbol and a hyphen introduce an atom position."
    if QUANTITY.search(before):
        return "P7", "A quantity symbol precedes the number."
    marker = LIST_NUMBER.match(p.text)
    if not fmt["bold"] and marker and marker.span(marker.lastindex) == (t.start, t.end):
        return "P9", "The number opens a numbered paragraph."
    fields = c.instructions & FIELD_TYPES
    if fields and "field_result" in c.flags:
        return "P10", "The token is a result of the %s field." % ", ".join(sorted(fields))
    return None


def drawing_class(c):
    protected = protection(c)
    if protected:
        return ("protected", *protected)
    if "suffixed" in c.flags:
        return flagged(c)
    p, t = c.passage, c.token
    if not t.unparsed_range:
        left, right = p.text[:t.start].strip(), p.text[t.end:].strip()
        label_first = (not left or STEREO_ONLY.fullmatch(left)) and (
            not right or right.startswith((",", "(")) or bool(YIELD_NEXT.match(p.text, t.end)))
        if label_first and left:
            return "reference", "D2", "The caption starts with a stereo-prefixed compound label."
        if c.format["bold"] and p.where["role"] == "caption":
            return "reference", "D1", "The label is bold in a caption beside a structure."
        if label_first:
            return "reference", "D2", "The text consists of a label or starts with a label and caption punctuation."
    return "uncertain", "D3", "The range cannot be expanded." if t.unparsed_range else "Drawing text lacks a caption cue."


def structure_caption(passage, references):
    """True when a drawing text names the structure beside it: one label, and no reagent amount."""
    return references == 1 and not AMOUNT.search(passage.text)


def flagged(c):
    return "uncertain", "U3", "The text is marked %s." % ", ".join(sorted(c.flags))


def document_class(c, drawn, universe, has_drawings, protected):
    """Classify a Word token and resolve a bare family number to its drawn members."""
    if protected:
        return ("protected", *protected)
    t = c.token
    family = []
    if c.format["bold"] and re.fullmatch(BASE, t.text):
        if t.text not in drawn:
            family = sorted(label for label in drawn if family_number(label) == t.text)
        t.members = family
    if "suffixed" in c.flags or (family and c.flags):
        return flagged(c)
    header = protective_header(c)
    if header:
        return "uncertain", "U4", "Bold number in a column headed %r." % header
    if t.unparsed_range:
        return "uncertain", "U3", "The unparsed_range cannot be expanded unambiguously."
    if family and c.meaningful_bold:
        # Where the whole paragraph is bold, bold says nothing: the family number is queued below.
        if len(family) == 1:
            return "reference", "R3", "family number: %s is drawn" % family[0]
        return "reference", "R3", "family number: %s and %s are drawn" % (", ".join(family[:-1]), family[-1])
    if c.meaningful_bold:
        missing = sorted(set(t.labels) - drawn)
        if has_drawings and missing:
            return "uncertain", "U1", "Bold label without a drawing match for %s." % ", ".join(missing)
        if c.flags:
            return flagged(c)
        if has_drawings:
            return "reference", "R1", "The token is bold and every member is a label found in the drawings."
        return "reference", "R2", "The token is bold and no drawings were available for comparison."
    if all(label in universe for label in t.labels) or c.format["bold"]:
        before = c.passage.text[:t.start]
        cue, paren = CUE.search(before), PAREN_CUE.search(before)
        reason = ("Known label without distinguishing bold formatting." if all(l in universe for l in t.labels)
                  else "Bold does not distinguish the label in this paragraph.")
        after = c.passage.text[t.end:]
        if (c.format["bold"] and c.passage.all_bold and not c.flags and HEADING_LABEL_LEFT.search(before)
                and HEADING_LABEL_RIGHT.match(after) and all(l in universe for l in t.labels)):
            name = re.search(r"(\S+)\s*\(\s*\Z", before)
            return "uncertain", "U5", ("Known label in parentheses at the end of a paragraph that is bold throughout%s."
                                       % (", after %r" % name[1][-30:] if name else ""))
        if cue:
            reason += " It follows %r." % cue[1]
        elif paren and c.passage.text[t.end:].lstrip().startswith(")"):
            reason += " It is parenthesized after %r." % paren[1]
        return "uncertain", "U2", reason
    return None
