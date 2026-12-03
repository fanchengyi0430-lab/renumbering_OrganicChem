from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Optional


DASH = "-\u2011\u2012\u2013"
LETTER_OR_DIGIT = r"[^\W_]"
BASE = r"[A-Z]{0,3}[1-9][0-9]{0,2}"
SINGLE = BASE + r"[a-z]?"
RANGE = rf"{SINGLE}[{re.escape(DASH)}](?:{SINGLE}|[a-z])"
SHORTHAND = re.compile(BASE + r"[a-z](?:,[a-z])+")
TOKEN = re.compile(rf"(?<!{LETTER_OR_DIGIT})(?:{SHORTHAND.pattern}|{RANGE}|{SINGLE})(?!{LETTER_OR_DIGIT})")
PARTS = re.compile(r"([A-Z]{0,3})([1-9][0-9]{0,2})([a-z]?)\Z")
NUMBER = re.compile(r"(?<![^\W_])[0-9]{1,3}([,\u00a0\u202f ])[0-9]{3}(?:\1[0-9]{3})*(?![^\W_])"
                    r"(?:\.[0-9]+)?|[0-9]+\.[0-9]+|(?<![^\W_])\.[0-9]+")
ISOTOPE_SUFFIX = rf"[{re.escape(DASH)}]d[0-9]+"
SUFFIX = re.compile(rf"[′'*+]+|[·•][A-Za-z0-9]*|[,/][a-z](?!{LETTER_OR_DIGIT})|{ISOTOPE_SUFFIX}")


def natural_key(label):
    parts = PARTS.fullmatch(label)
    if parts is None:
        raise ValueError("Not a single compound label: %r" % label)
    prefix, number, letter = parts.groups()
    return prefix, int(number), letter


def family_number(label):
    """The prefix and number of a single label in the universe."""
    return label[:-1] if label[-1].islower() else label


def expand(token):
    """Return explicit members of a shorthand or a compatible range."""
    if SHORTHAND.fullmatch(token):
        first, *letters = token.split(",")
        return [first] + [family_number(first) + letter for letter in letters]
    halves = re.split(rf"[{re.escape(DASH)}]", token)
    if len(halves) != 2 or not PARTS.fullmatch(halves[0]):
        return []
    left, right = halves
    prefix, number, letter = natural_key(left)
    if re.fullmatch("[a-z]", right):
        other_prefix, other_number, other_letter = prefix, number, right
    elif PARTS.fullmatch(right):
        other_prefix, other_number, other_letter = natural_key(right)
        other_prefix = other_prefix or prefix
    else:
        return []
    if prefix != other_prefix:
        return []
    if not letter and not other_letter:
        return [prefix + str(i) for i in range(number, other_number + 1)]
    if letter and other_letter and number == other_number:
        return [prefix + str(number) + chr(i) for i in range(ord(letter), ord(other_letter) + 1)]
    return []


def collapse(new_members, like):
    """Render sorted runs, retaining the original dash and endpoint abbreviation."""
    labels = sorted(new_members, key=natural_key)
    if not labels:
        return []
    if SHORTHAND.fullmatch(like):
        base = family_number(labels[0])
        if all(label[-1].islower() and family_number(label) == base for label in labels):
            return [dict(text=base + ",".join(label[-1] for label in labels), label=True)]
    match = re.search("[%s]" % re.escape(DASH), like)
    dash = match[0] if match else "–"
    endpoint = like[match.end():] if match else ""
    runs = []
    previous = None
    for label in labels:
        prefix, number, letter = natural_key(label)
        consecutive = False
        if previous and previous[0] == prefix:
            _, last_number, last_letter = previous
            if letter and last_letter:
                consecutive = number == last_number and ord(letter) == ord(last_letter) + 1
            elif not letter and not last_letter:
                consecutive = number == last_number + 1
        if not consecutive:
            runs.append([])
        runs[-1].append(label)
        previous = prefix, number, letter

    chunks = []
    for run in runs:
        if len(run) < (2 if len(runs) == 1 else 3):
            chunks.extend(run)
            continue
        right = run[-1]
        prefix, number, letter = natural_key(right)
        if letter and (not match or re.fullmatch("[a-z]", endpoint)):
            right = letter
        elif prefix and endpoint and not endpoint[0].isupper():
            right = str(number) + letter
        chunks.append(run[0] + dash + right)
    parts = []
    for i, chunk in enumerate(chunks):
        if i:
            parts.append(dict(text=" and " if i == len(chunks) - 1 else ", ", label=False))
        parts.append(dict(text=chunk, label=True))
    return parts


@dataclass
class Token:
    text: str
    start: int
    end: int
    members: list
    unparsed_range: bool
    _alignment_end: Optional[int] = field(default=None, init=False, repr=False, compare=False)

    @property
    def labels(self):
        return self.members or ([] if self.unparsed_range else [self.text])

    def suffix_in(self, text):
        limit = len(text) if self._alignment_end is None else self._alignment_end
        return SUFFIX.match(text, self.end, limit)


def tokens(text):
    numbers = iter(NUMBER.finditer(text))
    number = next(numbers, None)
    for m in TOKEN.finditer(text):
        while number and number.end() <= m.start():
            number = next(numbers, None)
        if number and number.start() < m.end():
            continue
        members = expand(m[0])
        yield Token(m[0], m.start(), m.end(), members, not members and PARTS.fullmatch(m[0]) is None)


@dataclass(frozen=True)
class Format:
    bold: bool = False
    italic: bool = False
    superscript: bool = False
    subscript: bool = False


@dataclass
class Segment:
    start: int
    end: int
    run: object
    node: object
    offset: int
    format: Format
    flags: tuple = ()
    instructions: tuple = ()


@dataclass
class Passage:
    """Offsets are Unicode character offsets into text and into the actual XML text node."""
    where: dict
    element: object
    text: str = ""
    segments: list = field(default_factory=list)
    style_id: str = ""
    style_name: str = ""
    heading: bool = False
    in_references: bool = False
    column_header: str = ""
    cell_text: str = ""
    row_all_bold: bool = False
    all_bold: bool = False
    structure: Optional[dict] = None

    def covering(self, start, end):
        return [s for s in self.segments if s.start < s.end and s.start < end and start < s.end]

    def alignment_spans(self):
        start, previous = 0, None
        for segment in self.segments:
            if segment.start == segment.end:
                continue
            state = segment.format.superscript, segment.format.subscript
            if previous is not None and state != previous:
                yield start, segment.start
                start = segment.start
            previous = state
        yield start, len(self.text)

    def tokens(self):
        """Tokenize each vertical alignment independently, retaining paragraph offsets."""
        for start, end in self.alignment_spans():
            for token in tokens(self.text[start:end]):
                token.start += start
                token.end += start
                token._alignment_end = end
                yield token
