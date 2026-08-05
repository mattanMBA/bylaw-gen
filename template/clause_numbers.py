"""Resolve Word list auto-numbering into literal clause numbers.

Why this exists
---------------
docs/architecture.md section 2 decided that clause numbers must never change,
so that the ~34 internal cross-references in the body text ("תקנה 24.1",
"תקנה 6.1.4", ...) stay correct no matter which optional clauses a user's
answers include. That decision was recorded on the belief that all numbering
in the source is literal typed text.

It isn't. 106 paragraphs carry `w:numPr`, i.e. Word *list* auto-numbering
(there are no heading-numbering or REF fields -- that part of the original
inspection was right). Auto-numbering recomputes itself from the paragraphs
actually present, so when a gated block is dropped at render time every later
item in the same list shifts up, and the literal reference text in the body no
longer matches the clause it names. Measured on five randomized answer sets,
6 of 23 numbered lists came out at different lengths.

The source document's own cover-page notes flagged exactly this hazard for a
human editing the master by hand: references are not real Word links, so they
must be updated manually after adding or omitting a clause.

What it does
------------
At template-build time, computes each numbered paragraph's number the way Word
would, writes it into the paragraph as literal text, and removes the `numPr` so
Word stops renumbering. From then on numbering genuinely is fixed, which both
restores the documented guarantee and gives every clause a stable literal
number for cross_references.py to bookmark and link.

Because a wrong number in a legal document is worse than no change at all,
`resolve_all` is designed to be checked: it returns the full mapping it
computed so the caller can validate it (see validate_against_document) and
abort the build rather than emit numbers it can't corroborate.
"""
import re

from docx.oxml.ns import qn

HEBREW_LETTERS = "אבגדהוזחטיכלמנסעפצקרשת"
ROMAN = [
    (1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
    (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i"),
]


def _roman(n):
    out = []
    for value, ch in ROMAN:
        while n >= value:
            out.append(ch)
            n -= value
    return "".join(out)


def _letter(n, upper=False):
    # a..z, aa..zz -- Word's alphabetic sequence
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(ord("a") + rem) + s
    return s.upper() if upper else s


def format_counter(value, num_fmt):
    """Renders a counter in one of the numFmt styles this document uses."""
    if num_fmt in ("decimal", "decimalZero", None):
        return str(value)
    if num_fmt in ("hebrew1", "hebrew2"):
        # The source only ever needs the first few; wrap rather than attempt
        # real gematria, which Word does not use for hebrew1 short lists.
        idx = (value - 1) % len(HEBREW_LETTERS)
        return HEBREW_LETTERS[idx]
    if num_fmt == "lowerLetter":
        return _letter(value)
    if num_fmt == "upperLetter":
        return _letter(value, upper=True)
    if num_fmt == "lowerRoman":
        return _roman(value)
    if num_fmt == "upperRoman":
        return _roman(value).upper()
    return str(value)


class NumberingDefs:
    """The parts of word/numbering.xml needed to replay list counters."""

    def __init__(self, numbering_root):
        self.abstract = {}
        for a in numbering_root.iter(qn("w:abstractNum")):
            levels = {}
            for lvl in a.iter(qn("w:lvl")):
                ilvl = int(lvl.get(qn("w:ilvl")))
                def val(tag):
                    el = lvl.find(qn(tag))
                    return el.get(qn("w:val")) if el is not None else None
                levels[ilvl] = {
                    "fmt": val("w:numFmt"),
                    "text": val("w:lvlText"),
                    "start": int(val("w:start") or 1),
                    "isLgl": lvl.find(qn("w:isLgl")) is not None,
                }
            self.abstract[a.get(qn("w:abstractNumId"))] = levels

        self.num_to_abstract = {}
        self.start_overrides = {}
        for num in numbering_root.iter(qn("w:num")):
            num_id = num.get(qn("w:numId"))
            ab = num.find(qn("w:abstractNumId"))
            if ab is None:
                continue
            self.num_to_abstract[num_id] = ab.get(qn("w:val"))
            for ov in num.iter(qn("w:lvlOverride")):
                so = ov.find(qn("w:startOverride"))
                if so is not None:
                    key = (num_id, int(ov.get(qn("w:ilvl"))))
                    self.start_overrides[key] = int(so.get(qn("w:val")))

    def levels_for(self, num_id):
        abstract_id = self.num_to_abstract.get(num_id)
        return self.abstract.get(abstract_id)

    def start_for(self, num_id, ilvl, level_def):
        return self.start_overrides.get((num_id, ilvl), level_def["start"])


def paragraph_numbering(paragraph):
    """(num_id, ilvl) for a list paragraph, or None.

    numId="0" is Word's explicit "not a list" marker, not list number zero.
    """
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is None:
        return None
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return None
    num_el = numPr.find(qn("w:numId"))
    ilvl_el = numPr.find(qn("w:ilvl"))
    if num_el is None:
        return None
    num_id = num_el.get(qn("w:val"))
    if num_id in (None, "0"):
        return None
    return num_id, int(ilvl_el.get(qn("w:val"))) if ilvl_el is not None else 0


class Counters:
    def __init__(self, defs):
        self.defs = defs
        self.state = {}  # num_id -> {ilvl: current value}
        self.paths = {}  # num_id -> {ilvl: logical dotted path}

    def logical_path(self, num_id, ilvl, display):
        """The clause's position in the hierarchy, as a dotted path.

        This is not always what the clause *displays*: chapter 6's sub-items
        use lvlText "%2)" so they render as "4)", while the document's own body
        text refers to that clause as "תקנה 6.1.4". The path is therefore built
        from the parent level's path plus this level's counter, falling back to
        the rendered number at level 0 (where lvlText often bakes in the
        chapter, e.g. "6.%1." -> "6.1").
        """
        per_list = self.state.get(num_id, {})
        if ilvl == 0:
            return display.rstrip(".")
        parent = self.paths.get(num_id, {}).get(ilvl - 1)
        if parent is None:
            return None
        return f"{parent}.{per_list.get(ilvl, 1)}"

    def advance(self, num_id, ilvl):
        """Increments this level and resets deeper levels, as Word does, then
        returns the rendered number for the paragraph (or None if the level
        has no lvlText to render).
        """
        levels = self.defs.levels_for(num_id)
        if not levels or ilvl not in levels:
            return None
        per_list = self.state.setdefault(num_id, {})

        if ilvl in per_list:
            per_list[ilvl] += 1
        else:
            per_list[ilvl] = self.defs.start_for(num_id, ilvl, levels[ilvl])

        for deeper in [k for k in per_list if k > ilvl]:
            del per_list[deeper]

        level = levels[ilvl]
        text = level["text"]
        if not text:
            return None

        def sub(match):
            level_index = int(match.group(1)) - 1
            if level_index == ilvl:
                value = per_list[ilvl]
                fmt = level["fmt"]
            else:
                if level_index not in per_list:
                    parent = levels.get(level_index)
                    value = self.defs.start_for(num_id, level_index, parent) if parent else 1
                else:
                    value = per_list[level_index]
                # isLgl forces all levels to plain decimal
                fmt = "decimal" if level["isLgl"] else (levels.get(level_index, {}).get("fmt"))
            return format_counter(value, "decimal" if level["isLgl"] else fmt)

        return re.sub(r"%(\d)", sub, text)


def resolve_all(document, numbering_root, with_paths=False):
    """Computes the number for every auto-numbered body paragraph.

    Returns (paragraph, display_number) pairs in document order, or
    (paragraph, display_number, logical_path) triples when with_paths is set.
    Read-only -- nothing in the document is modified.
    """
    defs = NumberingDefs(numbering_root)
    counters = Counters(defs)
    resolved = []
    for paragraph in document.paragraphs:
        info = paragraph_numbering(paragraph)
        if info is None:
            continue
        num_id, ilvl = info
        number = counters.advance(num_id, ilvl)
        if not number:
            continue
        path = counters.logical_path(num_id, ilvl, number)
        counters.paths.setdefault(num_id, {})[ilvl] = path
        for deeper in [k for k in list(counters.paths.get(num_id, {})) if k > ilvl]:
            del counters.paths[num_id][deeper]
        resolved.append((paragraph, number, path) if with_paths else (paragraph, number))
    return resolved


def freeze(resolved):
    """Writes each computed number into its paragraph as literal text and
    removes the numPr, so Word renders the number as typed characters and
    never renumbers it.
    """
    for paragraph, number in resolved:
        pPr = paragraph._p.find(qn("w:pPr"))
        if pPr is not None:
            numPr = pPr.find(qn("w:numPr"))
            if numPr is not None:
                pPr.remove(numPr)

        runs = paragraph.runs
        prefix = f"{number}\t"
        if runs:
            runs[0].text = prefix + (runs[0].text or "")
        else:
            paragraph.add_run(prefix)
    return len(resolved)
