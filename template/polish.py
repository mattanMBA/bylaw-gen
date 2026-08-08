"""Final presentation pass: page breaks, colours, highlighting, font uniformity.

The source is a *master* template meant to be edited by a lawyer by hand, and it
carries three kinds of drafting scaffolding that make no sense in a generated
document. Its own (now-removed) cover-page notes documented all three:

  * mandatory clauses have their headings coloured red      -> `800E37`, `AA1248`
  * Companies-Law references sit in blue square brackets    -> `1F4E79` etc.
  * where more than one wording was offered for a clause,
    the alternatives are marked with a yellow highlighter   -> `w:highlight`

The bracket text itself is stripped earlier by
`edit_helpers.strip_brackets_and_blanks_everywhere`, but the *styling* survived
on whatever punctuation was left behind, and the red headings and yellow
highlights survived untouched -- so a generated document still showed a
highlighted clause 6.9 and red chapter headings.

The source also contains 19 manual page breaks, placed for the pagination of
the full master. Once optional chapters are dropped or shortened those land
arbitrarily, leaving half-empty pages mid-document.

Textboxes are deliberately NOT touched by any of this: the cover banner's title
is white text on a dark shape, and clearing its colour would make it invisible.
The walk therefore goes over the body XML tree and skips anything inside
`w:txbxContent`, rather than using `document.paragraphs` -- which would have
been both too narrow (it sees neither table cells nor the `w:sdt` content
control wrapping the table of contents, so a page break in the TOC block and
highlighting inside tables were missed) and unable to reach a paragraph *mark*'s
own `rPr`, where clause 6.9's yellow highlight actually lived.
"""
import re

from docx.oxml.ns import qn

BODY_FONT = "David"
BODY_SIZE_HALFPOINTS = 24  # 12pt
MIN_SIZE_HALFPOINTS = 24   # anything smaller is scaled up to body size


def _in_textbox(element):
    """True if the element lives inside a DrawingML/VML textbox.

    Textbox content must be left alone -- the cover banner is white text on a
    dark shape, and clearing its colour would make the title invisible.
    """
    cur = element
    while cur is not None:
        if cur.tag == qn("w:txbxContent"):
            return True
        cur = cur.getparent()
    return False


def _body_paragraphs(document):
    """Every paragraph in the body in document order, including ones nested in
    a content control (`w:sdt`) or a table cell, and excluding textbox content.

    `document.paragraphs` covers neither `w:sdt` (the table of contents is
    wrapped in one) nor table cells, which is how a page break inside the TOC
    block and highlighting inside tables were missed.
    """
    for p in document.element.body.iter(qn("w:p")):
        if not _in_textbox(p):
            yield p


def _paragraph_runs(p):
    """Runs belonging to this paragraph, including ones wrapped in a hyperlink
    (cross_references.py puts clause links there), but NOT runs belonging to a
    textbox anchored inside this paragraph.
    """
    for child in p:
        if child.tag == qn("w:r"):
            yield child
        elif child.tag == qn("w:hyperlink"):
            for sub in child:
                if sub.tag == qn("w:r"):
                    yield sub


def _run_text(r):
    return "".join(t.text or "" for t in r.findall(qn("w:t")))


def remove_page_breaks(document, keep_first=True):
    """Deletes manual page breaks (`<w:br w:type="page"/>`) from body paragraphs.

    With keep_first, the earliest break is retained: it separates the front
    matter (title page, table of contents, gender note) from chapter 1, which
    is conventional and independent of how long any chapter turns out to be.
    Every later break is a mid-document chapter separator, which is what leaves
    half-empty pages once clauses are gated out.

    Returns (removed, kept).
    """
    breaks = []
    for p in _body_paragraphs(document):
        for br in p.iter(qn("w:br")):
            if br.get(qn("w:type")) == "page" and not _in_textbox(br):
                breaks.append(br)

    kept = 0
    removed = 0
    for index, br in enumerate(breaks):
        if keep_first and index == 0:
            kept += 1
            continue
        parent = br.getparent()
        parent.remove(br)
        removed += 1
    return removed, kept




def _get_or_make(rPr, tag):
    el = rPr.find(qn(tag))
    if el is None:
        el = rPr.makeelement(qn(tag), {})
        rPr.append(el)
    return el


def unify_text_formatting(document):
    """Removes drafting-aid colour and highlighting and makes the font uniform.

    Specifically, for every run of body text:

    * drops `w:highlight` (the yellow alternative-wording marker) and
      `w:color` (red "mandatory" headings, blue law-reference styling), leaving
      text at Word's automatic colour;
    * sets the complex-script font `w:cs` alongside `w:ascii`/`w:hAnsi`. This is
      the one that actually matters here: Hebrew is complex-script text, so a
      run with `ascii="David"` but no `cs` renders Hebrew in the theme fallback
      font instead of David -- a visible font change with nothing in the UI to
      explain it;
    * mirrors `w:sz` into `w:szCs` for the same reason, and scales any run
      smaller than body size up to it (the proxy-appointment form was set at
      11pt while everything around it is 12pt).

    Heading sizes *above* body size are left alone -- uniform font means one
    typeface and one body size, not a flattened heading hierarchy.

    Returns a dict of counts for reporting.
    """
    stats = {"highlight": 0, "color": 0, "cs_font": 0, "size": 0}

    targets = []
    for p in _body_paragraphs(document):
        # The paragraph MARK carries its own rPr; 6.9's yellow highlight lives
        # there, not on any run, which is what makes the whole line look
        # highlighted in Word.
        pPr = p.find(qn("w:pPr"))
        if pPr is not None:
            mark_rPr = pPr.find(qn("w:rPr"))
            if mark_rPr is not None:
                targets.append((mark_rPr, None))
        for r in _paragraph_runs(p):
            targets.append((None, r))

    for mark_rPr, r in targets:
        if r is None:
            rPr = mark_rPr
            has_text = False
        else:
            rPr = r.find(qn("w:rPr"))
            has_text = bool(_run_text(r).strip())
            if rPr is None:
                if not has_text:
                    continue
                rPr = r.makeelement(qn("w:rPr"), {})
                r.insert(0, rPr)

        for el in rPr.findall(qn("w:highlight")):
            rPr.remove(el)
            stats["highlight"] += 1
        for el in rPr.findall(qn("w:color")):
            rPr.remove(el)
            stats["color"] += 1

        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None and has_text:
            rFonts = _get_or_make(rPr, "w:rFonts")
        if rFonts is not None:
            base = rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:cs")) or BODY_FONT
            changed = False
            for attr in ("w:ascii", "w:hAnsi", "w:cs"):
                if rFonts.get(qn(attr)) != base:
                    rFonts.set(qn(attr), base)
                    changed = True
            if changed:
                stats["cs_font"] += 1

        sz = rPr.find(qn("w:sz"))
        current = int(sz.get(qn("w:val"))) if sz is not None and sz.get(qn("w:val")) else None
        target = current
        if current is None:
            target = BODY_SIZE_HALFPOINTS if has_text else None
        elif current < MIN_SIZE_HALFPOINTS:
            target = MIN_SIZE_HALFPOINTS
        if target is not None:
            for tag in ("w:sz", "w:szCs"):
                el = _get_or_make(rPr, tag)
                if el.get(qn("w:val")) != str(target):
                    el.set(qn("w:val"), str(target))
                    stats["size"] += 1

    return stats


# --- Chapter layout, TOC field, stray punctuation ---------------------------

CHAPTER_SPACE_BEFORE = 480  # twentieths of a point == 24pt == 2 lines at 12pt
CHAPTER_SPACE_AFTER = 240   # 12pt == 1 line, between heading and its first clause


def _pPr(p, create=True):
    pPr = p.find(qn("w:pPr"))
    if pPr is None and create:
        pPr = p.makeelement(qn("w:pPr"), {})
        p.insert(0, pPr)
    return pPr


def _set_child(parent, tag, attrs):
    el = parent.find(qn(tag))
    if el is None:
        el = parent.makeelement(qn(tag), {})
        parent.append(el)
    for key, value in attrs.items():
        el.set(qn(key), value)
    return el


def mark_chapter_outline_levels(chapter_paragraphs):
    r"""Gives each chapter heading `w:outlineLvl = 0` (i.e. TOC level 1).

    This is what makes Word's own TOC field able to find the headings. The
    document already contained a real `TOC \o "1-3" \h \z` field, but **none**
    of the 44 chapter headings carried an outline level or a Heading style — they
    are ordinary body-text paragraphs — so refreshing the field would have found
    nothing and emptied the table of contents. Setting `outlineLvl` directly
    (rather than restyling to Heading 1) keeps each heading looking exactly as it
    does now.

    Returns the number of headings marked.
    """
    count = 0
    for paragraph in chapter_paragraphs:
        pPr = _pPr(paragraph._p)
        _set_child(pPr, "w:outlineLvl", {"w:val": "0"})
        count += 1
    return count


def configure_toc_field(document, levels="1-1"):
    r"""Points the existing TOC field at chapter level only and marks it dirty.

    `\o "1-1"` restricts it to outline level 1 (chapters), `\h` makes the
    entries hyperlinks, `\u` uses the applied outline level, and `w:dirty` asks
    Word to rebuild the field when the document is opened -- so page numbers and
    links are correct for whatever clauses this particular document ended up
    with. The existing static entries stay in place as the field's cached result,
    so the TOC still reads sensibly before any refresh.

    Returns True if a TOC field was found and updated.
    """
    found = False
    for instr in document.element.body.iter(qn("w:instrText")):
        if not (instr.text or "").strip().startswith("TOC"):
            continue
        instr.text = r' TOC \o "%s" \h \z \u ' % levels
        found = True
        # Mark the field's begin character dirty so Word refreshes on open.
        run = instr.getparent()
        p = run.getparent()
        for fld in p.iter(qn("w:fldChar")):
            if fld.get(qn("w:fldCharType")) == "begin":
                fld.set(qn("w:dirty"), "true")
    return found


def enable_field_update_on_open(document):
    """Adds `w:updateFields` to settings.xml so Word refreshes fields (the TOC)
    when the document opens, instead of showing a stale cached result.
    """
    settings = document.settings.element
    _set_child(settings, "w:updateFields", {"w:val": "true"})
    return True


def layout_chapters(document, chapter_paragraphs, page_break_first=True):
    """Uniform spacing before every chapter, and a page break before the first.

    The source separated chapters with a variable number of empty paragraphs
    (plus the manual page breaks removed above), so the gap between chapters
    depended on where the author happened to be on the page. Those empty
    paragraphs are removed and replaced by real `spacing before` on the heading,
    giving exactly two blank lines' worth of space after the previous chapter's
    last line regardless of what was gated out.

    `w:contextualSpacing` is cleared as well: on a list paragraph it tells Word
    to ignore before/after spacing between items of the same list, which would
    silently defeat this.

    Returns (spaced, removed_blanks).
    """
    removed = 0
    spaced = 0

    for index, paragraph in enumerate(chapter_paragraphs):
        p = paragraph._p

        # Drop empty paragraphs immediately preceding the heading -- the spacing
        # set below replaces them.
        previous = p.getprevious()
        while previous is not None and previous.tag == qn("w:p"):
            text = "".join(t.text or "" for t in previous.iter(qn("w:t")))
            has_break = any(
                b.get(qn("w:type")) == "page" for b in previous.iter(qn("w:br"))
            )
            if text.strip() or has_break:
                break
            earlier = previous.getprevious()
            previous.getparent().remove(previous)
            removed += 1
            previous = earlier

        pPr = _pPr(p)
        for el in pPr.findall(qn("w:contextualSpacing")):
            pPr.remove(el)
        _set_child(
            pPr,
            "w:spacing",
            {"w:before": str(CHAPTER_SPACE_BEFORE), "w:after": str(CHAPTER_SPACE_AFTER)},
        )
        # Chapter 1 opens a fresh page. pageBreakBefore is used rather than a
        # <w:br> run so it can't drift away from the heading.
        if index == 0 and page_break_first:
            _set_child(pPr, "w:pageBreakBefore", {"w:val": "true"})
        spaced += 1

    return spaced, removed


def page_break_before_body(document):
    """Starts the table of contents on its own page, after the cover.

    The cover title and credit line live in *floating* textboxes, which don't
    push following content down -- the cover only occupied a page of its own
    because of a manual page break inside its block. Once all manual breaks are
    removed, that separation has to be stated explicitly, or the table of
    contents renders on top of the cover banner.

    Applied to the first body paragraph outside the cover's content control,
    which is the "\u05ea\u05d5\u05db\u05df \u05d4\u05e2\u05e0\u05d9\u05d9\u05e0\u05d9\u05dd" heading.

    Returns True if a paragraph was marked.
    """
    for p in document.element.body.iter(qn("w:p")):
        if _in_textbox(p):
            continue
        # Skip the cover block itself (the leading w:sdt).
        ancestor = p.getparent()
        in_sdt = False
        while ancestor is not None:
            if ancestor.tag == qn("w:sdt"):
                in_sdt = True
                break
            ancestor = ancestor.getparent()
        if in_sdt:
            continue
        if not "".join(t.text or "" for t in p.iter(qn("w:t"))).strip():
            continue
        _set_child(_pPr(p), "w:pageBreakBefore", {"w:val": "true"})
        return True
    return False


PUNCTUATION_ONLY_RE = re.compile(r"^[.\u05c3,;:\u2013\-\s]+$")


def remove_punctuation_only_paragraphs(document):
    """Deletes paragraphs whose entire content is stray punctuation.

    These are leftovers from `strip_brackets_and_blanks_everywhere`: where a
    drafting note ended a sentence, removing the bracket left the trailing "."
    behind as its own paragraph, rendering as a line containing just a dot.

    Only paragraphs with no Jinja tag, no bookmark and no comment marker are
    removed, so this can never break a conditional block or orphan a
    lawyer-review comment.
    """
    removed = 0
    for p in list(_body_paragraphs(document)):
        text = "".join(t.text or "" for t in p.iter(qn("w:t")))
        if not text.strip() or not PUNCTUATION_ONLY_RE.match(text.strip()):
            continue
        if "{{" in text or "{%" in text:
            continue
        if any(
            p.find(qn(tag)) is not None or list(p.iter(qn(tag)))
            for tag in ("w:bookmarkStart", "w:commentRangeStart", "w:commentRangeEnd")
        ):
            continue
        if list(p.iter(qn("w:commentReference"))):
            continue
        parent = p.getparent()
        if parent is not None:
            parent.remove(p)
            removed += 1
    return removed
