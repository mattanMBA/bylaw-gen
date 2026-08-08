"""Helpers for programmatically inserting docxtpl (Jinja2) tags into the
source .docx while avoiding Word's run-splitting problem: a {{ tag }} or
{% control %} must land entirely inside a single XML run, or Jinja parsing
breaks. See docs/architecture.md section 1.

These are used by template/build_template.py, which produces
template/takanon_master.docx from the original source document.
"""
import copy
import re

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn


def _replace_span(paragraph, start, end, new):
    runs = paragraph.runs
    full_text = "".join(r.text for r in runs)

    pos = 0
    first_idx = None
    last_idx = None
    for i, r in enumerate(runs):
        r_start, r_end = pos, pos + len(r.text)
        if first_idx is None and r_end > start:
            first_idx = i
        if r_start < end:
            last_idx = i
        pos = r_end
        if r_start >= end:
            break

    run_start_pos = sum(len(runs[k].text) for k in range(first_idx))
    prefix_in_run = full_text[run_start_pos:start]
    run_end_pos = sum(len(runs[k].text) for k in range(last_idx + 1))
    suffix_in_run = full_text[end:run_end_pos]

    runs[first_idx].text = prefix_in_run + new + suffix_in_run
    for k in range(first_idx + 1, last_idx + 1):
        runs[k].text = ""


def replace_in_paragraph(paragraph, old, new):
    """Replace the first occurrence of literal substring `old` (possibly
    spanning multiple runs) with `new`, collapsing the spanned runs into one
    so the replacement text is never split across runs.

    Returns True if a replacement was made, False if `old` wasn't found.
    """
    full_text = "".join(r.text for r in paragraph.runs)
    start = full_text.find(old)
    if start == -1:
        return False
    _replace_span(paragraph, start, start + len(old), new)
    return True


def replace_all_in_paragraph(paragraph, old, new):
    count = 0
    while replace_in_paragraph(paragraph, old, new):
        count += 1
    return count


def replace_regex_in_paragraph(paragraph, pattern, new, count=1):
    """Like replace_in_paragraph but `pattern` is a regex (str or compiled).
    Replaces up to `count` matches (default: just the first), left to right.
    Returns the number of replacements made.
    """
    if isinstance(pattern, str):
        pattern = re.compile(pattern)
    done = 0
    while done < count:
        full_text = "".join(r.text for r in paragraph.runs)
        m = pattern.search(full_text)
        if not m:
            break
        _replace_span(paragraph, m.start(), m.end(), new)
        done += 1
    return done


def split_out_span(paragraph, start, end):
    """Isolates the character span [start, end) of a paragraph's combined text
    into its own single run, without changing any text, and returns that run.

    Needed because a phrase like "תקנה 6.1" is routinely split across runs by
    Word, so a match found on the paragraph's concatenated text cannot be
    wrapped (in a hyperlink, say) until it occupies exactly one run. The
    surrounding text is preserved in sibling runs that keep the original
    formatting.
    """
    runs = paragraph.runs
    full_text = "".join(r.text or "" for r in runs)
    if not (0 <= start < end <= len(full_text)):
        raise ValueError(f"span ({start},{end}) outside paragraph text of length {len(full_text)}")

    middle_text = full_text[start:end]
    _replace_span(paragraph, start, end, middle_text)

    # _replace_span collapses the span into one run that now also holds
    # whatever prefix/suffix shared those runs; split that run three ways.
    runs = paragraph.runs
    pos = 0
    host = None
    for r in runs:
        length = len(r.text or "")
        if pos <= start < pos + length:
            host = (r, pos)
            break
        pos += length
    if host is None:
        raise ValueError("could not locate collapsed run")

    run, run_start = host
    text = run.text or ""
    local_start = start - run_start
    local_end = local_start + len(middle_text)
    before, middle, after = text[:local_start], text[local_start:local_end], text[local_end:]

    run.text = middle
    if before:
        pre = paragraph.add_run(before)
        _copy_run_format(run, pre)
        run._r.addprevious(pre._r)
    if after:
        post = paragraph.add_run(after)
        _copy_run_format(run, post)
        run._r.addnext(post._r)
    return run


def set_paragraph_text(paragraph, new_text):
    """Collapse the whole paragraph to a single run containing new_text,
    using the first run's formatting. Use for paragraphs being fully
    replaced by a short tag (e.g. a lone {% if %} control paragraph), or for
    stripping a whole bracketed instruction paragraph down to nothing (pass
    "" -- the paragraph stays in the document but renders empty; prefer
    remove_paragraph when the empty paragraph itself should also disappear).
    """
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(new_text)
        return
    runs[0].text = new_text
    for r in runs[1:]:
        r.text = ""


def remove_paragraph(paragraph):
    """Delete a paragraph entirely from the document (used for paragraphs
    that are pure drafting instructions with no operative legal text, e.g.
    "[ניתן לציין שם בשפה רשמית נוספת...]" -- these must never appear in the
    final docx, per the rule that legal references/warnings/notes are
    UI-only. There's nothing left to tag once the bracket note is gone.
    """
    p = paragraph._element
    p.getparent().remove(p)


def insert_paragraph_before(paragraph, text, style=None):
    """Insert a new paragraph (e.g. a lone {% if %} / {% endif %} control
    line) immediately before `paragraph`, copying its style by default.
    """
    return paragraph.insert_paragraph_before(text, style=style or paragraph.style)


BRACKET_NOTE_RE = re.compile(r"\[[^\[\]]*\]")
STRAY_BLANK_RE = re.compile(r"_{3,}")
EXTRA_SPACES_RE = re.compile(r"[ \t]{3,}")


def strip_brackets_and_blanks(paragraph):
    """Removes every remaining "[...]" bracket note (legal references /
    drafting instructions -- UI-only per project rule, never shown in the
    final docx) and every remaining run of 3+ underscores (an un-tagged
    fill-in blank) from a paragraph, then collapses runs of 3+ spaces left
    behind. Safe to run on paragraphs that already contain {{ }}/{% %} tags,
    since those use curly braces, not square brackets.

    This is the blanket safety-net pass applied to the WHOLE document after
    chapter-specific tagging: chapters not yet manually tagged still won't
    leak raw bracket notes or stray blank lines into a generated document,
    even though their conditional logic isn't wired up yet.

    Returns True if the paragraph had real (non-whitespace) text before
    stripping but is now empty -- i.e. it was a pure drafting-instruction
    paragraph with no operative legal text of its own. Callers can use this
    to also remove the now-empty paragraph (see strip_brackets_and_blanks_everywhere).
    """
    had_text = bool("".join(r.text for r in paragraph.runs).strip())
    replace_regex_in_paragraph(paragraph, BRACKET_NOTE_RE, "", count=50)
    replace_regex_in_paragraph(paragraph, STRAY_BLANK_RE, "", count=50)
    replace_regex_in_paragraph(paragraph, EXTRA_SPACES_RE, " ", count=50)
    now_empty = not "".join(r.text for r in paragraph.runs).strip()
    return had_text and now_empty


def strip_brackets_and_blanks_everywhere(document):
    """Runs strip_brackets_and_blanks over the whole document (all top-level
    paragraphs and every table cell's paragraphs), and additionally removes
    any paragraph that turns out to have been PURELY a bracket note (had
    text before, nothing left after) -- e.g. "[ניתן לציין שם בשפה רשמית
    נוספת...]" -- so pure drafting instructions don't leave behind blank
    lines. Paragraphs that already contain a {{ }}/{% %} tag are never fully
    emptied by this pass (the tag survives, since it uses curly braces), so
    this never accidentally deletes a paragraph we deliberately tagged.
    """
    to_remove = []
    for p in document.paragraphs:
        if strip_brackets_and_blanks(p):
            to_remove.append(p)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    strip_brackets_and_blanks(p)  # don't remove paragraphs inside table cells

    for p in to_remove:
        remove_paragraph(p)


# --- Injected-text formatting normalization ---------------------------------
#
# Most of our operative text is injected by replacing a drafting-note bracket
# in place, which reuses the run that held the note -- and in the source those
# notes are styled blue (1F4E79) and often bold, to stand out to the lawyer
# editing the master. The result is that a user's own answer renders blue and
# bold instead of as ordinary body text. Paragraphs we create from scratch
# have the opposite problem: insert_paragraph_before(..., style="Normal")
# produces runs with no explicit font at all, so they fall back to the
# document default rather than the David 12pt the body uses.
#
# The fix keys off a property only our own runs have: containing a Jinja tag.
# Genuinely-bold source text (defined terms like "המניות", "החלטה ברוב רגיל")
# never contains one, so it is left untouched.

BODY_FONT_NAME = "David"
BODY_FONT_SIZE_HALFPOINTS = "24"  # w:sz is in half-points -> 12pt
_TAG_RE = re.compile(r"\{\{|\{%")


def _rPr(run, create=False):
    rPr = run._r.find(qn("w:rPr"))
    if rPr is None and create:
        rPr = run._r.makeelement(qn("w:rPr"), {})
        run._r.insert(0, rPr)
    return rPr


def _font_of(run):
    """(name, size_halfpoints) explicitly set on a run, or (None, None)."""
    rPr = _rPr(run)
    if rPr is None:
        return None, None
    rFonts = rPr.find(qn("w:rFonts"))
    name = rFonts.get(qn("w:cs")) or rFonts.get(qn("w:ascii")) if rFonts is not None else None
    sz = rPr.find(qn("w:sz"))
    return name, (sz.get(qn("w:val")) if sz is not None else None)


def _apply_body_format(run, name, size):
    """Clears the drafting-note styling (colour + bold, including the complex-
    script bold Hebrew actually uses) and ensures an explicit font/size so the
    run doesn't inherit the document default.
    """
    rPr = _rPr(run, create=True)
    for tag in ("w:color", "w:b", "w:bCs", "w:highlight"):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)

    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        if not rFonts.get(qn(attr)):
            rFonts.set(qn(attr), name or BODY_FONT_NAME)

    if rPr.find(qn("w:sz")) is None:
        for attr, tag in (("w:sz", "w:sz"), ("w:szCs", "w:szCs")):
            el = rPr.makeelement(qn(tag), {qn("w:val"): size or BODY_FONT_SIZE_HALFPOINTS})
            rPr.append(el)


def normalize_tag_runs(document):
    """Normalizes every run containing a Jinja tag to body-text formatting,
    across body paragraphs and table cells. Font/size are taken from a
    tag-free sibling run in the same paragraph when there is one (so a run
    inside e.g. the transfer-deed form keeps that form's font), falling back
    to David 12pt.

    Returns the number of runs adjusted.
    """
    count = 0

    def handle(paragraph):
        nonlocal count
        runs = paragraph.runs
        tagged = [r for r in runs if _TAG_RE.search(r.text or "")]
        if not tagged:
            return
        donor_name = donor_size = None
        for r in runs:
            if _TAG_RE.search(r.text or "") or not (r.text or "").strip():
                continue
            n, s = _font_of(r)
            donor_name = donor_name or n
            donor_size = donor_size or s
        for r in tagged:
            _apply_body_format(r, donor_name, donor_size)
            count += 1

    for p in document.paragraphs:
        handle(p)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    handle(p)
    return count


# --- Lawyer-review comment ranges -------------------------------------------
#
# Real Word review comments (the kind that show up in Word's Review pane),
# used to flag lawyer-review clauses (schema `warning_he` fields) directly in
# the generated docx instead of only in the questionnaire UI. See
# docs/architecture.md section 3.
#
# docxtpl renders by flattening the WHOLE document.xml into one string and
# running it through Jinja2 -- Jinja has no notion of XML structure, it just
# matches "{% if %}"/"{% endif %}" text wherever it appears and keeps or drops
# everything textually between them. So raw (non-escaped) comment-range XML
# placed so it appears, in that flattened string, between an existing
# "{% if %}" and its "{% endif %}" is included/excluded by docxtpl exactly
# like any other conditional content -- no runtime post-processing needed;
# this all happens once, here, at template-authoring time.
#
# A run's `.text` setter always escapes "<"/">" (it writes a real XML text
# node), so raw elements like <w:commentRangeStart/> must be built with
# docx.oxml.parse_xml and spliced into the tree directly rather than written
# through the normal python-docx text API.


def append_comment_range_start(paragraph, comment_id):
    """Append <w:commentRangeStart/> as the last child of `paragraph`.

    Use on a paragraph whose own text IS a literal "{% if %}" control tag
    (i.e. inserted via insert_paragraph_before) -- the comment then begins
    immediately inside the conditional block it opens.
    """
    start_el = parse_xml(f'<w:commentRangeStart {nsdecls("w")} w:id="{comment_id}"/>')
    paragraph._p.append(start_el)


def prepend_comment_range_end(paragraph, comment_id):
    """Insert <w:commentRangeEnd/> + a CommentReference run as the first
    children of `paragraph` (after w:pPr, before its own runs).

    Use on a paragraph whose own text IS a literal "{% endif %}" control tag
    -- the comment then ends immediately before the conditional block closes.
    """
    end_el = parse_xml(f'<w:commentRangeEnd {nsdecls("w")} w:id="{comment_id}"/>')
    ref_el = parse_xml(
        f'<w:r {nsdecls("w")}><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>'
        f'<w:commentReference w:id="{comment_id}"/></w:r>'
    )
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None:
        pPr.addnext(ref_el)
        pPr.addnext(end_el)
    else:
        paragraph._p.insert(0, ref_el)
        paragraph._p.insert(0, end_el)


def _copy_run_format(src_run, dst_run):
    src_rPr = src_run._r.find(qn("w:rPr"))
    if src_rPr is None:
        return
    dst_rPr = dst_run._r.find(qn("w:rPr"))
    if dst_rPr is not None:
        dst_run._r.remove(dst_rPr)
    dst_run._r.insert(0, copy.deepcopy(src_rPr))


def wrap_inline_conditional_comment(paragraph, comment_id, if_marker, endif_marker="{% endif %}"):
    """For a paragraph whose text already contains a self-contained
    "{% if X %}...{% endif %}" span within a SINGLE run (the normal result of
    replace_in_paragraph/replace_regex_in_paragraph, which always collapse to
    one run), splice in a comment range that begins right after `if_marker`
    and ends right before `endif_marker`, so it renders exactly when that
    condition is true.

    Splits the one run into three (before/middle/after), copying the
    original run's formatting onto the two new runs, and inserts the raw
    commentRangeStart / commentRangeEnd+reference elements between them.
    """
    runs = paragraph.runs
    idx = next((i for i, r in enumerate(runs) if if_marker in r.text and endif_marker in r.text), None)
    if idx is None:
        raise ValueError(
            f"if_marker {if_marker!r} / endif_marker {endif_marker!r} not found together "
            f"in a single run of paragraph {paragraph.text!r}"
        )
    run = runs[idx]
    text = run.text
    if_end = text.index(if_marker) + len(if_marker)
    endif_start = text.index(endif_marker, if_end)

    before, middle, after = text[:if_end], text[if_end:endif_start], text[endif_start:]

    run.text = before
    r_el = run._r

    start_el = parse_xml(f'<w:commentRangeStart {nsdecls("w")} w:id="{comment_id}"/>')
    r_el.addnext(start_el)

    middle_run = paragraph.add_run(middle)
    _copy_run_format(run, middle_run)
    start_el.addnext(middle_run._r)

    end_el = parse_xml(f'<w:commentRangeEnd {nsdecls("w")} w:id="{comment_id}"/>')
    middle_run._r.addnext(end_el)

    ref_el = parse_xml(
        f'<w:r {nsdecls("w")}><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>'
        f'<w:commentReference w:id="{comment_id}"/></w:r>'
    )
    end_el.addnext(ref_el)

    after_run = paragraph.add_run(after)
    _copy_run_format(run, after_run)
    ref_el.addnext(after_run._r)
